//! Versioned private stdio protocol for Concentrate's editor. Text stays local.
use serde::{Deserialize, Serialize};
use std::collections::HashMap;
use std::io::{BufRead, Read, Write};

const MAX_TEXT: usize = 32_768;
/// Answer after about this long; the editor asks again for the sentences that are left.
const STEP: std::time::Duration = std::time::Duration::from_millis(500);
#[derive(Deserialize)]
#[serde(deny_unknown_fields)]
struct Request {
    id: u64,
    op: String,
    #[serde(default)]
    language: String,
    #[serde(default)]
    text: String,
    /// The sentences to check. The editor remembers the answers and sends only new ones.
    #[serde(default)]
    texts: Vec<String>,
}
#[derive(Serialize)]
#[serde(rename_all = "camelCase")]
struct Finding {
    start: usize,
    length: usize,
    word: String,
    suggestions: Vec<String>,
}
struct Dictionary {
    analyzer: mtag::Analyzer,
    fst: fst::raw::Fst<Vec<u8>>,
    freq: HashMap<String, u64>,
}
#[derive(Serialize)]
#[serde(rename_all = "camelCase")]
struct GrammarFinding {
    start: usize,
    length: usize,
    word: String,
    rule: String,
    message: String,
    suggestions: Vec<String>,
}
struct Service {
    dictionaries: HashMap<String, Dictionary>,
    grammar: HashMap<String, Result<nostos_cognio::grammar::swipl_checker::SwiGrammarChecker, String>>,
    mic: Option<crate::stt::MicHandle>,
    tts_ready: bool,
    model: Option<nostos_cognio::model::Model>,
    model_attempted: bool,
}
impl Service {
    fn handle(&mut self, r: &Request) -> Result<serde_json::Value, String> {
        if !matches!(r.language.as_str(), "nb" | "nn") {
            return Err("Choose Bokmål or Nynorsk.".into());
        }
        let length = |t: &String| t.encode_utf16().count();
        if length(&r.text) + r.texts.iter().map(length).sum::<usize>() > MAX_TEXT {
            return Err("Select at most 32768 characters.".into());
        }
        let lang = language::resolve_language(&r.language).map_err(|_| "Unsupported language")?;
        match r.op.as_str() {
            "hello" => Ok(serde_json::json!({"version":2})),
            "check" => {
                if !self.dictionaries.contains_key(&r.language) {
                    let paths = editor_paths(&*lang);
                    let path = paths.mtag_fst.to_str().ok_or("Invalid dictionary path")?;
                    let analyzer = mtag::Analyzer::new(path)
                        .map_err(|_| "Install this language in Spell first.")?;
                    let fst = crate::compound_walker::load_fst_from_mfst(path)
                        .map_err(|_| "Spell dictionary is unavailable.")?;
                    let freq = nostos_cognio::wordfreq::load_wordfreq(&paths.wordfreq, 10);
                    self.dictionaries.insert(
                        r.language.clone(),
                        Dictionary {
                            analyzer,
                            fst,
                            freq,
                        },
                    );
                }
                if !self.model_attempted {
                    self.model_attempted = true;
                    let paths = editor_paths(&*lang);
                    if std::env::var_os("ORT_DYLIB_PATH").is_none() {
                        for path in ort_candidates() {
                            if std::path::Path::new(&path).is_file() {
                                unsafe {
                                    std::env::set_var("ORT_DYLIB_PATH", path);
                                }
                                break;
                            }
                        }
                    }
                    if paths.onnx.is_file()
                        && paths.tokenizer.is_file()
                        && std::env::var_os("ORT_DYLIB_PATH").is_some()
                    {
                        self.model = nostos_cognio::model::Model::load(
                            &paths.onnx.to_string_lossy(),
                            &paths.tokenizer.to_string_lossy(),
                        )
                        .ok();
                    }
                }
                let d = &self.dictionaries[&r.language];
                let model = &mut self.model;
                let words: Vec<_> = r.texts.iter().map(|t| unknown_words(d, t)).collect();
                Ok(in_steps(&words, |words| words.len(), |group| {
                    spelling_findings(d, model, &*lang, &r.language, group)
                }))
            }
            "grammar" => {
                // Prolog holds one set of rules per process: with two, the rules loaded
                // first were used for both languages (found 2026-12-28).
                if self.grammar.keys().any(|loaded| *loaded != r.language) {
                    return Err("Start a separate Spell process for the grammar of each language.".into());
                }
                if !self.grammar.contains_key(&r.language) {
                    let paths = editor_paths(&*lang);
                    let loaded = if !paths.prolog_rules.is_file() {
                        Err("Grammar rules are not installed for this language in Spell.".to_string())
                    } else {
                        nostos_cognio::grammar::swipl_checker::SwiGrammarChecker::new(
                            &crate::platform::swipl_library_path(),
                            &paths.mtag_fst.to_string_lossy(),
                            &paths.prolog_rules.to_string_lossy(),
                            &paths.prolog_dir.to_string_lossy(),
                        )
                        .map_err(|e| {
                            eprintln!("editor grammar load failed: {e}");
                            "Grammar checking is unavailable.".to_string()
                        })
                    };
                    self.grammar.insert(r.language.clone(), loaded);
                }
                let checker = match self.grammar.get_mut(&r.language) {
                    Some(Ok(c)) => c,
                    Some(Err(e)) => return Err(e.clone()),
                    None => return Err("Grammar checking is unavailable.".into()),
                };
                Ok(in_steps(&r.texts, |_| AT_ONCE, |group| {
                    group.iter().map(|sentence| grammar_findings(checker, sentence)).collect()
                }))
            }
            "speak" => {
                if !self.tts_ready {
                    crate::tts::init_tts(&*lang);
                    self.tts_ready = true;
                }
                if !crate::tts::tts_available() {
                    return Err("No speech voice is available in Spell.".into());
                }
                crate::tts::speak_selected_text(&r.text, &r.language);
                Ok(serde_json::json!({}))
            }
            "stopSpeech" => {
                crate::tts::stop_speaking();
                Ok(serde_json::json!({}))
            }
            "startDictation" => {
                if self.mic.is_some() {
                    return Err("Dictation is already running.".into());
                }
                #[cfg(target_os = "macos")]
                let handle = crate::stt::start_recording_live(lang.stt_language_code());
                #[cfg(target_os = "windows")]
                let handle = {
                    let (fast, _, _) = lang.whisper_model_names();
                    let path = crate::downloader::whisper_model_path(&r.language, fast);
                    let engine = crate::stt::WhisperEngine::load(
                        &crate::whisper_dll_dir().to_string_lossy(),
                        &path.to_string_lossy(),
                        &*lang,
                        &*lang,
                    )?;
                    let shared = std::sync::Arc::new(std::sync::Mutex::new(
                        Box::new(engine) as Box<dyn crate::stt::SttEngine>
                    ));
                    crate::stt::start_recording(
                        shared.clone(),
                        shared,
                        false,
                        lang.ui_no_audio_captured().into(),
                    )
                };
                #[cfg(not(any(target_os = "macos", target_os = "windows")))]
                let handle: Result<crate::stt::MicHandle, String> =
                    Err("Unsupported platform".into());
                self.mic = Some(handle?);
                Ok(serde_json::json!({}))
            }
            "finishDictation" => {
                if let Some(h) = &self.mic {
                    h.stop();
                }
                Ok(serde_json::json!({}))
            }
            "pollDictation" => {
                let mut text = String::new();
                let mut finished = false;
                if let Some(h) = &self.mic {
                    loop {
                        match h.result_rx.try_recv() {
                            Ok(result) => {
                                text = result.text;
                                finished = !result.partial;
                                if finished {
                                    break;
                                }
                            }
                            Err(std::sync::mpsc::TryRecvError::Disconnected) => {
                                finished = true;
                                break;
                            }
                            Err(_) => break,
                        }
                    }
                } else {
                    finished = true;
                }
                if finished {
                    self.mic = None;
                }
                // Existing STT engines also return human-readable errors through this channel.
                if text.starts_with("Feil:") || text.starts_with('(') {
                    if text.contains("Dictation") || text.contains("Siri") {
                        return Err(crate::ui_copy_for(&r.language)
                            .dictation_disabled()
                            .to_string());
                    }
                    // System error descriptions only (never recognised speech): keep the cause visible.
                    let detail = text.trim_start_matches("Feil:").trim();
                    return Err(format!("Speech recognition failed or captured no speech ({}). Check microphone and speech permissions.", detail));
                }
                Ok(serde_json::json!({"text":text,"finished":finished}))
            }
            _ => Err("Unknown editor operation.".into()),
        }
    }
}
/// Check sentences until the time is up, at least one. `results` holds one list per
/// checked sentence, in the order they were sent, so a long text shows its first
/// mistakes at once and never runs into the editor's time limit. Sentences go to
/// `check` in groups of about AT_ONCE units of work.
fn in_steps<S, T: Serialize>(
    sentences: &[S],
    work: impl Fn(&S) -> usize,
    mut check: impl FnMut(&[S]) -> Vec<Vec<T>>,
) -> serde_json::Value {
    let start = std::time::Instant::now();
    let mut results = Vec::new();
    while results.len() < sentences.len() && (results.is_empty() || start.elapsed() < STEP) {
        let rest = &sentences[results.len()..];
        let mut sum = 0;
        let size = rest.iter().position(|s| { sum += work(s); sum >= AT_ONCE }).map_or(rest.len(), |i| i + 1);
        results.extend(check(&rest[..size]));
    }
    serde_json::json!({"results": results})
}

/// Mistakes that are looked up at the same time, each on its own processor core.
const AT_ONCE: usize = 4;

/// A word that is not in the dictionary, with the text around it in the same
/// sentence. The model sees that sentence only, as for Word: with 256 characters
/// on each side, also of other sentences, one word took over 1.5 seconds.
struct UnknownWord<'a> {
    sentence: &'a str,
    word: &'a str,
    at: usize,
}

fn unknown_words<'a>(d: &Dictionary, sentence: &'a str) -> Vec<UnknownWord<'a>> {
    static WORD: std::sync::LazyLock<regex::Regex> = std::sync::LazyLock::new(||
        regex::Regex::new(r"[\p{L}\p{M}]+(?:['’-][\p{L}\p{M}]+)*").unwrap());
    WORD.find_iter(sentence)
        .filter(|m| m.as_str().chars().count() <= 48
            && d.analyzer.dict_lookup(m.as_str()).is_none()
            && d.analyzer.dict_lookup(&m.as_str().to_lowercase()).is_none())
        .take(100)
        .map(|m| UnknownWord { sentence, word: m.as_str(), at: m.start() })
        .collect()
}

/// Find the suggestions for the words of some sentences. The candidates come from
/// the dictionary, for several words at once; the model then ranks them one word at
/// a time. (Several words or candidates in one model call was tried: faster, but the
/// int8 model rounds differently in a batch, and the order of suggestions changed.)
fn spelling_findings(
    d: &Dictionary,
    model: &mut Option<nostos_cognio::model::Model>,
    lang: &dyn language::LanguageBundle,
    code: &str,
    sentences: &[Vec<UnknownWord>],
) -> Vec<Vec<Finding>> {
    let candidates = |u: &UnknownWord| {
        crate::spelling_scorer::find_candidates_pipeline(
            &d.analyzer,
            Some(&d.fst),
            Some(&d.freq),
            &[],
            &HashMap::new(),
            &u.word.to_lowercase(),
            u.sentence,
            lang,
        )
    };
    let words: Vec<&UnknownWord> = sentences.iter().flatten().collect();
    let mut found = Vec::with_capacity(words.len());
    for group in words.chunks(AT_ONCE) {
        found.extend(std::thread::scope(|threads| {
            let running: Vec<_> = group.iter().map(|&u| threads.spawn(move || candidates(u))).collect();
            running.into_iter().map(|t| t.join().unwrap_or_default()).collect::<Vec<_>>()
        }));
    }
    let mut found = found.into_iter();
    sentences.iter().map(|words| words.iter().map(|u| {
        let mut candidates = found.next().unwrap_or_default();
        if let Some(model) = model.as_mut() {
            // A pasted text without punctuation is one long "sentence".
            let before = &u.sentence[..u.at];
            let skip = before.char_indices().rev().nth(255).map_or(0, |(i, _)| i);
            let before = &before[skip..];
            let after: String = u.sentence[u.at + u.word.len()..].chars().take(256).collect();
            candidates = crate::spelling_scorer::bert_score_only(
                model,
                &candidates,
                &before.to_lowercase(),
                &after.to_lowercase(),
                &format!("{before}{}{after}", u.word),
            );
        }
        Finding {
            start: u.sentence[..u.at].encode_utf16().count(),
            length: u.word.encode_utf16().count(),
            word: u.word.into(),
            suggestions: editor_suggestions(
                candidates.into_iter().map(|(w, _)| w).collect(),
                code,
                u.word,
                |w| d.analyzer.has_word(w),
            ),
        }
    }).collect()).collect()
}

/// Run the Prolog rules per sentence and map each error back to UTF-16
/// offsets in the editor text (the editor's own unit).
fn grammar_findings(
    checker: &mut nostos_cognio::grammar::swipl_checker::SwiGrammarChecker,
    text: &str,
) -> Vec<GrammarFinding> {
    let sentence_re = regex::Regex::new(r"[^.!?\n]+[.!?]*").unwrap();
    let word_re = regex::Regex::new(r"[\p{L}\p{M}\p{N}]+(?:['’-][\p{L}\p{M}]+)*").unwrap();
    let mut out = Vec::new();
    for s in sentence_re.find_iter(text) {
        let sentence = s.as_str();
        if !sentence.chars().any(|c| c.is_alphabetic()) {
            continue;
        }
        let words: Vec<_> = word_re.find_iter(sentence).collect();
        for e in checker.check_sentence(sentence.trim()) {
            // Prefer the same word nearest the reported token position.
            let hit = words
                .iter()
                .enumerate()
                .filter(|(_, m)| m.as_str().eq_ignore_ascii_case(&e.word) || m.as_str().to_lowercase() == e.word.to_lowercase())
                .min_by_key(|(i, _)| i.abs_diff(e.position))
                .map(|(_, m)| *m);
            let Some(m) = hit else { continue };
            let abs = s.start() + m.start();
            out.push(GrammarFinding {
                start: text[..abs].encode_utf16().count(),
                length: m.as_str().encode_utf16().count(),
                word: m.as_str().to_string(),
                rule: e.rule_name,
                message: e.explanation,
                suggestions: if e.suggestion.is_empty() { vec![] } else { vec![e.suggestion] },
            });
            if out.len() == 100 {
                return out;
            }
        }
    }
    out
}

fn editor_paths(lang: &dyn language::LanguageBundle) -> crate::ResolvedPaths {
    let mut paths = crate::resolve_paths(lang, "base");
    let bundled = std::env::current_exe()
        .ok()
        .and_then(|p| p.parent().map(|x| x.join("data")));
    let cache = crate::downloader::data_dir();
    let code = lang.code();
    let fst = if code == "nn" {
        "fullform_nn.mfst"
    } else {
        "fullform_bm.mfst"
    };
    let freq = if code == "nn" {
        "wordfreq_nn.tsv"
    } else {
        "wordfreq_bm.tsv"
    };
    let choose = |relative: &std::path::Path, fallback: &std::path::Path| {
        if let Some(root) = &bundled {
            let p = root.join(relative);
            if p.is_file() {
                return p;
            }
        }
        let p = cache.join(relative);
        if p.is_file() || !cfg!(debug_assertions) {
            return p;
        }
        fallback.to_path_buf()
    };
    let lang_dir = std::path::PathBuf::from("lang").join(code);
    paths.mtag_fst = choose(&lang_dir.join(fst), &paths.mtag_fst);
    paths.wordfreq = choose(&lang_dir.join(freq), &paths.wordfreq);
    paths.prolog_rules = choose(&lang_dir.join("grammar_rules.pl"), &paths.prolog_rules);
    paths.prolog_dir = paths
        .prolog_rules
        .parent()
        .map(|p| p.to_path_buf())
        .unwrap_or_else(|| paths.prolog_dir.clone());
    paths.onnx = choose(
        std::path::Path::new("models/bert/norbert4_base_int8.onnx"),
        &paths.onnx,
    );
    paths.tokenizer = choose(
        std::path::Path::new("models/bert/tokenizer.json"),
        &paths.tokenizer,
    );
    paths
}

fn ort_candidates() -> Vec<String> {
    let mut paths = Vec::new();
    if let Ok(exe) = std::env::current_exe() {
        if let Some(dir) = exe.parent() {
            paths.push(
                dir.join("Frameworks")
                    .join(if cfg!(windows) {
                        "onnxruntime.dll"
                    } else {
                        "libonnxruntime.dylib"
                    })
                    .to_string_lossy()
                    .into_owned(),
            );
            paths.push(
                dir.join(if cfg!(windows) {
                    "onnxruntime.dll"
                } else {
                    "libonnxruntime.dylib"
                })
                .to_string_lossy()
                .into_owned(),
            );
        }
    }
    if cfg!(target_os = "macos") {
        paths.push("/opt/homebrew/lib/libonnxruntime.dylib".into());
        paths.push("/usr/local/lib/libonnxruntime.dylib".into());
    }
    paths
}
/// The pipe for the answers. Everything else that writes to stdout goes to stderr:
/// Prolog rules can print, and one such line in between broke the protocol
/// ("DBG46 cop at 7", nynorsk rules, 2026-12-28). Call before Prolog is loaded.
fn take_answer_pipe() -> std::io::Result<std::fs::File> {
    #[cfg(unix)]
    {
        use std::os::fd::AsFd;
        let answers = std::io::stdout().as_fd().try_clone_to_owned()?;
        // SAFETY: both descriptors belong to this process and stay open.
        if unsafe { libc::dup2(2, 1) } < 0 {
            return Err(std::io::Error::last_os_error());
        }
        Ok(std::fs::File::from(answers))
    }
    #[cfg(windows)]
    {
        use std::os::windows::io::AsHandle;
        use windows::Win32::System::Console::{GetStdHandle, SetStdHandle, STD_ERROR_HANDLE, STD_OUTPUT_HANDLE};
        let answers = std::io::stdout().as_handle().try_clone_to_owned()?;
        // The C runtime that is loaded already keeps its own copy (dup2); one that comes with
        // Prolog later reads the standard handle.
        // SAFETY: the answers have their own handle; stderr stays open.
        unsafe {
            if libc::dup2(2, 1) < 0 {
                return Err(std::io::Error::last_os_error());
            }
            let err = GetStdHandle(STD_ERROR_HANDLE).map_err(std::io::Error::other)?;
            SetStdHandle(STD_OUTPUT_HANDLE, err).map_err(std::io::Error::other)?;
        }
        Ok(std::fs::File::from(answers))
    }
}

fn run_protocol() {
    let Ok(mut output) = take_answer_pipe() else { return };
    let mut service = Service {
        dictionaries: HashMap::new(),
        grammar: HashMap::new(),
        mic: None,
        tts_ready: false,
        model: None,
        model_attempted: false,
    };
    let stdin = std::io::stdin();
    let mut input = stdin.lock();
    loop {
        let mut line = String::new();
        // Bound input before allocating/parsing arbitrary JSON. One child per editor.
        match input.by_ref().take(262_145).read_line(&mut line) {
            Ok(0) | Err(_) => break,
            _ => {}
        }
        if line.len() > 262_144 || !line.ends_with('\n') {
            break;
        }
        let response = match serde_json::from_str::<Request>(&line) {
            Ok(request) => match service.handle(&request) {
                Ok(value) => serde_json::json!({"id":request.id,"ok":true,"result":value}),
                Err(error) => serde_json::json!({"id":request.id,"ok":false,"error":error}),
            },
            Err(_) => serde_json::json!({"id":0,"ok":false,"error":"Invalid editor request."}),
        };
        // One write per answer: this is the bare pipe, without stdout's buffer.
        let Ok(mut bytes) = serde_json::to_vec(&response) else { break };
        bytes.push(b'\n');
        if output.write_all(&bytes).is_err() || output.flush().is_err()
        {
            break;
        }
    }
    if let Some(h) = service.mic {
        h.stop();
    }
    crate::tts::stop_speaking();
}

/// Speech callbacks use the main run loop on macOS; stdin must not block that thread.
pub fn run() {
    #[cfg(target_os = "macos")]
    {
        #[link(name = "CoreFoundation", kind = "framework")]
        unsafe extern "C" {
            static kCFRunLoopDefaultMode: *const std::ffi::c_void;
            fn CFRunLoopRunInMode(
                mode: *const std::ffi::c_void,
                seconds: f64,
                return_after_source: u8,
            ) -> i32;
        }
        let worker = std::thread::spawn(run_protocol);
        while !worker.is_finished() {
            unsafe {
                CFRunLoopRunInMode(kCFRunLoopDefaultMode, 0.05, 0);
            }
            std::thread::sleep(std::time::Duration::from_millis(5));
        }
        let _ = worker.join();
    }
    #[cfg(not(target_os = "macos"))]
    run_protocol();
}

/// The suggestions shown for one word: at most 8, in the typed word's case.
/// Under Nynorsk the Nynorsk form of a common Bokmal word comes first: the
/// ranking often dropped it ("Jeg" gave jug/jes/jøy, never "Eg"), and it is
/// the fix a pupil writing Nynorsk almost always wants.
fn editor_suggestions(
    mut ranked: Vec<String>,
    language: &str,
    word: &str,
    in_dictionary: impl Fn(&str) -> bool,
) -> Vec<String> {
    if language == "nn" {
        if let Some(nn) = crate::spelling_scorer::nynorsk_form_of(&word.to_lowercase()) {
            if in_dictionary(nn) {
                ranked.retain(|w| w != nn);
                ranked.insert(0, nn.to_string());
            }
        }
    }
    let mut out: Vec<String> = Vec::new();
    for w in ranked {
        let cased = crate::apply_original_initial_case(&w, word);
        if !out.contains(&cased) {
            out.push(cased);
        }
        if out.len() == 8 {
            break;
        }
    }
    out
}

#[cfg(test)]
mod editor_suggestion_tests {
    use super::editor_suggestions;

    fn v(xs: &[&str]) -> Vec<String> { xs.iter().map(|s| s.to_string()).collect() }

    #[test]
    fn nynorsk_form_comes_first_in_the_typed_case() {
        let got = editor_suggestions(v(&["jug", "jes", "eg"]), "nn", "Jeg", |_| true);
        assert_eq!(got, v(&["Eg", "Jug", "Jes"]));
        let got = editor_suggestions(v(&["hjelm", "her"]), "nn", "hjem", |_| true);
        assert_eq!(got[0], "heim");
    }

    #[test]
    fn bokmal_and_missing_forms_keep_the_ranking() {
        assert_eq!(editor_suggestions(v(&["jug", "eg"]), "nb", "Jeg", |_| true), v(&["Jug", "Eg"]));
        assert_eq!(editor_suggestions(v(&["hjelm"]), "nn", "hjem", |_| false), v(&["hjelm"]));
    }

    #[test]
    fn at_most_eight() {
        let many: Vec<String> = (0..20).map(|i| format!("w{i}")).collect();
        assert_eq!(editor_suggestions(many, "nb", "x", |_| true).len(), 8);
    }
}

#[cfg(test)]
mod step_tests {
    use super::{in_steps, AT_ONCE, STEP};

    fn done(v: serde_json::Value) -> Vec<Vec<usize>> {
        serde_json::from_value(v["results"].clone()).unwrap()
    }

    #[test]
    fn groups_keep_the_order_and_gather_enough_work() {
        let sentences: Vec<usize> = vec![0, 1, 0, 9, 1, 1];
        let mut groups = Vec::new();
        let out = done(in_steps(&sentences, |s| *s, |g| {
            groups.push(g.to_vec());
            g.iter().map(|s| vec![*s]).collect()
        }));
        assert_eq!(groups, vec![vec![0, 1, 0, 9], vec![1, 1]]);
        assert_eq!(out.concat(), sentences);
        assert!(done(in_steps(&[] as &[usize], |s| *s, |_| Vec::<Vec<usize>>::new())).is_empty());
    }

    #[test]
    fn stops_when_the_time_is_up_but_always_gets_further() {
        let out = done(in_steps(&[1usize, 2, 3], |_| AT_ONCE, |g| {
            std::thread::sleep(STEP);
            g.iter().map(|s| vec![*s]).collect()
        }));
        assert_eq!(out, vec![vec![1]]);
    }
}
