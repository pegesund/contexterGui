// Suppress the console window on Windows release builds. Without this attr,
// every launch of Spell.exe pops a black cmd window because Rust links GUI
// binaries as console subsystem by default. Mac/Linux are unaffected.
// `not(debug_assertions)` keeps the console attached in dev builds so panic
// messages and eprintln go somewhere visible while developing.
#![cfg_attr(all(windows, not(debug_assertions)), windows_subsystem = "windows")]

#[macro_use]
pub mod logging;

mod apply_suggestion;
mod bert_worker;
mod bridge;
mod cpu_check;
pub mod downloader;
mod grammar_actor;
mod latext_no;
mod math_ocr;
mod native_host;
mod ocr;
mod platform;
mod setup;
mod stt;
mod tts;
pub mod user_dict;
pub mod spelling_scorer;
pub mod llm_actor;
pub mod compound_walker;
pub mod updates;

use bridge::{build_context, CursorContext, RawCursorText, TextBridge};
use std::collections::HashMap;
use std::hash::{Hash, Hasher};
use std::io::Write;
use std::path::PathBuf;
use std::sync::{Arc, Mutex};
use std::time::{Duration, Instant};

// ---------------------------------------------------------------------------
// Persistent user settings (saved to ~/Library/Application Support/Spell/)
// ---------------------------------------------------------------------------

#[derive(serde::Serialize, serde::Deserialize)]
struct UserSettings {
    quality: u8,
    whisper_mode: u8,
    speak_on_space: bool,
    ui_scale: f32,
    voice: String,
    #[serde(default = "default_language")]
    language: String,
    /// Interface language for app chrome. "auto" follows `language`; explicit
    /// nb/nn/en keeps the UI stable while the writing model changes.
    #[serde(default = "default_ui_language")]
    ui_language: String,
    #[serde(default = "default_hover_zoom")]
    hover_zoom: bool,
    /// Color theme: 0=Krem (default), 1=Havblå, 2=Sval grå, 3=Mørk.
    #[serde(default)]
    theme: u8,
    /// Set true once the user has dismissed the Word-integration wizard
    /// ("Hopp over"). Prevents re-prompting on every launch. Re-set to
    /// false from the Settings menu to surface the wizard again.
    #[serde(default)]
    word_addin_wizard_dismissed: bool,
    /// Show the next-word / autocomplete suggestions panel (bulb 💡 toggle).
    /// Independent of `show_grammar` — both can be on at the same time so the
    /// user sees suggestions and grammar errors together. Default true.
    #[serde(default = "default_true")]
    show_completions: bool,
    /// Show the grammar / spelling errors panel (pencil ✏ toggle). Independent
    /// of `show_completions`. Default true.
    #[serde(default = "default_true")]
    show_grammar: bool,
    /// Last update version we showed the one-time toast for. Empty string =
    /// never shown. Bumped to the new version when the user dismisses the
    /// toast (or when it auto-fades) so it doesn't reappear on every launch
    /// for a release that's already been seen.
    #[serde(default)]
    last_notified_update_version: String,
    /// NorBERT4 model size: "base" (default, most accurate) or "small"
    /// (~3x faster on batch inference, ~0.5pp quality drop on dyslexia tests,
    /// recommended for older/slower machines). Norwegian only — English uses
    /// ModernBERT regardless.
    #[serde(default = "default_model_size")]
    model_size: String,
    /// Cloud STT proxy base URL (our server; it holds the Google credentials
    /// — clients never see a Google token). Non-empty + whisper_mode 2 =
    /// cloud transcription: local base model streams live text, the cloud
    /// does the final pass. Intended for slow machines.
    #[serde(default)]
    stt_cloud_url: String,
    /// Shared app key sent as X-Spell-Key to the STT proxy (rotatable
    /// server-side; not a Google credential).
    #[serde(default)]
    stt_cloud_key: String,
    /// DEV ONLY: Google STT v1 API key for direct-to-Google transcription
    /// without the proxy. Extractable from the machine — never distribute
    /// to pupils. Used when non-empty and stt_cloud_url is empty.
    #[serde(default)]
    stt_google_api_key: String,
    /// The one-time CPU speed check has run (see cpu_check.rs).
    #[serde(default)]
    cpu_checked: bool,
    /// Result of that check: too slow for local speech recognition.
    #[serde(default)]
    weak_cpu: bool,
}

fn default_true() -> bool { true }

fn default_language() -> String { "nb".into() }
fn default_ui_language() -> String { "auto".into() }
fn default_hover_zoom() -> bool { true }
fn default_model_size() -> String { "base".into() }

impl Default for UserSettings {
    fn default() -> Self {
        UserSettings {
            quality: 1,
            whisper_mode: 1,
            speak_on_space: true,
            ui_scale: 1.0,
            voice: String::new(),
            language: "nb".into(),
            ui_language: "auto".into(),
            hover_zoom: true,
            theme: 0,
            word_addin_wizard_dismissed: false,
            show_completions: true,
            show_grammar: true,
            last_notified_update_version: String::new(),
            model_size: "base".into(),
            stt_cloud_url: String::new(),
            stt_cloud_key: String::new(),
            stt_google_api_key: String::new(),
            cpu_checked: false,
            weak_cpu: false,
        }
    }
}

fn settings_path() -> PathBuf {
    let dir = if cfg!(target_os = "macos") {
        dirs::home_dir()
            .map(|h| h.join("Library/Application Support/Spell"))
            .unwrap_or_else(|| PathBuf::from("/tmp"))
    } else {
        dirs::config_dir()
            .map(|c| c.join("Spell"))
            .unwrap_or_else(|| PathBuf::from("."))
    };
    let _ = std::fs::create_dir_all(&dir);
    dir.join("settings.json")
}

/// First startup only: measure the CPU. A weak machine (too slow for local
/// Whisper) is switched to cloud transcription when a cloud server is
/// configured and the user still has the default speech mode. Stored in
/// settings so it runs once; users can still change the mode in Settings.
fn apply_first_run_cpu_check(mut s: UserSettings) -> UserSettings {
    if s.cpu_checked {
        return s;
    }
    let check = cpu_check::run();
    log!("CPU check: {}", check.detail);
    s.cpu_checked = true;
    s.weak_cpu = check.weak;
    if check.weak && s.whisper_mode == 1 && load_stt_cloud_config().is_configured() {
        s.whisper_mode = 2;
        log!("CPU check: weak CPU — speech recognition switched to cloud mode");
    }
    save_settings(&s);
    s
}

fn load_settings() -> UserSettings {
    let path = settings_path();
    match std::fs::read_to_string(&path) {
        Ok(json) => serde_json::from_str(&json).unwrap_or_default(),
        Err(_) => UserSettings::default(),
    }
}

fn save_settings(s: &UserSettings) {
    let path = settings_path();
    if let Ok(json) = serde_json::to_string_pretty(s) {
        let _ = std::fs::write(&path, json);
    }
}

/// Cloud-STT endpoint/credentials. Primary source is the S3-distributed
/// config file (fetched at startup by `downloader::refresh_stt_cloud_config`
/// — never in git/CI/binaries, rotatable without a release); non-empty
/// values in the local settings.json override it for dev machines.
#[derive(Default, Clone, serde::Deserialize)]
struct CloudSttConfig {
    #[serde(default)]
    stt_cloud_url: String,
    #[serde(default)]
    stt_cloud_key: String,
    #[serde(default)]
    stt_google_api_key: String,
}

impl CloudSttConfig {
    fn is_configured(&self) -> bool {
        !self.stt_cloud_url.is_empty() || !self.stt_google_api_key.is_empty()
    }
}

fn load_stt_cloud_config() -> CloudSttConfig {
    let mut cfg: CloudSttConfig = std::fs::read_to_string(downloader::stt_cloud_config_path())
        .ok()
        .and_then(|s| serde_json::from_str(&s).ok())
        .unwrap_or_default();
    let s = load_settings();
    if !s.stt_cloud_url.is_empty() {
        cfg.stt_cloud_url = s.stt_cloud_url;
        cfg.stt_cloud_key = s.stt_cloud_key;
    }
    if !s.stt_google_api_key.is_empty() {
        cfg.stt_google_api_key = s.stt_google_api_key;
    }
    cfg
}

// ── Sentence verdict cache ──────────────────────────────────────────────
// Caches the FINAL per-sentence check result (grammar errors + BERT-ranked
// spelling suggestions), keyed by normalized sentence text. Keying by text
// instead of paragraph/document identity means the cache survives Word's
// ParaID churn, document switches, focus roundtrips and (persisted to disk)
// app restarts — re-entering a document replays verdicts instantly instead
// of re-running SWI-Prolog + BERT over every sentence.

#[derive(Clone, serde::Serialize, serde::Deserialize)]
struct CachedSentenceError {
    is_grammar: bool,
    word: String,
    suggestion: String,
    explanation: String,
    rule_name: String,
    error_word: String,
    position: usize,
    top_candidates: Vec<String>,
}

#[derive(Default, Clone, serde::Serialize, serde::Deserialize)]
struct CachedSentenceVerdict {
    errors: Vec<CachedSentenceError>,
    /// Spelling results still in flight (waiting for BERT). Only replay
    /// entries with pending == 0 — a partial entry would silently drop the
    /// unresolved words. Entries stuck with pending > 0 (queue cleared by an
    /// app switch) are simply re-checked next scan.
    pending: u32,
}

const SENTENCE_CACHE_CAP: usize = 20_000;
// v7 invalidates persisted verdicts produced before the current Nynorsk
// ranking behavior. Cached suggestions are replayed ahead of live scoring.
const SENTENCE_CACHE_SCHEMA: &str = "lang-key-v8-diacritic-variants";

#[derive(Default, serde::Serialize, serde::Deserialize)]
struct SentenceCache {
    /// Bump when suggestion quality changes materially — mismatch discards.
    version: String,
    entries: std::collections::HashMap<String, CachedSentenceVerdict>,
}

fn sentence_cache_key(sentence: &str) -> String {
    sentence.trim().to_lowercase()
}

fn sentence_cache_key_for_language(lang_code: &str, sentence: &str) -> String {
    format!("{}:{}", lang_code, sentence_cache_key(sentence))
}

fn sentence_cache_path() -> PathBuf {
    settings_path().with_file_name("sentence_cache.json")
}

fn sentence_cache_version(installed_version: Option<&str>) -> String {
    let app_version = installed_version.unwrap_or(env!("CARGO_PKG_VERSION"));
    format!("{}:{}", app_version, SENTENCE_CACHE_SCHEMA)
}

fn sentence_cache_entry_replayable(v: &CachedSentenceVerdict) -> bool {
    v.pending == 0
}

/// A spelling correction inserted by Spell is authoritative for the short
/// bridge-echo window. Remove only the cached consonant-variant verdict for
/// that inserted token so an older self-correction cannot be replayed.
fn remove_cached_variant_output(
    cache: &mut SentenceCache,
    lang_code: &str,
    replacement: &str,
) -> usize {
    let prefix = format!("{}:", lang_code);
    let mut removed = 0usize;
    for (key, verdict) in &mut cache.entries {
        if !key.starts_with(&prefix) {
            continue;
        }
        let before = verdict.errors.len();
        verdict.errors.retain(|error| {
            error.is_grammar
                || error.rule_name != "stavefeil_variant_bert"
                || !error.word.eq_ignore_ascii_case(replacement)
        });
        removed += before - verdict.errors.len();
    }
    removed
}

fn load_sentence_cache(installed_version: Option<&str>) -> SentenceCache {
    let cur = sentence_cache_version(installed_version);
    // Debug builds start with a cold cache every launch so testing is
    // realistic (no verdicts leaking in from a previous run). Release keeps
    // the disk cache so documents re-open instantly across app restarts.
    #[cfg(debug_assertions)]
    {
        let _ = std::fs::remove_file(sentence_cache_path());
        return SentenceCache { version: cur, ..Default::default() };
    }
    #[cfg(not(debug_assertions))]
    match std::fs::read_to_string(sentence_cache_path()) {
        Ok(json) => {
            let c: SentenceCache = serde_json::from_str(&json).unwrap_or_default();
            if c.version == cur { c } else { SentenceCache { version: cur, ..Default::default() } }
        }
        Err(_) => SentenceCache { version: cur, ..Default::default() },
    }
}

fn save_sentence_cache(c: &SentenceCache) {
    if let Ok(json) = serde_json::to_string(c) {
        let _ = std::fs::write(sentence_cache_path(), json);
    }
}

/// Truncate a string to at most `max` bytes, backing up to the nearest char boundary.
/// Compute boost multiplier for a candidate word based on document frequency and user dictionary.
/// Returns 1.0 (no boost) for common function words or words not in doc/user_dict.
pub fn compute_boost(
    word: &str,
    doc_word_counts: &HashMap<String, u16>,
    user_dict: Option<&user_dict::UserDict>,
    wordfreq: Option<&HashMap<String, u64>>,
    lang: &dyn language::LanguageBundle,
) -> f32 {
    let lower = word.to_lowercase();
    let common_threshold = lang.wordfreq_common_threshold();
    // Never boost common function words (top ~31 in Norwegian: og, er, for, til, av, det, ...)
    if wordfreq.and_then(|wf| wf.get(&lower)).map_or(false, |&f| f >= common_threshold) {
        return 1.0;
    }
    let in_doc = doc_word_counts.get(&lower).copied().unwrap_or(0) >= 2;
    let in_user = user_dict.map_or(false, |ud| ud.has_word(&lower));
    match (in_doc, in_user) {
        (true, true)   => 1.6,  // strongest: in both document and user dict
        (false, true)  => 1.3,  // moderate: user's validated vocabulary
        (true, false)  => 1.25, // mild: topic word in current document
        (false, false) => 1.0,
    }
}

fn rescore_spelling_response<F>(
    scored_candidates: &[(String, f32)],
    original_candidates: &[(String, f32)],
    mut boost_for: F,
) -> Vec<(String, f32)>
where
    F: FnMut(&str) -> f32,
{
    let ortho_map: HashMap<String, f32> = original_candidates.iter().cloned().collect();
    let worker_already_applied_ortho = original_candidates.is_empty();
    let mut rescored: Vec<(String, f32)> = scored_candidates
        .iter()
        .map(|(candidate, worker_score)| {
            let ortho_weight = if worker_already_applied_ortho {
                1.0
            } else {
                ortho_map.get(candidate).copied().unwrap_or(0.5).sqrt()
            };
            (
                candidate.clone(),
                worker_score * ortho_weight * boost_for(candidate),
            )
        })
        .collect();
    rescored.sort_by(|a, b| b.1.partial_cmp(&a.1).unwrap_or(std::cmp::Ordering::Equal));
    rescored
}

fn trunc(s: &str, max: usize) -> &str {
    if s.len() <= max { return s; }
    let mut end = max;
    while end > 0 && !s.is_char_boundary(end) { end -= 1; }
    &s[..end]
}

#[cfg(target_os = "windows")]
fn windows_notepad_non_prose_viewer(app: &platform::ForegroundApp) -> bool {
    if app.exe_name != "notepad.exe" {
        return false;
    }
    let title = app.title.to_lowercase();
    [
        ".log", ".json", ".toml", ".yaml", ".yml", ".rs", ".py", ".js", ".ts", ".tsx",
        ".jsx", ".css", ".html", ".xml",
    ]
    .iter()
    .any(|ext| title.contains(ext))
}

#[cfg(not(target_os = "windows"))]
fn windows_notepad_non_prose_viewer(_app: &platform::ForegroundApp) -> bool {
    false
}

fn normalized_contains_sentence(doc: &str, sentence: &str) -> bool {
    let needle = sentence.split_whitespace().collect::<Vec<_>>().join(" ").to_lowercase();
    if needle.is_empty() {
        return true;
    }
    doc.split_whitespace()
        .collect::<Vec<_>>()
        .join(" ")
        .to_lowercase()
        .contains(&needle)
}

fn looks_like_slack_window_dump(doc: &str) -> bool {
    if doc.len() < 1000 {
        return false;
    }

    let doc_lower = doc.to_lowercase();
    [
        "show workspace switcher",
        "back in history",
        "forward in history",
        "chat with slackbot",
        "drafts & sent",
        "jump to date",
        "toggle file",
        "message ready to be sent",
        "processing uploaded file",
    ]
    .iter()
    .filter(|marker| doc_lower.contains(**marker))
    .count() >= 3
}

use nostos_cognio::baseline::{compute_baseline_with, Baselines};
use nostos_cognio::complete::{complete_word, grammar_filter, GrammarCheckResult, Completion};
use nostos_cognio::embeddings::EmbeddingStore;
use nostos_cognio::grammar::swipl_checker::SwiGrammarChecker;
use nostos_cognio::grammar::types::GrammarError;
use nostos_cognio::model::Model;
use nostos_cognio::prefix_index::{self, PrefixIndex};
use nostos_cognio::wordfreq;

// --- Grammar checker abstraction ---

pub(crate) enum AnyChecker {
    Swi(SwiGrammarChecker),
}

// SAFETY: AnyChecker is only ever accessed from one thread at a time.
// SWI-Prolog's raw pointers (PredicateT) are !Send, but the grammar actor
// ensures single-threaded access via mpsc channel serialization.
unsafe impl Send for AnyChecker {}

impl AnyChecker {
    fn has_word(&self, word: &str) -> bool {
        match self {
            AnyChecker::Swi(c) => c.has_word(word),
        }
    }

    fn prefix_lookup(&self, prefix: &str, limit: usize) -> Vec<String> {
        match self {
            AnyChecker::Swi(c) => c.prefix_lookup(prefix, limit),
        }
    }

    fn check_sentence(&mut self, text: &str) -> Vec<GrammarError> {
        match self {
            AnyChecker::Swi(c) => c.check_sentence(text),
        }
    }

    fn has_error(&mut self, text: &str) -> bool {
        match self {
            AnyChecker::Swi(c) => c.has_error(text),
        }
    }

    fn check_sentence_full(&mut self, text: &str) -> nostos_cognio::grammar::types::CheckResult {
        match self {
            AnyChecker::Swi(c) => c.check_sentence_full(text),
        }
    }

    fn check_sentence_full_with_doc(&mut self, text: &str, doc_text: &str) -> nostos_cognio::grammar::types::CheckResult {
        match self {
            AnyChecker::Swi(c) => c.check_sentence_full_with_doc(text, doc_text),
        }
    }

    fn check_sentence_full_with_compound(&mut self, text: &str, doc_text: &str, is_compound: Option<&dyn Fn(&str) -> bool>) -> nostos_cognio::grammar::types::CheckResult {
        match self {
            AnyChecker::Swi(c) => c.check_sentence_full_with_compound(text, doc_text, is_compound),
        }
    }

    fn fuzzy_lookup(&self, word: &str, max_distance: u32) -> Vec<(String, u32)> {
        match self {
            AnyChecker::Swi(c) => c.fuzzy_lookup(word, max_distance),
        }
    }

    fn suggest_compound(&self, word: &str) -> Option<String> {
        match self {
            AnyChecker::Swi(c) => c.suggest_compound(word),
        }
    }

    /// Get the set of POS tags for a word from the dictionary
    fn pos_set(&self, word: &str) -> std::collections::HashSet<String> {
        let analyzer = match self {
            AnyChecker::Swi(c) => c.analyzer().clone(),
        };
        let mut pos = std::collections::HashSet::new();
        if let Some(readings) = analyzer.dict_lookup(word) {
            for r in &readings {
                pos.insert(r.pos.to_string());
            }
        }
        pos
    }

    /// Split unpunctuated text into sentences using Prolog sentence boundary detection.
    /// Returns None if not using SWI checker or no boundaries found.
    /// Validates that each resulting sub-sentence has at least one likely verb —
    /// rejects splits that produce verbless fragments like "I huset." or "Kaker og brus."
    fn split_by_prolog(&mut self, text: &str) -> Option<Vec<String>> {
        match self {
            AnyChecker::Swi(c) => {
                let sentences = nostos_cognio::punctuation::split_by_prolog(c, text);
                if sentences.len() <= 1 {
                    return None;
                }
                // Validate: every sub-sentence must have at least one likely verb.
                let analyzer = c.analyzer().clone();
                for sent in &sentences {
                    let stripped = sent.trim_end_matches(|ch: char| ch == '.' || ch == '!' || ch == '?').trim();
                    if !nostos_cognio::punctuation::has_likely_verb_in_sentence(&analyzer, stripped) {
                        eprintln!("Grammar: rejecting Prolog split — '{}' has no likely verb", stripped);
                        return None;
                    }
                }
                // Validate: every sub-sentence must pass grammar check.
                // Rejects splits like "Jeg liker." + "Å gikk tur." where sub-sentences have errors.
                for sent in &sentences {
                    let errors = c.check_sentence(sent);
                    if !errors.is_empty() {
                        eprintln!("Grammar: rejecting Prolog split — '{}' has {} grammar errors", sent, errors.len());
                        return None;
                    }
                }
                Some(sentences)
            }
            _ => None,
        }
    }

}

// --- Error list for spelling and grammar ---

#[derive(Clone, Debug)]
pub(crate) enum ErrorCategory {
    Spelling,
    Grammar,
    SentenceBoundary,
}

#[derive(Clone, Debug)]
pub(crate) struct WritingError {
    pub(crate) category: ErrorCategory,
    pub(crate) word: String,
    pub(crate) suggestion: String,
    pub(crate) explanation: String,
    pub(crate) rule_name: String,
    /// The sentence text containing the error
    pub(crate) sentence_context: String,
    /// Character offset of the sentence in the document (for position-aware duplicate handling)
    pub(crate) doc_offset: usize,
    /// Alternative index (0 = primary, >0 = secondary alternatives for grammar)
    pub(crate) position: usize,
    /// true if user clicked "Ignorer"
    pub(crate) ignored: bool,
    /// Absolute char offset of the error word in the document (for underline marking)
    pub(crate) word_doc_start: usize,
    /// Absolute char end offset of the error word in the document
    pub(crate) word_doc_end: usize,
    /// Whether we've applied a red wavy underline for this error
    pub(crate) underlined: bool,
    /// Pinned to top of error list (newly found at word boundary)
    pub(crate) pinned: bool,
    /// Paragraph ID from Word Add-in (for error removal when sentence changes)
    pub(crate) paragraph_id: String,
    /// The specific trigger word for grammar errors (what gets underlined)
    pub(crate) error_word: String,
    /// Top spelling candidates (for inline display next to the best suggestion)
    pub(crate) top_candidates: Vec<String>,
}

fn writing_error_identity_key(e: &WritingError) -> String {
    let category = match &e.category {
        ErrorCategory::Spelling => "spelling",
        ErrorCategory::Grammar => "grammar",
        ErrorCategory::SentenceBoundary => "boundary",
    };
    let trigger = if e.error_word.is_empty() {
        e.word.as_str()
    } else {
        e.error_word.as_str()
    };
    format!(
        "{}|{}|{}|{}|{}|{}|{}",
        category,
        e.paragraph_id,
        e.doc_offset,
        e.sentence_context.to_lowercase(),
        e.rule_name,
        trigger.to_lowercase(),
        e.position
    )
}

fn same_sentence_occurrence(
    existing_paragraph_id: &str,
    existing_sentence: &str,
    existing_doc_offset: usize,
    paragraph_id: &str,
    sentence: &str,
    doc_offset: usize,
) -> bool {
    existing_doc_offset == doc_offset
        && (existing_paragraph_id == paragraph_id
            || (!sentence.is_empty() && existing_sentence == sentence))
}

fn sentence_occurrences_with_offsets(
    clean_text: &str,
    sentences: &[String],
    char_start: usize,
) -> Vec<(String, usize)> {
    let clean_lower = clean_text.to_lowercase();
    let mut search_from = 0usize;

    sentences
        .iter()
        .map(|sentence_text| {
            let sent_lower = sentence_text.to_lowercase();
            let sent_offset = clean_lower[search_from..]
                .find(&sent_lower)
                .map(|pos| search_from + pos)
                .unwrap_or(search_from);
            let doc_offset = char_start
                + clean_text[..sent_offset.min(clean_text.len())]
                    .chars()
                    .count();
            search_from = sent_offset + sent_lower.len();
            (sentence_text.clone(), doc_offset)
        })
        .collect()
}

/// Check the caret sentence before the rest of the paragraph so the first
/// underline can appear without waiting for every later sentence.
fn sentence_check_order(
    occurrences: &[(String, usize)],
    cursor_offset: Option<usize>,
) -> Vec<usize> {
    let mut order: Vec<usize> = (0..occurrences.len()).collect();
    let Some(cursor) = cursor_offset else {
        return order;
    };
    let caret_idx = occurrences.iter().position(|(sentence, doc_offset)| {
        let end = doc_offset.saturating_add(sentence.chars().count());
        cursor >= *doc_offset && cursor <= end
    }).or_else(|| {
        occurrences
            .iter()
            .rposition(|(_, doc_offset)| *doc_offset <= cursor)
    });
    if let Some(idx) = caret_idx {
        order.retain(|i| *i != idx);
        order.insert(0, idx);
    }
    order
}

fn writing_error_has_visible_panel_text(e: &WritingError) -> bool {
    match e.category {
        ErrorCategory::Spelling => {
            let word = e.word.trim();
            let suggestion = e.suggestion.trim();
            !word.is_empty()
                && (suggestion.is_empty() || spelling_correction_changes_word(word, suggestion))
        }
        ErrorCategory::Grammar => {
            !e.suggestion.trim().is_empty()
                || !e.error_word.trim().is_empty()
                || !e.word.trim().is_empty()
                || !e.explanation.trim().is_empty()
        }
        ErrorCategory::SentenceBoundary => {
            !e.word.trim().is_empty() || !e.suggestion.trim().is_empty()
        }
    }
}

#[derive(Clone)]
struct SpellingQueueItem {
    word: String,
    sentence_ctx: String,
    paragraph_id: String,
}

#[derive(Clone)]
struct PendingComMidwordCheck {
    para_id: String,
    text: String,
    char_start: usize,
    cursor_offset: Option<usize>,
    due_at: Instant,
}

fn word_token_at_position(sentence_ctx: &str, error_word: &str, position: usize) -> Option<String> {
    let word_lower = error_word.to_lowercase();
    let mut fallback = None;
    let mut token_idx = 0usize;
    for token in sentence_ctx.split_whitespace() {
        let clean = clean_word_token(token);
        if clean.is_empty() {
            continue;
        }
        if clean.to_lowercase() == word_lower {
            if token_idx == position {
                return Some(clean.to_string());
            }
            if fallback.is_none() {
                fallback = Some(clean.to_string());
            }
        }
        token_idx += 1;
    }
    fallback
}

/// Find a word within a sentence and return (doc_start, doc_end) in absolute char offsets.
/// `error_word` = the word to find, `sentence_ctx` = the sentence text,
/// `doc_offset` = char offset of the sentence in the document.
fn find_word_doc_range_at_position(
    error_word: &str,
    sentence_ctx: &str,
    doc_offset: usize,
    token_position: Option<usize>,
) -> (usize, usize) {
    if let Some(position) = token_position {
        let word_lower = error_word.to_lowercase();
        let mut token_idx = 0usize;
        let mut token_start_byte = None;
        let mut token_start_char = 0usize;
        let mut char_pos = 0usize;

        for (byte_idx, ch) in sentence_ctx.char_indices() {
            if ch.is_whitespace() {
                if let Some(start_byte) = token_start_byte.take() {
                    let token = &sentence_ctx[start_byte..byte_idx];
                    let clean = clean_word_token(token);
                    if !clean.is_empty() {
                        if token_idx == position && clean.to_lowercase() == word_lower {
                            let clean_byte = token.find(clean).unwrap_or(0);
                            let clean_start = token[..clean_byte].chars().count();
                            let start = doc_offset + token_start_char + clean_start;
                            return (start, start + clean.chars().count());
                        }
                        token_idx += 1;
                    }
                }
            } else if token_start_byte.is_none() {
                token_start_byte = Some(byte_idx);
                token_start_char = char_pos;
            }
            char_pos += 1;
        }

        if let Some(start_byte) = token_start_byte {
            let token = &sentence_ctx[start_byte..];
            let clean = clean_word_token(token);
            if !clean.is_empty() && token_idx == position && clean.to_lowercase() == word_lower {
                let clean_byte = token.find(clean).unwrap_or(0);
                let clean_start = token[..clean_byte].chars().count();
                let start = doc_offset + token_start_char + clean_start;
                return (start, start + clean.chars().count());
            }
        }
    }

    let word_lower = error_word.to_lowercase();
    let sent_lower = sentence_ctx.to_lowercase();
    // Find word at a word boundary in the sentence
    let chars: Vec<char> = sent_lower.chars().collect();
    let word_chars: Vec<char> = word_lower.chars().collect();
    let wlen = word_chars.len();
    for i in 0..chars.len().saturating_sub(wlen.saturating_sub(1)) {
        if i > 0 && chars[i - 1].is_alphanumeric() { continue; }
        let end = i + wlen;
        if end < chars.len() && chars[end].is_alphanumeric() { continue; }
        if &chars[i..end] == &word_chars[..] {
            return (doc_offset + i, doc_offset + end);
        }
    }
    // Fallback: whole sentence range
    (doc_offset, doc_offset + sentence_ctx.chars().count())
}

// --- Data paths ---

fn data_dir() -> PathBuf {
    // Try both Mac layout (../contexter-repo) and Windows layout (../../contexter-repo)
    let mac = PathBuf::from(env!("CARGO_MANIFEST_DIR")).join("../contexter-repo/training-data");
    if mac.exists() { return mac; }
    PathBuf::from(env!("CARGO_MANIFEST_DIR")).join("../../contexter-repo/training-data")
}

#[cfg(target_os = "windows")]
fn whisper_dll_dir() -> PathBuf {
    fn dir_with_whisper_dll(dir: PathBuf) -> Option<PathBuf> {
        dir.join("whisper.dll").is_file().then_some(dir)
    }

    if let Some(dir) = std::env::var_os("WHISPER_DIR").and_then(|p| dir_with_whisper_dll(PathBuf::from(p))) {
        return dir;
    }

    if let Some(dir) = std::env::var_os("WHISPER_DLL")
        .map(PathBuf::from)
        .filter(|p| p.is_file())
        .and_then(|p| p.parent().map(PathBuf::from))
    {
        return dir;
    }

    if let Some(dir) = platform::windows::bundled_frameworks_dir().and_then(dir_with_whisper_dll) {
        return dir;
    }

    if let Ok(exe) = std::env::current_exe() {
        if let Some(exe_dir) = exe.parent() {
            if let Some(dir) = dir_with_whisper_dll(exe_dir.join("Frameworks")) {
                return dir;
            }
            if let Some(dir) = dir_with_whisper_dll(exe_dir.to_path_buf()) {
                return dir;
            }
        }
    }

    if let Some(dir) = std::env::var_os("LOCALAPPDATA")
        .map(PathBuf::from)
        .and_then(|p| dir_with_whisper_dll(p.join("Spell").join("current").join("Frameworks")))
    {
        return dir;
    }

    PathBuf::from(env!("CARGO_MANIFEST_DIR")).join("../../whisper-build/bin/Release")
}

fn spell_window_icon() -> Option<Arc<egui::IconData>> {
    static ICON: std::sync::OnceLock<Option<Arc<egui::IconData>>> = std::sync::OnceLock::new();

    ICON.get_or_init(|| {
        let image = image::load_from_memory(include_bytes!("../assets/Spell-1024.png"))
            .ok()?
            .into_rgba8();
        let (width, height) = image.dimensions();
        Some(Arc::new(egui::IconData {
            rgba: image.into_raw(),
            width,
            height,
        }))
    })
    .clone()
}

fn spell_viewport_builder() -> egui::ViewportBuilder {
    let builder = egui::ViewportBuilder::default();
    if let Some(icon) = spell_window_icon() {
        builder.with_icon(icon)
    } else {
        builder
    }
}

/// Resolve a data file path: use S3-downloaded cache if available, otherwise
/// fall back to the language trait path (local dev layout).
fn cached_or_trait(cached: &std::path::Path, trait_path: PathBuf) -> PathBuf {
    if cached.exists() { cached.to_path_buf() } else { trait_path }
}

fn cached_mtag_fst_path(lang: &dyn language::LanguageBundle) -> PathBuf {
    let cache = downloader::data_dir();
    let code = lang.code();
    let lang_dir = cache.join(format!("lang/{}", code));
    let fst_name = match code {
        "nn" => "fullform_nn.mfst",
        "en" => "fullform_en.mfst",
        _ => "fullform_bm.mfst",
    };
    cached_or_trait(&lang_dir.join(fst_name), lang.mtag_fst_path())
}

fn cross_language_codes(active_code: &str) -> &'static [&'static str] {
    match active_code {
        "en" => &["nb", "nn"],
        "nb" | "nn" | "no" => &["en"],
        _ => &[],
    }
}

fn load_cross_language_analyzers(active_code: &str) -> Vec<(String, Arc<mtag::Analyzer>)> {
    let mut analyzers = Vec::new();
    for code in cross_language_codes(active_code) {
        let Ok(lang) = language::resolve_language(code) else {
            continue;
        };
        let path = cached_mtag_fst_path(&*lang);
        if !path.exists() {
            log!("Cross-language barrier: dictionary for '{}' missing at {}", code, path.display());
            continue;
        }
        match mtag::Analyzer::new(&path) {
            Ok(analyzer) => {
                log!("Cross-language barrier: loaded '{}' dictionary ({} entries)", code, analyzer.dict_size());
                analyzers.push(((*code).to_string(), Arc::new(analyzer)));
            }
            Err(e) => log!("Cross-language barrier: failed to load '{}' dictionary: {}", code, e),
        }
    }
    analyzers
}

fn contains_norwegian_letters(text: &str) -> bool {
    text.chars().any(|c| {
        matches!(
            c,
            '\u{00e6}' | '\u{00f8}' | '\u{00e5}' | '\u{00c6}' | '\u{00d8}' | '\u{00c5}'
        )
    })
}

fn is_word_scoped_paragraph_id(paragraph_id: &str) -> bool {
    if paragraph_id.is_empty() {
        return false;
    }

    #[cfg(target_os = "windows")]
    {
        paragraph_id.chars().all(|c| c.is_ascii_digit())
    }

    #[cfg(target_os = "macos")]
    {
        !paragraph_id.starts_with("ax:") && !paragraph_id.starts_with("browser:")
    }

    #[cfg(not(any(target_os = "windows", target_os = "macos")))]
    {
        false
    }
}

fn paragraph_id_matches_bridge(paragraph_id: &str, bridge_name: &str) -> bool {
    match bridge_name {
        "Browser" => paragraph_id.starts_with("browser:"),
        "Accessibility" | "Accessibility (macOS)" => {
            paragraph_id.starts_with("uia:") || paragraph_id.starts_with("ax:")
        }
        "Word COM" | "Word Add-in" => is_word_scoped_paragraph_id(paragraph_id),
        _ => false,
    }
}

/// All but the trailing offset identifies one browser editor route. The offset
/// changes as the caret moves, while a tab/frame/editor switch must reset
/// browser-owned error state.
fn browser_route_key(paragraph_id: &str) -> Option<&str> {
    let route_and_offset = paragraph_id.strip_prefix("browser:")?;
    route_and_offset.rsplit_once(':').map(|(route, _)| route)
}

/// UIA paragraph IDs are `uia:{editor}:{offset}` (or the legacy `uia:{offset}`).
/// The editor prefix must change when Teams chats or Notepad tabs change so two
/// documents cannot share the same `uia:0` error rows.
fn uia_route_key(paragraph_id: &str) -> Option<&str> {
    let rest = paragraph_id.strip_prefix("uia:")?;
    Some(rest.rsplit_once(':').map(|(route, _)| route).unwrap_or(rest))
}

fn normalize_window_title(title: &str) -> String {
    title.trim().trim_start_matches('*').trim().to_string()
}

fn editor_identity_key(pid: u32, hwnd: isize, title: &str, focused: &str) -> String {
    format!("{pid}:{hwnd}:{}:{focused}", normalize_window_title(title))
}

fn notepad_same_pid_tab_switched(previous_title: &str, next_title: &str) -> bool {
    !previous_title.is_empty()
        && normalize_window_title(previous_title) != normalize_window_title(next_title)
        && !platform::notepad_title_change_is_typing(previous_title, next_title)
}

fn writing_editor_changed(previous: &str, next: &str) -> bool {
    !previous.is_empty() && !next.is_empty() && previous != next
}

/// Notepad can publish the window key before the focused editor id is known.
/// Filling that missing suffix is the same document, not a tab switch.
fn writing_editor_identity_refined(previous: &str, next: &str) -> bool {
    previous.ends_with(':') && next.starts_with(previous) && next.len() > previous.len()
}

/// Word COM can stay the last successful bridge after focus leaves Word.
/// The background paragraph probe must not keep scanning Word while another
/// app is foreground, or Word paragraphs leak into the new surface.
fn word_bulk_probe_allowed(word_foreground: bool, active_bridge: &str) -> bool {
    word_foreground && active_bridge == "Word COM"
}

/// Slack, Explorer, and other non-writing hops must leave the previous
/// writing route intact so the same editor can be restored later.
/// Visible errors and `/errors` are suspended separately while that hop
/// is focused.
fn pid_switch_clears_writing_route(now_writing_surface: bool) -> bool {
    now_writing_surface
}

/// Cursor, Slack, Explorer, and other unsupported apps should hide the
/// active writing context. Spell's own window keeps the current session
/// so toolbar clicks still work.
fn unsupported_foreground_suspends_writing_context(
    now_our_app: bool,
    now_writing_surface: bool,
    now_known_external: bool,
) -> bool {
    now_known_external && !now_our_app && !now_writing_surface
}

/// Restore a parked writing session only when the same editor comes back.
fn parked_writing_session_matches(
    parked_pid: u32,
    parked_editor_key: &str,
    fg_pid: u32,
    editor_key: &str,
) -> bool {
    parked_pid != 0
        && parked_pid == fg_pid
        && (parked_editor_key.is_empty()
            || editor_key.is_empty()
            || parked_editor_key == editor_key)
}

/// Route ownership is stricter than bridge ownership. A Browser bridge can
/// serve many tabs and editor instances, while macOS Word Add-in and AX are
/// separate producers even when they target the same foreground application.
fn route_key_for_context(bridge_name: &str, paragraph_id: &str, owner_pid: u32) -> String {
    match bridge_name {
        "Browser" => browser_route_key(paragraph_id)
            .map(|route| format!("browser:{route}"))
            .unwrap_or_else(|| "browser:unknown".to_string()),
        "Word COM" => format!("windows:word-com:{owner_pid}"),
        "Word Add-in" => format!("macos:word-addin:{owner_pid}"),
        "Accessibility (macOS)" => format!("macos:accessibility:{owner_pid}"),
        "Accessibility" => uia_route_key(paragraph_id)
            .map(|route| format!("windows:accessibility:{owner_pid}:{route}"))
            .unwrap_or_else(|| format!("windows:accessibility:{owner_pid}")),
        other => format!("bridge:{other}:{owner_pid}"),
    }
}

/// Grammar work is asynchronous, so paragraph identity alone is insufficient
/// when two editor routes can emit similarly-shaped paragraphs. A response is
/// only allowed to update the currently owned route.
fn async_response_matches_active_route(active_route_key: &str, response_route_key: &str) -> bool {
    !active_route_key.is_empty() && active_route_key == response_route_key
}

fn error_paragraph_matches_bridge(paragraph_id: &str, bridge_name: &str) -> bool {
    paragraph_id.is_empty() || paragraph_id_matches_bridge(paragraph_id, bridge_name)
}

fn error_paragraph_matches_surface(
    paragraph_id: &str,
    bridge_name: &str,
    _macos_word_foreground: bool,
) -> bool {
    // The Word Add-in and macOS Accessibility fallback are independent
    // routes. Showing both sources while Word is foreground mixes document
    // events from the Add-in with AX's transient text snapshot.
    error_paragraph_matches_bridge(paragraph_id, bridge_name)
}

fn spelling_error_still_present(check_text: &str, word: &str, sentence_context: &str) -> bool {
    let word_lower = word.to_lowercase();
    let word_present = check_text
        .split(|c: char| !c.is_alphanumeric())
        .any(|candidate| candidate == word_lower);
    if !word_present {
        return false;
    }

    let sentence_lower = sentence_context.trim().to_lowercase();
    sentence_lower.is_empty() || check_text.contains(&sentence_lower)
}

/// A spelling row with the same source and replacement cannot fix anything.
/// Keep case-only corrections valid, because those are actionable.
fn spelling_correction_changes_word(word: &str, suggestion: &str) -> bool {
    let word = word.trim();
    let suggestion = suggestion.trim();
    !word.is_empty() && !suggestion.is_empty() && word != suggestion
}

/// Prefer the current sentence at a tracked document offset when it is still
/// available. A correction elsewhere in that sentence changes its full text,
/// but must not make the other misspelled words in the sentence disappear.
///
/// Returns `None` when the stored offset no longer resolves to a sentence, so
/// callers can use the stricter whole-sentence fallback for stale errors.
fn spelling_error_still_present_at_sentence_offset(
    paragraph_text: &str,
    word: &str,
    doc_offset: usize,
    paragraph_doc_start: usize,
) -> Option<bool> {
    let sentence_offset = doc_offset.checked_sub(paragraph_doc_start)?;
    let (sentence, _) = split_sentences_with_offsets(paragraph_text)
        .into_iter()
        .find(|(_, offset)| *offset == sentence_offset)?;
    let word_lower = word.to_lowercase();
    Some(sentence
        .split_whitespace()
        .map(clean_word_token)
        .any(|token| token.to_lowercase() == word_lower))
}

fn spelling_error_still_present_in_tracked_paragraph(
    paragraph_text: &str,
    word: &str,
    sentence_context: &str,
    doc_offset: usize,
    paragraph_doc_start: Option<usize>,
) -> bool {
    if let Some(paragraph_doc_start) = paragraph_doc_start {
        if let Some(still_present) = spelling_error_still_present_at_sentence_offset(
            paragraph_text,
            word,
            doc_offset,
            paragraph_doc_start,
        ) {
            return still_present;
        }
    }

    spelling_error_still_present(paragraph_text, word, sentence_context)
}

/// A Word Add-in paragraph update that exactly matches Spell's own replacement
/// only changes one spelling token. Keep the other spelling rows in that
/// sentence while the fresh paragraph state arrives; grammar must be checked
/// again because a replacement can change the sentence-level analysis.
fn keep_error_during_verified_addin_replacement(
    addin_replacement_echo: bool,
    category: &ErrorCategory,
) -> bool {
    addin_replacement_echo && matches!(category, ErrorCategory::Spelling)
}

fn apply_original_initial_case(raw: &str, original: &str) -> String {
    let mut s = raw.trim_matches(|c: char| c.is_whitespace() || c.is_control()).to_string();
    if s.is_empty() {
        return s;
    }

    let alpha_count = original.chars().filter(|c| c.is_alphabetic()).count();
    let original_all_upper = alpha_count >= 2
        && original
            .chars()
            .filter(|c| c.is_alphabetic())
            .all(|c| c.is_uppercase());
    if original_all_upper {
        return s.to_uppercase();
    }

    let Some(original_first) = original.chars().find(|c| c.is_alphabetic()) else {
        return s;
    };
    let Some(suggestion_first) = s.chars().next() else {
        return s;
    };

    let replacement = if original_first.is_uppercase() {
        suggestion_first.to_uppercase().to_string()
    } else if original_first.is_lowercase() {
        suggestion_first.to_lowercase().to_string()
    } else {
        return s;
    };
    let first_len = suggestion_first.len_utf8();
    s.replace_range(..first_len, &replacement);
    s
}

fn capitalize_first_alpha(raw: &str) -> String {
    let mut out = String::with_capacity(raw.len());
    let mut changed = false;
    for c in raw.chars() {
        if !changed && c.is_alphabetic() {
            out.extend(c.to_uppercase());
            changed = true;
        } else {
            out.push(c);
        }
    }
    out
}

fn clean_word_token(raw: &str) -> &str {
    raw.trim_matches(|c: char| {
        c.is_ascii_punctuation()
            || c == '\u{00ab}'
            || c == '\u{00bb}'
            || c == '\u{201c}'
            || c == '\u{201d}'
            || c == '\u{2018}'
            || c == '\u{2019}'
    })
}

fn is_simple_titlecase_word(word: &str) -> bool {
    let mut alpha = word.chars().filter(|c| c.is_alphabetic());
    let Some(first) = alpha.next() else {
        return false;
    };
    first.is_uppercase() && alpha.all(|c| c.is_lowercase())
}

fn is_all_upper_word(word: &str) -> bool {
    let mut saw_alpha = false;
    for c in word.chars().filter(|c| c.is_alphabetic()) {
        saw_alpha = true;
        if !c.is_uppercase() {
            return false;
        }
    }
    saw_alpha
}

fn has_mixed_non_titlecase(word: &str) -> bool {
    let has_upper = word.chars().any(|c| c.is_alphabetic() && c.is_uppercase());
    let has_lower = word.chars().any(|c| c.is_alphabetic() && c.is_lowercase());
    has_upper && has_lower && !is_simple_titlecase_word(word)
}

fn sentence_starts_with_word(sentence: &str, word: &str) -> bool {
    sentence
        .split_whitespace()
        .map(clean_word_token)
        .find(|w| !w.is_empty())
        .map(|first| first == word)
        .unwrap_or(false)
}

fn should_skip_cross_language_match(active_dist: u32, foreign_dist: u32, foreign_context_score: usize) -> bool {
    foreign_dist == 0
        || foreign_dist < active_dist
        || (foreign_context_score >= 2 && foreign_dist <= active_dist)
        || (foreign_context_score >= 2 && active_dist > 1 && foreign_dist <= 2)
}

fn should_surface_unknown_spelling(
    is_user_dictionary_word: bool,
    is_cross_language_word: bool,
) -> bool {
    // `unknown_words` comes from the grammar actor's full token analysis. It
    // can mark a token unknown even when Analyzer::has_word reports a guessed
    // fallback reading. Trust the full analysis here; otherwise Norwegian
    // typos such as "gik" and "Bergeen" are silently hidden.
    !is_user_dictionary_word && !is_cross_language_word
}

fn known_word_spelling_variants_for_analyzer(
    analyzer: &mtag::Analyzer,
    language_code: &str,
    clean: &str,
) -> Vec<String> {
    let lower = clean.to_lowercase();
    let mut variants = Vec::new();

    if language_code != "en" {
        let short_diacritic = match lower.as_str() {
            "pa" => Some("på"),
            "ar" => Some("år"),
            "tæl" => Some("til"),
            _ => None,
        };
        if let Some(candidate) = short_diacritic {
            if analyzer.has_word(candidate) {
                variants.push(candidate.to_string());
            }
        }
    }

    if analyzer.has_word(&lower) {
        let kt_gt_alt = if lower.ends_with("kt") {
            Some(format!("{}gt", &lower[..lower.len() - 2]))
        } else if lower.ends_with("gt") {
            Some(format!("{}kt", &lower[..lower.len() - 2]))
        } else {
            None
        };
        if let Some(alt) = kt_gt_alt.filter(|alt| analyzer.has_word(alt)) {
            variants.push(alt);
        }

        if lower.chars().count() >= 4 {
            let orig_pos = reading_pos_set(analyzer, &lower);
            for variant in consonant_variants(&lower) {
                if !analyzer.has_word(&variant) {
                    continue;
                }
                let variant_pos = reading_pos_set(analyzer, &variant);
                if orig_pos.intersection(&variant_pos).next().is_some() {
                    variants.push(variant);
                }
            }
        }
    }

    variants.retain(|variant| variant != &lower);
    variants.sort();
    variants.dedup();
    variants
}

/// A valid word may still be a typo for a word with æ/ø/å typed without
/// the special letter ("boker" for "bøker", "gar" for "går"). Offer the
/// single-letter swap only when the variant is far more common, so pairs
/// where both words are normal ("for"/"før") are left alone; BERT then
/// decides in context.
const DIACRITIC_VARIANT_MIN_RATIO: u64 = 20;

fn diacritic_variants_by_frequency(
    analyzer: &mtag::Analyzer,
    lang: &str,
    lower: &str,
    wordfreq: &HashMap<String, u64>,
) -> Vec<String> {
    if !matches!(lang, "nb" | "nn" | "no") || !analyzer.has_word(lower) {
        return Vec::new();
    }
    let typed_freq = wordfreq.get(lower).copied().unwrap_or(0);
    let chars: Vec<char> = lower.chars().collect();
    let mut out = Vec::new();
    for (i, c) in chars.iter().enumerate() {
        let swaps: &[char] = match c {
            'a' => &['å', 'æ'],
            'o' => &['ø'],
            'e' => &['æ'],
            _ => continue,
        };
        for swap in swaps {
            let mut v = chars.clone();
            v[i] = *swap;
            let variant: String = v.into_iter().collect();
            let freq = wordfreq.get(&variant).copied().unwrap_or(0);
            if freq > 0
                && freq >= typed_freq.saturating_mul(DIACRITIC_VARIANT_MIN_RATIO).max(1)
                && analyzer.has_word(&variant)
            {
                out.push(variant);
            }
        }
    }
    out
}

fn reading_pos_set(analyzer: &mtag::Analyzer, word: &str) -> std::collections::HashSet<String> {
    let mut pos = std::collections::HashSet::new();
    if let Some(readings) = analyzer.dict_lookup(word) {
        for reading in &readings {
            pos.insert(reading.pos.to_string());
        }
    }
    pos
}

#[cfg(test)]
mod cross_language_barrier_tests {
    use super::{
        apply_original_initial_case, error_paragraph_matches_bridge,
        error_paragraph_matches_surface,
        find_word_doc_range_at_position, has_mixed_non_titlecase,
        browser_route_key, route_key_for_context, known_word_spelling_variants_for_analyzer,
        editor_identity_key, writing_editor_changed, writing_editor_identity_refined,
        notepad_same_pid_tab_switched,
        word_bulk_probe_allowed, pid_switch_clears_writing_route,
        unsupported_foreground_suspends_writing_context, parked_writing_session_matches,
        paragraph_id_matches_bridge, is_word_scoped_paragraph_id,
        async_response_matches_active_route,
        grammar_response_sentence_hash, rescore_spelling_response,
        sentence_cache_entry_replayable, sentence_cache_key_for_language,
        sentence_cache_version, remove_cached_variant_output, CachedSentenceError,
        CachedSentenceVerdict, SentenceCache,
        SENTENCE_CACHE_SCHEMA,
        ErrorCategory, keep_error_during_verified_addin_replacement,
        RecentSpellReplacement,
        should_skip_cross_language_match, should_surface_unknown_spelling,
        spelling_correction_changes_word,
        spelling_error_still_present, spelling_error_still_present_at_sentence_offset,
        word_token_at_position, BridgeManager,
    };
    use std::path::PathBuf;

    fn bokmal_analyzer() -> mtag::Analyzer {
        let dict_path = PathBuf::from(env!("CARGO_MANIFEST_DIR"))
            .join("../rustSpell/mtag-rs/data/fullform_bm.mfst");
        mtag::Analyzer::new(dict_path.to_str().unwrap()).expect("load Bokmål analyzer")
    }

    #[test]
    fn skips_exact_foreign_word() {
        assert!(should_skip_cross_language_match(1, 0, 0));
    }

    #[test]
    fn skips_when_foreign_match_is_closer() {
        assert!(should_skip_cross_language_match(2, 1, 0));
    }

    #[test]
    fn keeps_equal_distance_without_foreign_context() {
        assert!(!should_skip_cross_language_match(1, 1, 0));
    }

    #[test]
    fn keeps_equal_distance_inside_weak_foreign_context() {
        assert!(!should_skip_cross_language_match(1, 1, 1));
    }

    #[test]
    fn skips_looser_match_inside_strong_foreign_context() {
        assert!(should_skip_cross_language_match(2, 2, 2));
    }

    #[test]
    fn keeps_clear_active_typo_inside_strong_foreign_context() {
        assert!(!should_skip_cross_language_match(1, 2, 2));
    }

    #[test]
    fn analyzer_unknown_word_remains_actionable() {
        assert!(should_surface_unknown_spelling(false, false));
        assert!(!should_surface_unknown_spelling(true, false));
        assert!(!should_surface_unknown_spelling(false, true));
    }

    #[test]
    fn word_addin_replacement_keeps_only_remaining_spelling_rows() {
        assert!(keep_error_during_verified_addin_replacement(
            true,
            &ErrorCategory::Spelling,
        ));
        assert!(!keep_error_during_verified_addin_replacement(
            true,
            &ErrorCategory::Grammar,
        ));
        assert!(!keep_error_during_verified_addin_replacement(
            false,
            &ErrorCategory::Spelling,
        ));
    }

    #[test]
    fn reconnects_only_disconnected_word_com_bridge() {
        assert!(BridgeManager::word_com_needs_reconnect("Word COM", false, false));
        assert!(!BridgeManager::word_com_needs_reconnect("Word COM", false, true));
        assert!(!BridgeManager::word_com_needs_reconnect("Accessibility", false, false));
        assert!(!BridgeManager::word_com_needs_reconnect("Word COM", true, false));
    }

    #[test]
    fn lowercases_suggestion_when_original_is_lowercase() {
        assert_eq!(apply_original_initial_case("Dokumentet", "dokummentet"), "dokumentet");
    }

    #[test]
    fn uppercases_suggestion_when_original_is_uppercase() {
        assert_eq!(apply_original_initial_case("dokumentet", "Dokummentet"), "Dokumentet");
    }

    #[test]
    fn preserves_all_caps_suggestion_when_original_is_all_caps() {
        assert_eq!(apply_original_initial_case("dokumentet", "DOKUMMENTET"), "DOKUMENTET");
    }

    #[test]
    fn detects_mixed_non_titlecase_words() {
        assert!(has_mixed_non_titlecase("DoKuMenTeT"));
        assert!(!has_mixed_non_titlecase("Dokumentet"));
        assert!(!has_mixed_non_titlecase("dokumentet"));
    }

    #[test]
    fn preserves_cased_unknown_token_from_sentence_position() {
        let sentence = "Vi lagret Dokummentet, og DOKUMMENTET.";

        assert_eq!(
            word_token_at_position(sentence, "dokummentet", 2).as_deref(),
            Some("Dokummentet")
        );
        assert_eq!(
            word_token_at_position(sentence, "dokummentet", 4).as_deref(),
            Some("DOKUMMENTET")
        );
    }

    #[test]
    fn finds_duplicate_word_range_by_sentence_position() {
        let sentence = "Vi lagret dokummentet og dokummentet.";
        let first = find_word_doc_range_at_position("dokummentet", sentence, 10, Some(2));
        let second = find_word_doc_range_at_position("dokummentet", sentence, 10, Some(4));

        assert_ne!(first, second);
        assert!(second.0 > first.0);
        assert_eq!(
            sentence
                .chars()
                .skip(first.0 - 10)
                .take(first.1 - first.0)
                .collect::<String>(),
            "dokummentet"
        );
        assert_eq!(
            sentence
                .chars()
                .skip(second.0 - 10)
                .take(second.1 - second.0)
                .collect::<String>(),
            "dokummentet"
        );
    }

    #[test]
    fn sentence_cache_keys_are_language_scoped() {
        let sentence = "Eg opna dokkumentet.";

        assert_ne!(
            sentence_cache_key_for_language("en", sentence),
            sentence_cache_key_for_language("nn", sentence)
        );
    }

    #[test]
    fn sentence_cache_pending_entries_are_not_replayable() {
        let complete = CachedSentenceVerdict { pending: 0, ..Default::default() };
        let pending = CachedSentenceVerdict { pending: 1, ..Default::default() };

        assert!(sentence_cache_entry_replayable(&complete));
        assert!(!sentence_cache_entry_replayable(&pending));
    }

    #[test]
    fn sentence_cache_version_prefers_installed_release_version() {
        let installed = sentence_cache_version(Some("0.1.84"));
        let development = sentence_cache_version(None);

        assert_eq!(installed, format!("0.1.84:{}", SENTENCE_CACHE_SCHEMA));
        assert_eq!(
            development,
            format!("{}:{}", env!("CARGO_PKG_VERSION"), SENTENCE_CACHE_SCHEMA)
        );
        assert_ne!(installed, development);
    }

    #[test]
    fn sentence_cache_version_rejects_pre_ranking_refresh_verdicts() {
        let current = sentence_cache_version(Some("0.2.11"));

        assert_ne!(
            current,
            "0.2.11:lang-key-v6-grammar-unknown-authority",
            "a persisted v6 verdict must not override the current spelling ranker"
        );
    }

    #[test]
    fn known_word_variants_include_norwegian_short_diacritics() {
        let analyzer = bokmal_analyzer();

        let pa = known_word_spelling_variants_for_analyzer(&analyzer, "nb", "pa");
        assert!(pa.iter().any(|candidate| candidate == "på"), "got {pa:?}");

        let ar = known_word_spelling_variants_for_analyzer(&analyzer, "nb", "ar");
        assert!(ar.iter().any(|candidate| candidate == "år"), "got {ar:?}");

        let tael = known_word_spelling_variants_for_analyzer(&analyzer, "nb", "tæl");
        assert!(tael.iter().any(|candidate| candidate == "til"), "got {tael:?}");
    }

    #[test]
    fn known_word_variants_include_consonant_repairs() {
        let analyzer = bokmal_analyzer();

        let morr = known_word_spelling_variants_for_analyzer(&analyzer, "nb", "morr");
        assert!(morr.iter().any(|candidate| candidate == "mor"), "got {morr:?}");

        let katen = known_word_spelling_variants_for_analyzer(&analyzer, "nb", "katen");
        assert!(katen.iter().any(|candidate| candidate == "katten"), "got {katen:?}");
    }

    #[test]
    fn diacritic_variants_need_a_much_more_common_word() {
        let wf_path = PathBuf::from(env!("CARGO_MANIFEST_DIR"))
            .join("../rustSpell/mtag-rs/data/wordfreq_bm.tsv");
        let alt = dirs::data_dir().unwrap_or_default().join("Spell/data/lang/nb/wordfreq_bm.tsv");
        let path = if wf_path.exists() { wf_path } else { alt };
        if !path.exists() {
            eprintln!("skip: no wordfreq_bm.tsv");
            return;
        }
        let wf = nostos_cognio::wordfreq::load_wordfreq(&path, 10);
        let analyzer = bokmal_analyzer();
        let v = |w: &str| super::diacritic_variants_by_frequency(&analyzer, "nb", w, &wf);
        for w in ["boker", "gar", "sa", "gra", "for", "na", "mote", "lope", "ar", "far", "han", "har", "kan", "var", "fra", "las", "tar", "dor", "hore", "kopt"] {
            println!("DIAC {w:6} -> {:?}", v(w));
        }
        assert!(v("boker").contains(&"bøker".to_string()));
        assert!(v("gar").contains(&"går".to_string()));
        assert!(v("for").is_empty(), "for: {:?}", v("for"));
        assert!(v("har").is_empty() && v("kan").is_empty() && v("var").is_empty());
        assert!(super::diacritic_variants_by_frequency(&analyzer, "en", "gar", &wf).is_empty());
    }

    #[test]
    fn qa_norwegian_bulk_text_reports_each_misspelling() {
        let analyzer = bokmal_analyzer();
        let text = concat!(
            "Jeg liker å spisse piza. Han gik til skolen i dag.\n",
            "Vi skal reise til Bergeen neste uke. Hun kjøpte en ny telefoon.\n\n",
            "Jeg liker å spisse piza. Han gik til skolen i dag.\n",
            "Vi skal reise til Bergeen neste uke. Hun kjøpte en ny telefoon.",
        );
        let tokens = analyzer.analyze(text);
        let unknowns = nostos_cognio::grammar::find_unknown_words_with_doc(
            &analyzer,
            &tokens,
            text,
            None,
            text,
        );
        let words: Vec<String> = unknowns
            .iter()
            .map(|unknown| unknown.word.to_lowercase())
            .collect();

        for expected in ["piza", "gik", "bergeen", "telefoon"] {
            let count = words.iter().filter(|word| word.as_str() == expected).count();
            assert_eq!(count, 2, "expected two {expected} occurrences; got {words:?}");
        }
    }

    #[test]
    fn generic_duplicate_sentences_keep_distinct_response_hashes() {
        let sentence = "Han gik til skolen i dag.";

        assert_ne!(
            grammar_response_sentence_hash("", sentence, 0),
            grammar_response_sentence_hash("", sentence, 80),
        );
    }

    #[test]
    fn full_worker_spelling_response_preserves_orthographic_order() {
        let scored = vec![("år".to_string(), 12.0), ("uår".to_string(), 11.0)];
        let reranked = rescore_spelling_response(&scored, &[], |_| 1.0);

        assert_eq!(reranked[0].0, "år");
        assert_eq!(reranked[0].1, 12.0);
    }

    #[test]
    fn lightweight_spelling_response_still_applies_main_ortho_scores() {
        let scored = vec![("uår".to_string(), 12.0), ("år".to_string(), 11.0)];
        let candidates = vec![("uår".to_string(), 0.5), ("år".to_string(), 1.5)];
        let reranked = rescore_spelling_response(&scored, &candidates, |_| 1.0);

        assert_eq!(reranked[0].0, "år");
    }

    #[test]
    fn paragraph_scope_distinguishes_browser_and_windows_accessibility() {
        assert!(paragraph_id_matches_bridge("browser:0", "Browser"));
        assert!(!paragraph_id_matches_bridge("uia:0", "Browser"));
        assert!(paragraph_id_matches_bridge("uia:0", "Accessibility"));
        assert!(!paragraph_id_matches_bridge("browser:0", "Accessibility"));
        assert!(error_paragraph_matches_bridge("", "Browser"));
    }

    #[test]
    fn browser_route_key_ignores_only_paragraph_offset() {
        assert_eq!(
            browser_route_key("browser:1234:42:7:1:19"),
            Some("1234:42:7:1"),
        );
        assert_ne!(
            browser_route_key("browser:1234:42:7:1:19"),
            browser_route_key("browser:1234:42:7:2:19"),
        );
    }

    #[test]
    fn route_identity_keeps_editor_surfaces_separate() {
        assert_eq!(
            route_key_for_context("Browser", "browser:1234:42:7:1:19", 999),
            "browser:1234:42:7:1",
        );
        assert_ne!(
            route_key_for_context("Browser", "browser:1234:42:7:1:19", 999),
            route_key_for_context("Browser", "browser:1234:42:7:2:19", 999),
        );
        assert_ne!(
            route_key_for_context("Word Add-in", "42", 101),
            route_key_for_context("Accessibility (macOS)", "ax:0", 101),
        );
        assert_ne!(
            route_key_for_context("Word COM", "42", 101),
            route_key_for_context("Accessibility", "uia:0", 101),
        );
        assert_ne!(
            route_key_for_context("Accessibility", "uia:0", 101),
            route_key_for_context("Accessibility", "uia:0", 202),
        );
        assert_ne!(
            route_key_for_context("Accessibility", "uia:hwnd-a:0", 101),
            route_key_for_context("Accessibility", "uia:hwnd-b:0", 101),
        );
    }

    #[test]
    fn same_pid_teams_editor_identity_change_is_a_switch() {
        let interview = editor_identity_key(32340, 55, "MS Team : Interview", "compose-a");
        let technical = editor_identity_key(32340, 55, "MS Team : Technical", "compose-b");
        assert!(writing_editor_changed(&interview, &technical));
        assert!(!writing_editor_changed(&interview, &interview));
        assert!(!writing_editor_changed("", &technical));
        let notepad_window = editor_identity_key(28896, 592118, "notepad", "");
        let notepad_editor = editor_identity_key(
            28896,
            592118,
            "notepad",
            "592118:9c0004980199ce19:4d53590c420e00c",
        );
        assert!(writing_editor_identity_refined(&notepad_window, &notepad_editor));
        assert!(!writing_editor_identity_refined(&notepad_editor, &notepad_window));
        assert!(!writing_editor_identity_refined(&interview, &technical));
        assert_eq!(
            editor_identity_key(1, 2, "*Dette er notatbokSwitchA i Notepad. - Notepad", "doc"),
            editor_identity_key(1, 2, "Dette er notatbokSwitchA i Notepad. - Notepad", "doc"),
        );
    }

    #[test]
    fn notepad_typing_does_not_look_like_a_tab_switch() {
        assert!(crate::platform::notepad_title_change_is_typing(
            "Untitled - Notepad",
            "*dasdfsdsdfg - Notepad",
        ));
        assert!(crate::platform::notepad_title_change_is_typing(
            "*dasdfsdsdfg - Notepad",
            "*dasdfsdsdfg fdgsdfg - Notepad",
        ));
        assert!(!notepad_same_pid_tab_switched(
            "*dasdfsdsdfg - Notepad",
            "*dasdfsdsdfg fdgsdfg - Notepad",
        ));
        assert!(notepad_same_pid_tab_switched(
            "*dasdfsdsdfg - Notepad",
            "Untitled - Notepad",
        ));
        assert!(notepad_same_pid_tab_switched(
            "notes.txt - Notepad",
            "Untitled - Notepad",
        ));
        assert!(notepad_same_pid_tab_switched(
            "notes.txt - Notepad",
            "other.txt - Notepad",
        ));
        assert_eq!(
            crate::platform::writing_editor_identity_title(
                "notepad.exe",
                "*dasdfsdsdfg - Notepad",
            ),
            "notepad",
        );
        assert_eq!(
            editor_identity_key(
                1,
                2,
                &crate::platform::writing_editor_identity_title("notepad.exe", "Untitled - Notepad"),
                "edit-a",
            ),
            editor_identity_key(
                1,
                2,
                &crate::platform::writing_editor_identity_title(
                    "notepad.exe",
                    "*typed first line - Notepad",
                ),
                "edit-a",
            ),
        );
    }

    #[test]
    fn word_bulk_probe_requires_word_foreground() {
        assert!(word_bulk_probe_allowed(true, "Word COM"));
        assert!(!word_bulk_probe_allowed(false, "Word COM"));
        assert!(!word_bulk_probe_allowed(true, "Accessibility"));
    }

    #[test]
    fn non_writing_hop_does_not_clear_writing_route() {
        assert!(pid_switch_clears_writing_route(true));
        assert!(!pid_switch_clears_writing_route(false));
    }

    #[test]
    fn unsupported_apps_suspend_visible_writing_context() {
        assert!(unsupported_foreground_suspends_writing_context(false, false, true));
        assert!(!unsupported_foreground_suspends_writing_context(false, true, true));
        assert!(!unsupported_foreground_suspends_writing_context(true, false, false));
        assert!(!unsupported_foreground_suspends_writing_context(false, false, false));
    }

    #[test]
    fn parked_writing_session_restores_only_the_same_editor() {
        assert!(parked_writing_session_matches(10, "10:1:notepad:edit-a", 10, "10:1:notepad:edit-a"));
        assert!(!parked_writing_session_matches(10, "10:1:notepad:edit-a", 11, "11:2:notepad:edit-a"));
        assert!(!parked_writing_session_matches(10, "10:1:notepad:edit-a", 10, "10:1:notepad:edit-b"));
        assert!(parked_writing_session_matches(10, "", 10, "10:1:notepad:edit-a"));
        assert!(!parked_writing_session_matches(0, "10:1:notepad:edit-a", 10, "10:1:notepad:edit-a"));
    }

    #[test]
    fn incomplete_sentence_cache_is_not_replayable() {
        let incomplete = CachedSentenceVerdict {
            pending: 5,
            errors: vec![CachedSentenceError {
                is_grammar: false,
                word: "dasdfsdsdfg".to_string(),
                suggestion: String::new(),
                explanation: String::new(),
                rule_name: "stavefeil".to_string(),
                error_word: String::new(),
                position: 0,
                top_candidates: Vec::new(),
            }],
        };
        assert!(!sentence_cache_entry_replayable(&incomplete));
        let complete = CachedSentenceVerdict {
            pending: 0,
            errors: incomplete.errors.clone(),
        };
        assert!(sentence_cache_entry_replayable(&complete));
    }

    #[test]
    fn async_responses_are_scoped_to_the_active_route() {
        assert!(async_response_matches_active_route(
            "macos:word-addin:42",
            "macos:word-addin:42",
        ));
        assert!(!async_response_matches_active_route(
            "macos:word-addin:42",
            "macos:accessibility:42",
        ));
        assert!(!async_response_matches_active_route(
            "browser:1234:42:7:1",
            "browser:1234:42:7:2",
        ));
    }

    #[test]
    fn spell_replacement_echo_is_scoped_to_route_paragraph_offset_and_word() {
        let now = std::time::Instant::now();
        let marker = RecentSpellReplacement {
            route_key: "macos:word-addin:42".to_string(),
            paragraph_id: "paragraph-7".to_string(),
            doc_offset: 12,
            replacement: "pipa".to_string(),
            recorded_at: now,
        };

        assert!(marker.matches(
            "macos:word-addin:42", "paragraph-7", 12,
            "pipa", now,
        ));
        assert!(!marker.matches(
            "browser:1:2:3:4", "paragraph-7", 12,
            "pipa", now,
        ));
        assert!(!marker.matches(
            "macos:word-addin:42", "paragraph-7", 12,
            "spise", now,
        ));
        assert!(!marker.matches(
            "macos:word-addin:42", "paragraph-7", 13,
            "pipa", now,
        ));
    }

    #[test]
    fn spell_replacement_purges_only_cached_variant_output_for_that_token() {
        let mut cache = SentenceCache::default();
        cache.entries.insert(
            sentence_cache_key_for_language("nb", "sentence-one"),
            CachedSentenceVerdict {
                errors: vec![
                    CachedSentenceError {
                        is_grammar: false,
                        word: "pipa".to_string(),
                        suggestion: "pippa".to_string(),
                        explanation: String::new(),
                        rule_name: "stavefeil_variant_bert".to_string(),
                        error_word: String::new(),
                        position: 0,
                        top_candidates: vec![],
                    },
                    CachedSentenceError {
                        is_grammar: false,
                        word: "spisse".to_string(),
                        suggestion: "spise".to_string(),
                        explanation: String::new(),
                        rule_name: "stavefeil_variant_bert".to_string(),
                        error_word: String::new(),
                        position: 0,
                        top_candidates: vec![],
                    },
                ],
                pending: 0,
            },
        );
        cache.entries.insert(
            sentence_cache_key_for_language("en", "sentence-two"),
            CachedSentenceVerdict {
                errors: vec![CachedSentenceError {
                    is_grammar: false,
                    word: "pipa".to_string(),
                    suggestion: "pippa".to_string(),
                    explanation: String::new(),
                    rule_name: "stavefeil_variant_bert".to_string(),
                    error_word: String::new(),
                    position: 0,
                    top_candidates: vec![],
                }],
                pending: 0,
            },
        );

        assert_eq!(remove_cached_variant_output(&mut cache, "nb", "pipa"), 1);
        let bokmal = cache.entries.get("nb:sentence-one").unwrap();
        assert_eq!(bokmal.errors.len(), 1);
        assert_eq!(bokmal.errors[0].word, "spisse");
        assert_eq!(cache.entries["en:sentence-two"].errors.len(), 1);
    }

    #[cfg(target_os = "macos")]
    #[test]
    fn macos_word_scope_excludes_browser_and_accessibility_paragraphs() {
        assert!(is_word_scoped_paragraph_id("word-paragraph"));
        assert!(!is_word_scoped_paragraph_id("browser:0"));
        assert!(!is_word_scoped_paragraph_id("ax:0"));
    }

    #[test]
    fn macos_word_surface_keeps_addin_and_accessibility_errors_isolated() {
        assert!(!error_paragraph_matches_surface(
            "42",
            "Accessibility (macOS)",
            true,
        ));
        assert!(!error_paragraph_matches_surface(
            "ax:0",
            "Word Add-in",
            true,
        ));
        assert!(error_paragraph_matches_surface(
            "42",
            "Word Add-in",
            true,
        ));
        assert!(error_paragraph_matches_surface(
            "ax:0",
            "Accessibility (macOS)",
            true,
        ));
        assert!(!error_paragraph_matches_surface(
            "browser:0",
            "Accessibility (macOS)",
            true,
        ));

        assert!(!error_paragraph_matches_surface(
            "42",
            "Accessibility (macOS)",
            false,
        ));
        assert!(!error_paragraph_matches_surface(
            "ax:0",
            "Word Add-in",
            false,
        ));
    }

    #[test]
    fn spelling_error_requires_its_original_sentence_to_remain() {
        let text = "another typo remains. the original sentence is now fixed.";
        assert!(!spelling_error_still_present(
            text,
            "typo",
            "This sentence contained typo."
        ));
        assert!(spelling_error_still_present(
            "this sentence contained typo. another sentence.",
            "typo",
            "This sentence contained typo."
        ));
    }

    #[test]
    fn spelling_error_survives_another_fix_in_the_same_sentence() {
        let paragraph = "Jeg er veldig glad ii daag.";
        assert_eq!(
            spelling_error_still_present_at_sentence_offset(paragraph, "ii", 58, 58),
            Some(true)
        );
        assert_eq!(
            spelling_error_still_present_at_sentence_offset(paragraph, "daag", 58, 58),
            Some(true)
        );
    }

    #[test]
    fn no_op_spelling_correction_is_not_actionable() {
        assert!(!spelling_correction_changes_word("veldig", "veldig"));
        assert!(!spelling_correction_changes_word(" veldig ", "veldig"));
        assert!(spelling_correction_changes_word("veldiig", "veldig"));
        assert!(spelling_correction_changes_word("VELDIG", "veldig"));
    }

    #[test]
    fn spelling_error_does_not_survive_from_a_different_sentence() {
        let paragraph = "The original sentence is fixed. Another typo remains.";
        assert_eq!(
            spelling_error_still_present_at_sentence_offset(paragraph, "typo", 0, 0),
            Some(false)
        );
    }
}

#[cfg(test)]
mod bridge_manager_tests {
    use super::{
        addin_change_matches_expected_replacement, addin_cursor_just_finished_word,
        addin_sentence_hash, addin_sentence_is_current,
        grammar_response_sentence_hash, same_sentence_occurrence,
        sentence_check_order, sentence_occurrences_with_offsets, BridgeManager, ForegroundRoute,
    };
    use crate::bridge::{CursorContext, TextBridge};
    use crate::platform::{AppKind, ForegroundApp, PlatformServices};
    use std::time::Instant;

    struct FixedContextBridge {
        name: &'static str,
        context: CursorContext,
    }

    struct SelectedTextBridge {
        name: &'static str,
        selected_text: Option<&'static str>,
    }

    #[test]
    fn duplicate_sentences_have_distinct_document_occurrences() {
        let sentence = "This is wrng.";
        let text = format!("{sentence} {sentence}");
        let sentences = vec![sentence.to_string(), sentence.to_string()];

        let occurrences = sentence_occurrences_with_offsets(&text, &sentences, 10);

        assert_eq!(occurrences[0].1, 10);
        assert_eq!(occurrences[1].1, 10 + sentence.chars().count() + 1);

        let caret_in_second = occurrences[1].1 + 2;
        assert_eq!(
            sentence_check_order(&occurrences, Some(caret_in_second)),
            vec![1, 0]
        );
        assert_eq!(sentence_check_order(&occurrences, None), vec![0, 1]);
        assert!(!same_sentence_occurrence(
            "browser:0",
            sentence,
            occurrences[0].1,
            "browser:0",
            sentence,
            occurrences[1].1,
        ));
    }

    #[test]
    fn sentence_occurrence_survives_paragraph_id_churn() {
        assert!(same_sentence_occurrence(
            "word:old",
            "This is wrng.",
            42,
            "word:new",
            "This is wrng.",
            42,
        ));
    }

    #[test]
    fn browser_grammar_response_keeps_occurrence_offset_in_hash() {
        let paragraph_id = "browser:0";
        let sentence = "Jeg liker a spisse piza.";
        let doc_offset = 27;

        assert_eq!(
            grammar_response_sentence_hash(paragraph_id, sentence, doc_offset),
            addin_sentence_hash(paragraph_id, sentence, doc_offset),
        );
    }

    impl TextBridge for FixedContextBridge {
        fn name(&self) -> &str { self.name }
        fn is_available(&self) -> bool { true }
        fn read_context(&self) -> Option<CursorContext> { Some(self.context.clone()) }
        fn replace_word(&self, _new_text: &str) -> bool { false }
    }

    #[test]
    fn addin_word_boundary_requires_an_actual_cursor_position() {
        assert!(addin_cursor_just_finished_word("Jg er ", Some(6)));
        assert!(!addin_cursor_just_finished_word("Jg er", Some(5)));
        assert!(!addin_cursor_just_finished_word("Jg er", None));
    }

    #[test]
    fn word_addin_replacement_echo_is_not_a_structural_delete() {
        let before = "II reported abouut the doccument yesteerday. ";
        let after = "II reported about the doccument yesteerday. ";

        assert!(addin_change_matches_expected_replacement(
            before, after, "abouut", "about"
        ));
        assert!(!addin_change_matches_expected_replacement(
            before,
            "II reported the doccument yesteerday. ",
            "abouut",
            "about",
        ));
    }

    impl TextBridge for SelectedTextBridge {
        fn name(&self) -> &str { self.name }
        fn is_available(&self) -> bool { true }
        fn read_context(&self) -> Option<CursorContext> { None }
        fn replace_word(&self, _new_text: &str) -> bool { false }
        fn read_selected_text(&self) -> Option<String> {
            self.selected_text.map(str::to_owned)
        }
    }

    struct TestPlatform;

    impl PlatformServices for TestPlatform {
        fn init_runtime(&self) {}
        fn foreground_app(&self) -> ForegroundApp { ForegroundApp::default() }
        fn classify_app(&self, _app: &ForegroundApp) -> AppKind { AppKind::Browser }
        fn screen_size(&self) -> (f32, f32) { (1920.0, 1080.0) }
        fn set_foreground(&self, _handle: isize) {}
        fn check_hotkey_state(&self) -> (bool, bool) { (false, false) }
        fn copy_to_clipboard(&self, _text: &str) {}
        fn emoji_font_path(&self) -> Option<&str> { None }
        fn ort_dylib_candidates(&self) -> Vec<String> { Vec::new() }
        fn swipl_path(&self) -> &str { "" }
        fn init_tts(&self, _lang: &dyn language::LanguageVoice) {}
    }

    #[test]
    fn selected_text_does_not_use_stale_selection_from_an_inactive_bridge() {
        let manager = BridgeManager {
            bridges: vec![
                Box::new(SelectedTextBridge {
                    name: "Word Add-in",
                    selected_text: None,
                }),
                Box::new(SelectedTextBridge {
                    name: "Browser",
                    selected_text: Some("stale browser selection"),
                }),
            ],
            last_check: Instant::now(),
            active_idx: 0,
            last_user_pid: 0,
            last_user_was_browser: false,
            last_context: None,
            bridge_switched: false,
            bridge_switch_from: String::new(),
            bridge_switch_to: String::new(),
            active_route_key: String::new(),
            platform: Box::new(TestPlatform),
            lang_word_id: 1044,
            browser_extension_seen: false,
            last_browser_host_repair: None,
        };

        assert_eq!(manager.read_selected_text(), None);
    }

    #[test]
    fn selected_text_uses_browser_selection_when_browser_is_active() {
        let manager = BridgeManager {
            bridges: vec![
                Box::new(SelectedTextBridge {
                    name: "Word Add-in",
                    selected_text: Some("stale Word selection"),
                }),
                Box::new(SelectedTextBridge {
                    name: "Browser",
                    selected_text: Some("current browser selection"),
                }),
            ],
            last_check: Instant::now(),
            active_idx: 0,
            last_user_pid: 0,
            last_user_was_browser: true,
            last_context: None,
            bridge_switched: false,
            bridge_switch_from: String::new(),
            bridge_switch_to: String::new(),
            active_route_key: String::new(),
            platform: Box::new(TestPlatform),
            lang_word_id: 1044,
            browser_extension_seen: true,
            last_browser_host_repair: None,
        };

        assert_eq!(
            manager.read_selected_text().as_deref(),
            Some("current browser selection"),
        );
    }

    #[test]
    fn browser_editor_change_is_a_route_switch() {
        let mut manager = BridgeManager {
            bridges: vec![Box::new(SelectedTextBridge {
                name: "Browser",
                selected_text: None,
            })],
            last_check: Instant::now(),
            active_idx: 0,
            last_user_pid: 0,
            last_user_was_browser: true,
            last_context: None,
            bridge_switched: false,
            bridge_switch_from: String::new(),
            bridge_switch_to: String::new(),
            active_route_key: String::new(),
            platform: Box::new(TestPlatform),
            lang_word_id: 1044,
            browser_extension_seen: true,
            last_browser_host_repair: None,
        };
        let first = CursorContext {
            paragraph_id: "browser:10:2:0:1:0".to_string(),
            ..Default::default()
        };
        let second = CursorContext {
            paragraph_id: "browser:10:2:0:2:0".to_string(),
            ..Default::default()
        };

        manager.activate_context_route(0, &first, 900);
        manager.activate_context_route(0, &second, 900);

        assert!(manager.bridge_switched);
        assert_eq!(manager.bridge_switch_from, "browser:10:2:0:1");
        assert_eq!(manager.bridge_switch_to, "browser:10:2:0:2");
    }

    #[test]
    fn cut_moves_an_addin_sentence_to_a_new_occurrence() {
        let paragraph_id = "word:paragraph";
        let sentence = "Jg er veldiig glaad ii daag.";
        let old_offset = 28;
        let new_offset = 0;
        let current_hashes = vec![addin_sentence_hash(paragraph_id, sentence, new_offset)];

        assert!(addin_sentence_is_current(
            &current_hashes,
            paragraph_id,
            sentence,
            new_offset,
        ));
        assert!(!addin_sentence_is_current(
            &current_hashes,
            paragraph_id,
            sentence,
            old_offset,
        ));
    }

    #[test]
    fn empty_browser_context_replaces_stale_context() {
        let stale = CursorContext {
            word: "piza".to_string(),
            sentence: "Jeg liker piza.".to_string(),
            ..Default::default()
        };
        let mut manager = BridgeManager {
            bridges: vec![Box::new(FixedContextBridge {
                name: "Browser",
                context: CursorContext {
                    cursor_doc_offset: Some(0),
                    ..Default::default()
                },
            })],
            last_check: Instant::now(),
            active_idx: 0,
            last_user_pid: 0,
            last_user_was_browser: false,
            last_context: Some(stale),
            bridge_switched: false,
            bridge_switch_from: String::new(),
            bridge_switch_to: String::new(),
            active_route_key: String::new(),
            platform: Box::new(TestPlatform),
            lang_word_id: 1044,
            browser_extension_seen: false,
            last_browser_host_repair: None,
        };
        let route = ForegroundRoute::new(
            ForegroundApp { pid: 42, ..Default::default() },
            AppKind::Browser,
        );

        let context = manager
            .try_browser_context(&route)
            .expect("empty extension payload is authoritative");

        assert!(context.word.is_empty());
        assert!(context.sentence.is_empty());
        assert_eq!(context.cursor_doc_offset, Some(0));
        assert!(manager.last_context.as_ref().unwrap().sentence.is_empty());
        assert!(manager.browser_extension_seen);
        assert_eq!(manager.last_user_pid, 42);
    }

    #[test]
    fn browser_paragraph_routes_to_browser_when_word_addin_is_registered() {
        let manager = BridgeManager {
            bridges: vec![
                Box::new(FixedContextBridge {
                    name: "Word Add-in",
                    context: CursorContext::default(),
                }),
                Box::new(FixedContextBridge {
                    name: "Browser",
                    context: CursorContext::default(),
                }),
            ],
            last_check: Instant::now(),
            active_idx: 0,
            last_user_pid: 42,
            last_user_was_browser: false,
            last_context: None,
            bridge_switched: false,
            bridge_switch_from: String::new(),
            bridge_switch_to: String::new(),
            active_route_key: String::new(),
            platform: Box::new(TestPlatform),
            lang_word_id: 1044,
            browser_extension_seen: true,
            last_browser_host_repair: None,
        };

        assert_eq!(
            manager
                .bridge_for_paragraph_id("browser:0")
                .map(TextBridge::name),
            Some("Browser")
        );
    }

    #[test]
    fn empty_word_addin_context_remains_on_the_word_addin_route() {
        let mut manager = BridgeManager {
            bridges: vec![
                Box::new(FixedContextBridge {
                    name: "Word Add-in",
                    context: CursorContext {
                        cursor_doc_offset: Some(0),
                        ..Default::default()
                    },
                }),
                Box::new(FixedContextBridge {
                    name: "Accessibility (macOS)",
                    context: CursorContext {
                        word: "stale".to_string(),
                        sentence: "Stale accessibility snapshot.".to_string(),
                        ..Default::default()
                    },
                }),
            ],
            last_check: Instant::now(),
            active_idx: 1,
            last_user_pid: 7,
            last_user_was_browser: false,
            last_context: Some(CursorContext {
                word: "stale".to_string(),
                sentence: "Stale accessibility snapshot.".to_string(),
                ..Default::default()
            }),
            bridge_switched: false,
            bridge_switch_from: String::new(),
            bridge_switch_to: String::new(),
            active_route_key: "macos:accessibility:42".to_string(),
            platform: Box::new(TestPlatform),
            lang_word_id: 1044,
            browser_extension_seen: false,
            last_browser_host_repair: None,
        };
        let route = ForegroundRoute::new(
            ForegroundApp {
                pid: 42,
                exe_name: "Microsoft Word".to_string(),
                ..Default::default()
            },
            AppKind::Word,
        );

        let context = manager
            .try_word_addin_context(&route)
            .expect("an empty active Add-in context is authoritative");

        assert!(context.word.is_empty());
        assert!(context.sentence.is_empty());
        assert_eq!(context.cursor_doc_offset, Some(0));
        assert_eq!(manager.active_bridge_name(), "Word Add-in");
        assert_eq!(manager.active_route_key, "macos:word-addin:42");
        assert!(manager.last_context.as_ref().unwrap().sentence.is_empty());
    }

    #[cfg(target_os = "macos")]
    #[test]
    fn empty_macos_accessibility_context_replaces_stale_context() {
        let mut manager = BridgeManager {
            bridges: vec![Box::new(FixedContextBridge {
                name: "Accessibility (macOS)",
                context: CursorContext {
                    cursor_doc_offset: Some(0),
                    ..Default::default()
                },
            })],
            last_check: Instant::now(),
            active_idx: 0,
            last_user_pid: 7,
            last_user_was_browser: false,
            last_context: Some(CursorContext {
                word: "piza".to_string(),
                sentence: "Jeg liker piza.".to_string(),
                ..Default::default()
            }),
            bridge_switched: false,
            bridge_switch_from: String::new(),
            bridge_switch_to: String::new(),
            active_route_key: String::new(),
            platform: Box::new(TestPlatform),
            lang_word_id: 1044,
            browser_extension_seen: false,
            last_browser_host_repair: None,
        };
        let route = ForegroundRoute::new(
            ForegroundApp {
                pid: 42,
                exe_name: "textedit".to_string(),
                ..Default::default()
            },
            AppKind::Other,
        );

        let context = manager
            .try_macos_ax_context(&route)
            .expect("empty focused AX editor is authoritative");

        assert!(context.word.is_empty());
        assert!(context.sentence.is_empty());
        assert_eq!(context.cursor_doc_offset, Some(0));
        assert!(manager.last_context.as_ref().unwrap().sentence.is_empty());
        assert_eq!(manager.last_user_pid, 42);
    }

    #[test]
    fn pid_switch_invalidates_active_route_key() {
        let mut manager = BridgeManager {
            bridges: vec![Box::new(FixedContextBridge {
                name: "Accessibility",
                context: CursorContext::default(),
            })],
            last_check: Instant::now(),
            active_idx: 0,
            last_user_pid: 7,
            last_user_was_browser: false,
            last_context: Some(CursorContext {
                word: "piza".to_string(),
                sentence: "Jeg liker piza.".to_string(),
                ..Default::default()
            }),
            bridge_switched: false,
            bridge_switch_from: String::new(),
            bridge_switch_to: String::new(),
            active_route_key: "windows:accessibility:7:editor-a".to_string(),
            platform: Box::new(TestPlatform),
            lang_word_id: 1044,
            browser_extension_seen: false,
            last_browser_host_repair: None,
        };

        manager.clear_context();

        assert!(manager.last_context.is_none());
        assert!(manager.active_route_key.is_empty());
    }

    struct NoneContextBridge {
        name: &'static str,
    }

    impl TextBridge for NoneContextBridge {
        fn name(&self) -> &str { self.name }
        fn is_available(&self) -> bool { true }
        fn read_context(&self) -> Option<CursorContext> { None }
        fn replace_word(&self, _new_text: &str) -> bool { false }
    }

    #[test]
    fn browser_failed_read_returns_no_previous_context() {
        let mut manager = BridgeManager {
            bridges: vec![Box::new(NoneContextBridge { name: "Browser" })],
            last_check: Instant::now(),
            active_idx: 0,
            last_user_pid: 9,
            last_user_was_browser: false,
            last_context: Some(CursorContext {
                word: "dokummentA".to_string(),
                sentence: "Dette er dokummentA.".to_string(),
                paragraph_id: "42".to_string(),
                ..Default::default()
            }),
            bridge_switched: false,
            bridge_switch_from: String::new(),
            bridge_switch_to: String::new(),
            active_route_key: "windows:word-com:9".to_string(),
            platform: Box::new(TestPlatform),
            lang_word_id: 1044,
            browser_extension_seen: false,
            last_browser_host_repair: None,
        };
        let route = ForegroundRoute::new(
            ForegroundApp {
                pid: 42,
                exe_name: "chrome.exe".to_string(),
                ..Default::default()
            },
            AppKind::Browser,
        );

        assert!(manager.try_browser_context(&route).is_none());
        assert!(manager.last_context.is_none());
        assert_ne!(
            manager.last_context.as_ref().map(|ctx| ctx.word.as_str()),
            Some("dokummentA")
        );
    }
}

/// Resolve all language data paths, preferring S3-cached files.
struct ResolvedPaths {
    mtag_fst: PathBuf,
    onnx: PathBuf,
    tokenizer: PathBuf,
    wordfreq: PathBuf,
    prolog_rules: PathBuf,
    /// Directory containing compound_data.pl + sentence_split.pl
    prolog_dir: PathBuf,
}

fn resolve_paths(lang: &dyn language::LanguageBundle, model_size: &str) -> ResolvedPaths {
    let cache = downloader::data_dir();
    let code = lang.code(); // "nb" or "nn"
    let lang_dir = cache.join(format!("lang/{}", code));
    let bert_dir = cache.join("models/bert");

    // NorBERT4 size variant — base (default, accurate) or small (~3x faster).
    // English (ModernBERT) ignores model_size; only Norwegian has a small variant.
    let nor_onnx = if model_size == "small" {
        "norbert4_small_patched_int8.onnx"
    } else {
        "norbert4_base_int8.onnx"
    };

    // Per-language file names in cache
    let (wf_name, onnx_name, tok_name) = match code {
        "nn" => ("wordfreq_nn.tsv", nor_onnx, "tokenizer.json"),
        "en" => ("wordfreq_en.tsv", "modernbert_base_int8.onnx", "tokenizer_en.json"),
        _    => ("wordfreq_bm.tsv", nor_onnx, "tokenizer.json"),
    };

    let mtag_fst = cached_mtag_fst_path(lang);
    let onnx = cached_or_trait(&bert_dir.join(onnx_name), lang.onnx_path());
    let tokenizer = cached_or_trait(&bert_dir.join(tok_name), lang.tokenizer_path());
    let wordfreq = cached_or_trait(&lang_dir.join(wf_name), lang.wordfreq_path());
    let prolog_rules = cached_or_trait(&lang_dir.join("grammar_rules.pl"), lang.prolog_rules_path());

    // Prolog dir: parent of grammar_rules.pl (compound_data.pl lives there)
    let prolog_dir = prolog_rules.parent().unwrap_or(std::path::Path::new(".")).to_path_buf();

    eprintln!("Resolved paths for '{}':", code);
    eprintln!("  FST:     {}", mtag_fst.display());
    eprintln!("  ONNX:    {}", onnx.display());
    eprintln!("  Wordfreq:{}", wordfreq.display());
    eprintln!("  Prolog:  {}", prolog_rules.display());

    ResolvedPaths { mtag_fst, onnx, tokenizer, wordfreq, prolog_rules, prolog_dir }
}

fn language_model_label_for_ui(ui: UiCopy) -> &'static str {
    if ui.en() {
        "Language model"
    } else {
        "Språkmodell"
    }
}

fn is_norwegian_lang_code(lang_code: &str) -> bool {
    matches!(lang_code, "nb" | "nn" | "no")
}

fn performance_level_from_settings(quality: u8, model_size: &str, lang_code: &str) -> u8 {
    if !is_norwegian_lang_code(lang_code) {
        return match quality {
            0 => 0,
            1 => 2,
            _ => 3,
        };
    }

    match (model_size, quality) {
        ("small", 0) => 0,
        ("small", _) => 1,
        (_, 0 | 1) => 2,
        _ => 3,
    }
}

fn performance_settings_for_level(level: u8, lang_code: &str) -> (u8, String) {
    let norwegian = is_norwegian_lang_code(lang_code);
    match level {
        0 => (0, if norwegian { "small" } else { "base" }.to_string()),
        1 => (1, if norwegian { "small" } else { "base" }.to_string()),
        2 => (1, "base".to_string()),
        _ => (2, "base".to_string()),
    }
}

fn performance_level_label(lang_code: &str, level: u8) -> &'static str {
    let norwegian = is_norwegian_lang_code(lang_code);
    match (norwegian, level) {
        (true, 0) => "Raskest",
        (true, 1) => "Rask",
        (true, 2) => "Balansert",
        (true, _) => "Best kvalitet",
        (false, 0) => "Fastest",
        (false, 1) => "Fast",
        (false, 2) => "Balanced",
        (false, _) => "Best quality",
    }
}

fn performance_level_description(lang_code: &str, level: u8) -> &'static str {
    let norwegian = is_norwegian_lang_code(lang_code);
    match (norwegian, level) {
        (true, 0) => "For eldre PC-er. Prioriterer kort ventetid.",
        (true, 1) => "Rask respons med god kvalitet.",
        (true, 2) => "Anbefalt. God balanse mellom fart og presisjon.",
        (true, _) => "Mest grundig. Kan være tregere på eldre maskiner.",
        (false, 0) => "For older PCs. Prioritizes short wait time.",
        (false, 1) => "Fast response with good quality.",
        (false, 2) => "Recommended. Good balance between speed and accuracy.",
        (false, _) => "Most thorough. Can be slower on older machines.",
    }
}

fn performance_level_label_for_ui(ui: UiCopy, level: u8) -> &'static str {
    if ui.en() {
        match level {
            0 => "Fastest",
            1 => "Fast",
            2 => "Balanced",
            _ => "Best quality",
        }
    } else if ui.nn() {
        match level {
            0 => "Raskast",
            1 => "Rask",
            2 => "Balansert",
            _ => "Best kvalitet",
        }
    } else {
        match level {
            0 => "Raskest",
            1 => "Rask",
            2 => "Balansert",
            _ => "Best kvalitet",
        }
    }
}

fn performance_level_description_for_ui(ui: UiCopy, level: u8) -> &'static str {
    if ui.en() {
        match level {
            0 => "For older PCs. Prioritizes short wait time.",
            1 => "Fast response with good quality.",
            2 => "Recommended. Good balance between speed and accuracy.",
            _ => "Most thorough. Can be slower on older machines.",
        }
    } else if ui.nn() {
        match level {
            0 => "For eldre PC-ar. Prioriterer kort ventetid.",
            1 => "Rask respons med god kvalitet.",
            2 => "Tilrådd. God balanse mellom fart og presisjon.",
            _ => "Mest grundig. Kan vere tregare på eldre maskiner.",
        }
    } else {
        match level {
            0 => "For eldre PC-er. Prioriterer kort ventetid.",
            1 => "Rask respons med god kvalitet.",
            2 => "Anbefalt. God balanse mellom fart og presisjon.",
            _ => "Mest grundig. Kan være tregere på eldre maskiner.",
        }
    }
}

fn performance_level_count(lang_code: &str) -> usize {
    if is_norwegian_lang_code(lang_code) { 4 } else { 3 }
}

fn performance_level_for_index(lang_code: &str, index: usize) -> u8 {
    if is_norwegian_lang_code(lang_code) {
        index.min(3) as u8
    } else {
        match index {
            0 => 0,
            1 => 2,
            _ => 3,
        }
    }
}

fn performance_index_from_level(lang_code: &str, level: u8) -> usize {
    if is_norwegian_lang_code(lang_code) {
        level.min(3) as usize
    } else {
        match level {
            0 => 0,
            3 => 2,
            _ => 1,
        }
    }
}

// --- Bridge manager: picks the best available bridge ---

struct BridgeManager {
    bridges: Vec<Box<dyn TextBridge>>,
    last_check: Instant,
    /// Index of the bridge that last successfully read context
    active_idx: usize,
    /// PID of the last app we successfully read text from (to avoid switching to terminals etc.)
    last_user_pid: u32,
    /// True when the last user-focused app was a browser — NEVER activate Word COM in this state
    last_user_was_browser: bool,
    /// Last successfully read context (returned when our window is foreground)
    last_context: Option<CursorContext>,
    /// Set when bridge switches — main loop should clear stale errors
    bridge_switched: bool,
    bridge_switch_from: String,
    bridge_switch_to: String,
    /// Last verified producer/editor route. This is intentionally not just a
    /// bridge name: Browser has one bridge for many editors, and macOS Word
    /// Add-in/AX must not share lifecycle state.
    active_route_key: String,
    /// Platform abstraction for OS-specific services
    platform: Box<dyn platform::PlatformServices>,
    /// Windows Word COM language ID for the active language (from LanguageVoice trait)
    lang_word_id: i32,
    /// True once the Chrome/Edge native-messaging extension has ever delivered
    /// usable context data. Sticky for the desktop session: once we know the
    /// extension is installed and active, the Mac AX fallback for browser
    /// foreground is DISABLED (without this, AX-mac reads from whatever app
    /// happens to be in the AX tree behind Chrome — Word, dock, etc. —
    /// causing bridge bouncing and "ghost" suggestions for text the user
    /// never typed in the browser). Safari (no extension) keeps the AX
    /// fallback because this flag never flips.
    browser_extension_seen: bool,
    /// Last time we repaired browser native-host registration after seeing a
    /// browser foreground with no extension data.
    last_browser_host_repair: Option<Instant>,
}

struct ForegroundRoute {
    app: platform::ForegroundApp,
    #[allow(dead_code)]
    kind: platform::AppKind,
    our_window_focused: bool,
    word_is_foreground: bool,
    is_browser: bool,
    is_notepad: bool,
    is_other: bool,
}

impl ForegroundRoute {
    fn new(app: platform::ForegroundApp, kind: platform::AppKind) -> Self {
        Self {
            app,
            kind,
            our_window_focused: kind == platform::AppKind::OurApp,
            word_is_foreground: kind == platform::AppKind::Word,
            is_browser: kind == platform::AppKind::Browser,
            is_notepad: kind == platform::AppKind::Notepad,
            is_other: kind == platform::AppKind::Other,
        }
    }
}

impl BridgeManager {
    fn new(platform: Box<dyn platform::PlatformServices>, lang_word_id: i32) -> Self {
        let mut bridges: Vec<Box<dyn TextBridge>> = bridge::create_bridges(lang_word_id);
        // Browser bridge (via Chrome/Edge extension) — highest priority for browser textareas
        bridges.push(Box::new(bridge::browser::BrowserBridge::new()));

        // If the browser data file exists and is recent, assume user was in a browser.
        // This prevents Word COM from being read on the very first frame before
        // foreground detection has a chance to set the flag.
        let browser_file_exists = {
            let path = std::env::temp_dir().join("spell-browser.json");
            std::fs::metadata(&path).ok()
                .and_then(|m| m.modified().ok())
                .and_then(|t| t.elapsed().ok())
                .map(|age| age.as_secs() < 120) // file modified in last 2 minutes
                .unwrap_or(false)
        };
        if browser_file_exists {
            log!("Browser data file found (< 2min old) — defaulting to browser mode");
        }

        BridgeManager {
            bridges,
            last_check: Instant::now(),
            active_idx: 0,
            last_user_pid: 0,
            last_user_was_browser: browser_file_exists,
            last_context: None,
            bridge_switched: false,
            bridge_switch_from: String::new(),
            bridge_switch_to: String::new(),
            active_route_key: String::new(),
            platform,
            lang_word_id,
            // If a recent data file was present at startup, the extension
            // must have been talking to the previous desktop session →
            // it's installed.
            browser_extension_seen: browser_file_exists,
            last_browser_host_repair: None,
        }
    }

    fn activate_context_route(&mut self, new_idx: usize, context: &CursorContext, owner_pid: u32) {
        let next_route = route_key_for_context(
            self.bridges[new_idx].name(),
            &context.paragraph_id,
            owner_pid,
        );
        if !self.active_route_key.is_empty() && self.active_route_key != next_route {
            self.bridge_switch_from = self.active_route_key.clone();
            self.bridge_switch_to = next_route.clone();
            self.bridge_switched = true;
            log!("Route switch: {} → {}", self.bridge_switch_from, self.bridge_switch_to);
        }
        self.active_idx = new_idx;
        self.active_route_key = next_route;
    }

    fn route_owner_pid(&self, fg: &ForegroundRoute) -> u32 {
        if fg.our_window_focused && self.last_user_pid != 0 {
            self.last_user_pid
        } else {
            fg.app.pid
        }
    }

    fn word_com_needs_reconnect(
        bridge_name: &str,
        has_context: bool,
        connection_healthy: bool,
    ) -> bool {
        bridge_name == "Word COM" && !has_context && !connection_healthy
    }

    fn maybe_late_connect_word_bridge(&mut self) {
        let fg_app_kind = self.platform.classify_app(&self.platform.foreground_app());
        let word_is_fg = fg_app_kind == platform::AppKind::Word;
        let has_word = self.bridges.iter().any(|b| b.name().contains("Word"));
        let should_try = !has_word
            && (word_is_fg || self.last_check.elapsed() > Duration::from_secs(5));
        if !should_try {
            return;
        }

        self.last_check = Instant::now();
        let attempts = bridge::try_connect_word_bridge(self.lang_word_id);
        if attempts.is_empty() {
            // Only log per 30 s when periodically retrying without a foreground
            // Word, so we don't spam every poll while user works in another app.
            // When Word IS the foreground app, log every attempt so a failing
            // Office install is visible immediately.
            static FAIL_LOG_THROTTLE: crate::logging::LogThrottle =
                crate::logging::LogThrottle::new();
            if word_is_fg || FAIL_LOG_THROTTLE.should_emit(Duration::from_secs(30)) {
                log!(
                    "Word COM bridge late-connect attempted (fg=Word? {}) — try_connect returned None (Word window 'OpusApp' not found OR IDispatch lookup failed). Make sure Word is fully started; restart Spell if Word was opened from a different user session.",
                    word_is_fg
                );
            }
            return;
        }

        for new_bridge in attempts {
            log!("{} bridge connected (late) — Word is now reachable via COM", new_bridge.name());
            self.bridges.insert(0, new_bridge);
        }
    }

    fn foreground_route(&self) -> ForegroundRoute {
        let app = self.platform.foreground_app();
        let kind = self.platform.classify_app(&app);
        ForegroundRoute::new(app, kind)
    }

    fn log_foreground_change(&self, fg: &ForegroundRoute) {
        static LAST_FG_PID: std::sync::atomic::AtomicU32 = std::sync::atomic::AtomicU32::new(0);
        let prev_fg = LAST_FG_PID.load(std::sync::atomic::Ordering::Relaxed);
        if fg.app.pid != prev_fg {
            LAST_FG_PID.store(fg.app.pid, std::sync::atomic::Ordering::Relaxed);
            log!(
                "FG: '{}' pid={} exe='{}' our={} word={} browser={} last_user={}",
                trunc(&fg.app.title, 40),
                fg.app.pid,
                fg.app.exe_name,
                fg.our_window_focused,
                fg.word_is_foreground,
                fg.is_browser,
                self.last_user_pid
            );
        }
    }

    fn try_word_addin_context(&mut self, fg: &ForegroundRoute) -> Option<CursorContext> {
        // Word Add-in bridge is data-driven (HTTP POST), not foreground-driven.
        // Check it first only while Word owns the active writing context. If
        // Slack/Notes/etc. is foreground, the cached add-in text is stale and
        // must not beat the platform AX/UIA bridge.
        let active_is_word = self.bridges.get(self.active_idx)
            .map(|b| b.name().contains("Word"))
            .unwrap_or(false);
        if !(fg.word_is_foreground || (fg.our_window_focused && active_is_word && !fg.is_browser)) {
            return None;
        }

        for (i, bridge) in self.bridges.iter().enumerate() {
            if bridge.name() == "Word Add-in" {
                if let Some(ctx) = bridge.read_context() {
                    // The Add-in may report an empty selection while its
                    // paragraph-change stream is still active. That is an
                    // authoritative Word state, not a reason to fall through
                    // to the independent AX snapshot route.
                        if self.active_idx != i {
                            log!("Bridge switch: {} → Word Add-in", self.bridges[self.active_idx].name());
                        }
                        let owner_pid = self.route_owner_pid(fg);
                        self.activate_context_route(i, &ctx, owner_pid);
                        // Only record fg_pid as "last user pid" when it isn't
                        // OUR app. Our app gets focus when the user clicks a
                        // suggestion; if we record that, we lose the real
                        // target app (Word) for subsequent focus-redirects.
                        if !fg.our_window_focused {
                            self.last_user_pid = fg.app.pid;
                        }
                        self.last_context = Some(ctx.clone());
                        return Some(ctx);
                }
                break;
            }
        }
        None
    }

    fn try_browser_context(&mut self, fg: &ForegroundRoute) -> Option<CursorContext> {
        self.last_user_was_browser = true;
        let browser_idx = self.bridges.iter().position(|b| b.name() == "Browser")?;
        self.bridges[browser_idx].begin_foreground_session();
        let Some(ctx) = self.bridges[browser_idx].read_context() else {
            self.last_context = None;
            return None;
        };

        // Some(empty) is authoritative: BrowserBridge uses it when the active
        // editor was cleared. None still means that no extension payload is
        // available. After any payload, macOS must not fall through to AX-mac
        // for Chromium foregrounds.
        self.browser_extension_seen = true;
        let browser_route_changed = self.active_idx == browser_idx
            && self.last_context.as_ref().and_then(|previous| browser_route_key(&previous.paragraph_id))
                != browser_route_key(&ctx.paragraph_id);
        if self.active_idx != browser_idx || browser_route_changed {
            log!("Bridge switch: {} → Browser", self.bridges[self.active_idx].name());
        }
        let owner_pid = self.route_owner_pid(fg);
        self.activate_context_route(browser_idx, &ctx, owner_pid);
        self.last_user_pid = fg.app.pid;
        self.last_context = Some(ctx.clone());
        Some(ctx)
    }

    fn maybe_repair_browser_native_host(&mut self) {
        let should_repair = self
            .last_browser_host_repair
            .map(|last| last.elapsed() >= Duration::from_secs(30))
            .unwrap_or(true);
        if !should_repair {
            return;
        }

        self.last_browser_host_repair = Some(Instant::now());
        log!("Browser bridge unavailable while browser is foreground; refreshing native-host registration");
        native_host::register_native_messaging_host_best_effort();
    }

    fn try_word_context(&mut self, fg: &ForegroundRoute) -> Option<CursorContext> {
        self.last_user_was_browser = false;
        let mut disconnected_com_idx = None;
        for (i, bridge) in self.bridges.iter().enumerate() {
            if bridge.name().contains("Word") {
                if let Some(ctx) = bridge.read_context() {
                    if self.active_idx != i {
                        log!("Bridge switch: {} → Word COM", self.bridges[self.active_idx].name());
                    }
                    let owner_pid = self.route_owner_pid(fg);
                    self.activate_context_route(i, &ctx, owner_pid);
                    self.last_user_pid = fg.app.pid;
                    self.last_context = Some(ctx.clone());
                    return Some(ctx);
                }
                if Self::word_com_needs_reconnect(bridge.name(), false, bridge.connection_healthy()) {
                    disconnected_com_idx = Some(i);
                }
                break;
            }
        }
        if let Some(index) = disconnected_com_idx {
            log!("Word COM bridge lost its automation connection; removing stale bridge so late-connect can retry");
            self.bridges.remove(index);
            self.active_idx = self.active_idx.min(self.bridges.len().saturating_sub(1));
            self.clear_context();
        }
        None
    }

    #[cfg(target_os = "windows")]
    fn read_context_windows(&mut self, fg: &ForegroundRoute) -> Option<CursorContext> {
        let other_writing_app = fg.is_other && self.platform.is_writing_app(&fg.app);
        if windows_notepad_non_prose_viewer(&fg.app) {
            self.last_context = None;
            return None;
        }
        let is_supported = fg.word_is_foreground || fg.is_browser || fg.is_notepad || other_writing_app;
        if !is_supported {
            // Explorer, Slack, terminals, and other hops are not writing
            // surfaces. Do not keep the previous app's context marked live.
            if !fg.our_window_focused {
                for bridge in self.bridges.iter() {
                    if bridge.name() == "Browser" {
                        bridge.end_foreground_session();
                    }
                }
            }
            return None;
        }

        if fg.is_browser {
            if let Some(ctx) = self.try_browser_context(fg) {
                return Some(ctx);
            }
            self.maybe_repair_browser_native_host();
            self.last_context = None;
            return None;
        } else {
            for bridge in self.bridges.iter() {
                if bridge.name() == "Browser" {
                    bridge.end_foreground_session();
                }
            }
        }

        if fg.word_is_foreground {
            if let Some(ctx) = self.try_word_context(fg) {
                return Some(ctx);
            }
            self.last_context = None;
            return None;
        }

        // Windows UIA bridge: Notepad and Teams. Other apps are not writing
        // surfaces under the allowlist.
        if fg.is_notepad || other_writing_app {
            self.last_user_was_browser = false;
            let accessibility_idx = self.bridges
                .iter()
                .position(|b| b.name() == "Accessibility");
            for bridge in self.bridges.iter() {
                if bridge.name() == "Accessibility" {
                    bridge.set_fg_hwnd(fg.app.handle);
                    bridge.set_fg_exe(&fg.app.exe_name);
                    bridge.set_fg_title(&fg.app.title);
                }
            }
            if let Some(i) = accessibility_idx {
                if let Some(ctx) = self.bridges[i].read_context() {
                    // Returning this even when the text is momentarily empty is
                    // important on Windows: modern Notepad/Sticky Notes can
                    // expose a blank focused element for the first focus poll.
                    // Falling through would return Word/previous-app context
                    // and make Spell look stuck until another app switch.
                    let owner_pid = self.route_owner_pid(fg);
                    self.activate_context_route(i, &ctx, owner_pid);
                    self.last_user_pid = fg.app.pid;
                    self.last_context = Some(ctx.clone());
                    return Some(ctx);
                }

                self.last_context = None;
                return None;
            }
        }

        self.last_context = None;
        None
    }

    #[cfg(target_os = "macos")]
    fn read_context_macos(&mut self, fg: &ForegroundRoute) -> Option<CursorContext> {
        let use_ax_bridge = fg.is_notepad || fg.is_other;
        let is_supported = fg.word_is_foreground || fg.is_browser || use_ax_bridge;
        if !is_supported {
            return self.last_context.clone();
        }

        if fg.is_browser {
            if let Some(ctx) = self.try_browser_context(fg) {
                return Some(ctx);
            }
            self.maybe_repair_browser_native_host();

            // Chromium-family browsers have native-messaging support. If the
            // Browser bridge has no fresh data, keep the cached Browser context
            // and never fall through to AX-mac, which can read stale background
            // app text. Safari and Firefox keep the AX fallback path.
            let chromium_family = matches!(
                fg.app.exe_name.as_str(),
                "google chrome" | "microsoft edge" | "brave browser"
                | "opera" | "vivaldi" | "arc"
            );
            if chromium_family || self.browser_extension_seen {
                return self.last_context.clone();
            }
        }

        if fg.word_is_foreground {
            if let Some(ctx) = self.try_word_context(fg) {
                return Some(ctx);
            }
            if let Some(ctx) = self.try_macos_word_ax_fallback(fg) {
                return Some(ctx);
            }
            return self.last_context.clone();
        }

        if let Some(ctx) = self.try_macos_ax_context(fg) {
            return Some(ctx);
        }
        self.last_context.clone()
    }

    #[cfg(target_os = "macos")]
    fn try_macos_word_ax_fallback(&mut self, fg: &ForegroundRoute) -> Option<CursorContext> {
        for bridge in self.bridges.iter() {
            if bridge.name() == "Accessibility (macOS)" {
                bridge.set_fg_hwnd(fg.app.pid as isize);
            }
        }
        for (i, bridge) in self.bridges.iter().enumerate() {
            if bridge.name() == "Accessibility (macOS)" {
                if let Some(ctx) = bridge.read_context() {
                    if !ctx.word.is_empty() || !ctx.sentence.is_empty() {
                        if self.active_idx != i {
                            log!("Bridge switch: {} → Accessibility (macOS) for Word fallback", self.bridges[self.active_idx].name());
                        }
                        let owner_pid = self.route_owner_pid(fg);
                        self.activate_context_route(i, &ctx, owner_pid);
                        self.last_user_pid = fg.app.pid;
                        self.last_context = Some(ctx.clone());
                        return Some(ctx);
                    }
                }
                break;
            }
        }
        None
    }

    #[cfg(target_os = "macos")]
    fn try_macos_ax_context(&mut self, fg: &ForegroundRoute) -> Option<CursorContext> {
        // Don't clobber last_user_was_browser if we landed here because the
        // Browser bridge had no data yet (fg is still a browser). Otherwise
        // we'd toggle the flag false → true → false every poll and break the
        // browser full-document path.
        if !fg.is_browser {
            self.last_user_was_browser = false;
        }
        for bridge in self.bridges.iter() {
            if bridge.name() == "Accessibility (macOS)" {
                bridge.set_fg_hwnd(fg.app.pid as isize);
            }
        }
        for (i, bridge) in self.bridges.iter().enumerate() {
            if bridge.name() == "Accessibility (macOS)" {
                if let Some(ctx) = bridge.read_context() {
                    // Some(empty) is authoritative: AxMacBridge emits it for
                    // an initialized editor after all text is deleted. None
                    // still means that Accessibility could not read a target.
                    if self.active_idx != i {
                        log!("Bridge switch: {} → Accessibility (macOS)", self.bridges[self.active_idx].name());
                    }
                    let owner_pid = self.route_owner_pid(fg);
                    self.activate_context_route(i, &ctx, owner_pid);
                    self.last_user_pid = fg.app.pid;
                    self.last_context = Some(ctx.clone());
                    return Some(ctx);
                }
                break;
            }
        }
        None
    }

    fn read_context(&mut self) -> Option<CursorContext> {
        #[cfg(target_os = "windows")]
        {
            if crate::platform::windows::idle_millis() > 10_000 {
                return self.last_context.clone();
            }
        }

        self.maybe_late_connect_word_bridge();
        let fg = self.foreground_route();
        self.log_foreground_change(&fg);

        if let Some(ctx) = self.try_word_addin_context(&fg) {
            return Some(ctx);
        }

        // Our window is foreground — return cached context.
        // NEVER try COM calls here — causes tight loop freeze.
        if fg.our_window_focused {
            self.restore_last_external_target();
            return self.last_context.clone();
        }

        #[cfg(target_os = "windows")]
        {
            return self.read_context_windows(&fg);
        }

        #[cfg(target_os = "macos")]
        {
            return self.read_context_macos(&fg);
        }

        #[cfg(not(any(target_os = "windows", target_os = "macos")))]
        {
            self.last_context.clone()
        }
    }

    fn active_bridge(&self) -> Option<&dyn TextBridge> {
        self.bridges.get(self.active_idx).map(|b| b.as_ref())
    }

    fn active_bridge_name(&self) -> &str {
        self.effective_bridge().map(|b| b.name()).unwrap_or("none")
    }

    /// Clear cached context so stale Word data is not shown after an app switch.
    fn clear_context(&mut self) {
        self.last_context = None;
        self.last_user_was_browser = false;
        self.active_route_key.clear();
    }

    fn request_word_rescan(&self) {
        for bridge in &self.bridges {
            if bridge.name() == "Word Add-in" {
                log!("Word Add-in: queued focus rescan");
                bridge.push_reply_urgent(r#"{"action":"rescan"}"#);
            }
            if bridge.name() == "Word COM" {
                log!("Word COM: queued focus rescan");
                bridge.request_rescan();
            }
        }
    }

    #[allow(dead_code)]
    fn replace_word(&self, new_text: &str) -> bool {
        self.restore_last_external_target();
        let bridge_name = self.effective_bridge().map(|b| b.name()).unwrap_or("none");
        log!("replace_word('{}') via bridge '{}' (idx={})", new_text, bridge_name, self.active_idx);
        let result = self.effective_bridge().map(|b| b.replace_word(new_text)).unwrap_or(false);
        log!("replace_word result: {}", result);
        result
    }

    fn effective_bridge(&self) -> Option<&dyn TextBridge> {
        if self.last_user_was_browser {
            self.bridges.iter().find(|b| b.name() == "Browser").map(|b| b.as_ref())
        } else {
            self.bridges.get(self.active_idx).map(|b| b.as_ref())
        }
    }

    fn bridge_for_paragraph_id(&self, paragraph_id: &str) -> Option<&dyn TextBridge> {
        if paragraph_id.starts_with("browser:") {
            return self.bridges
                .iter()
                .find(|b| b.name() == "Browser")
                .map(|b| b.as_ref());
        }

        #[cfg(target_os = "windows")]
        {
            if !paragraph_id.is_empty()
                && paragraph_id.chars().all(|c| c.is_ascii_digit())
            {
                return self.bridges
                    .iter()
                    .find(|b| b.name() == "Word COM")
                    .map(|b| b.as_ref());
            }
            if paragraph_id.starts_with("uia:") {
                return self.bridges
                    .iter()
                    .find(|b| b.name() == "Accessibility")
                    .map(|b| b.as_ref());
            }
        }

        #[cfg(target_os = "macos")]
        {
            if paragraph_id.starts_with("ax:") {
                return self.bridges
                    .iter()
                    .find(|b| b.name() == "Accessibility (macOS)")
                    .map(|b| b.as_ref());
            }
            if !paragraph_id.is_empty() {
                return self.bridges
                    .iter()
                    .find(|b| b.name() == "Word Add-in")
                    .map(|b| b.as_ref());
            }
        }

        let _ = paragraph_id;
        None
    }

    fn restore_last_external_target(&self) {
        #[cfg(target_os = "macos")]
        {
            if self.last_user_pid == 0 {
                return;
            }
            for bridge in &self.bridges {
                if bridge.name() == "Accessibility (macOS)" {
                    bridge.set_fg_hwnd(self.last_user_pid as isize);
                }
            }
        }
    }

    fn find_and_replace(&self, find: &str, replace: &str) -> bool {
        self.restore_last_external_target();
        self.effective_bridge().map(|b| b.find_and_replace(find, replace)).unwrap_or(false)
    }

    fn find_and_replace_in_context(&self, find: &str, replace: &str, context: &str) -> bool {
        self.restore_last_external_target();
        self.effective_bridge().map(|b| b.find_and_replace_in_context(find, replace, context)).unwrap_or(false)
    }

    fn find_and_replace_in_context_at(&self, find: &str, replace: &str, context: &str, char_offset: usize) -> bool {
        self.restore_last_external_target();
        self.effective_bridge().map(|b| b.find_and_replace_in_context_at(find, replace, context, char_offset)).unwrap_or(false)
    }

    fn find_and_replace_in_paragraph(&self, find: &str, replace: &str, paragraph_id: &str, context: &str, char_offset: usize) -> bool {
        self.restore_last_external_target();
        let bridge = self
            .bridge_for_paragraph_id(paragraph_id)
            .or_else(|| self.effective_bridge());
        bridge.map(|b| {
            log!(
                "find_and_replace_in_paragraph('{}'→'{}') via bridge '{}' para='{}'",
                trunc(find, 40),
                trunc(replace, 40),
                b.name(),
                trunc(paragraph_id, 12)
            );
            b.find_and_replace_in_paragraph(find, replace, paragraph_id, context, char_offset)
        }).unwrap_or(false)
    }

    fn place_cursor_at_end_of_word(&self, word: &str, paragraph_id: &str) -> bool {
        let bridge = self
            .bridge_for_paragraph_id(paragraph_id)
            .or_else(|| self.effective_bridge());
        bridge.map(|b| b.place_cursor_at_end_of_word(word, paragraph_id)).unwrap_or(false)
    }

    fn can_navigate_to_error(&self, paragraph_id: &str) -> bool {
        if paragraph_id.is_empty() {
            return self
                .effective_bridge()
                .map(|b| b.name() == "Word COM")
                .unwrap_or(false);
        }

        self.bridge_for_paragraph_id(paragraph_id)
            .map(|b| matches!(b.name(), "Word COM" | "Word Add-in"))
            .unwrap_or(false)
    }

    fn read_document_context(&self) -> Option<String> {
        self.effective_bridge().and_then(|b| b.read_document_context())
    }

    /// Read selected text from the bridge that owns the active document.
    fn read_selected_text(&self) -> Option<String> {
        self.effective_bridge()
            .and_then(|bridge| bridge.read_selected_text())
    }

    fn read_paragraph_at(&self, cursor_offset: usize) -> Option<(String, String, usize)> {
        self.effective_bridge().and_then(|b| b.read_paragraph_at(cursor_offset))
    }

    fn read_paragraphs(&self) -> Option<Vec<(String, String, usize)>> {
        self.effective_bridge().and_then(|b| b.read_paragraphs())
    }

    fn paragraph_count(&self) -> Option<usize> {
        self.effective_bridge().and_then(|b| b.paragraph_count())
    }

    fn read_full_document(&self) -> Option<String> {
        // When last user app was a browser, ONLY read from Browser bridge
        if self.last_user_was_browser {
            if let Some(browser_idx) = self.bridges.iter().position(|b| b.name() == "Browser") {
                return self.bridges[browser_idx].read_full_document();
            }
            return None;
        }
        self.effective_bridge().and_then(|b| b.read_full_document())
    }

    fn take_browser_completed_word_for_tts(&self) -> Option<String> {
        self.bridges
            .iter()
            .find(|b| b.name() == "Browser")
            .and_then(|b| b.take_completed_word_for_tts())
    }

    fn select_range(&self, char_start: usize, char_end: usize) -> Option<(i32, i32)> {
        // Try all bridges — goto must work even when our window is foreground
        for bridge in &self.bridges {
            if let Some(pos) = bridge.select_range(char_start, char_end) {
                return Some(pos);
            }
        }
        None
    }

    fn select_word_in_paragraph(&self, word: &str, paragraph_id: &str) -> bool {
        self.restore_last_external_target();
        let bridge = self
            .bridge_for_paragraph_id(paragraph_id)
            .or_else(|| self.effective_bridge());
        bridge.map(|b| {
            log!(
                "select_word_in_paragraph('{}') via bridge '{}' para='{}'",
                trunc(word, 40),
                b.name(),
                trunc(paragraph_id, 12)
            );
            b.select_word_in_paragraph(word, paragraph_id)
        }).unwrap_or(false)
    }

    fn set_target_hwnd(&self, hwnd: isize) {
        for bridge in &self.bridges {
            bridge.set_target_hwnd(hwnd);
        }
    }

    // Range-based underlines only exist in the Word bridges (COM on Windows,
    // Add-in on Mac) — char offsets mean nothing to Accessibility/Browser.
    // Route directly to the Word bridge instead of effective_bridge() so
    // underlines still land in the Word doc while the user has our own
    // window (or another app) momentarily focused. Routing via
    // effective_bridge() made every mark attempt return false the instant
    // the user tabbed away, and the errors sat unmarked until Word regained
    // focus.
    fn word_bridge(&self) -> Option<&Box<dyn TextBridge>> {
        self.bridges.iter().find(|b| b.name().contains("Word"))
    }

    fn mark_error_underline(&self, char_start: usize, char_end: usize, color: bridge::ErrorUnderlineColor) -> bool {
        self.word_bridge().map(|b| b.mark_error_underline(char_start, char_end, color)).unwrap_or(false)
    }

    fn clear_error_underline(&self, char_start: usize, char_end: usize) -> bool {
        self.word_bridge().map(|b| b.clear_error_underline(char_start, char_end)).unwrap_or(false)
    }

    fn clear_all_error_underlines(&self) -> bool {
        self.effective_bridge().map(|b| b.clear_all_error_underlines()).unwrap_or(false)
    }

    fn underline_word(&self, word: &str, paragraph_id: &str, color: &str) -> bool {
        let mut any = false;
        for b in &self.bridges { any |= b.underline_word(word, paragraph_id, color); }
        any
    }

    fn clear_underline_word(&self, word: &str, paragraph_id: &str) -> bool {
        let mut any = false;
        for b in &self.bridges { any |= b.clear_underline_word(word, paragraph_id); }
        any
    }

    fn clear_paragraph_underlines(&self, paragraph_id: &str) {
        for b in &self.bridges { b.clear_paragraph_underlines(paragraph_id); }
    }

    fn should_skip_word_spelling(&self, cursor_off: usize, word_start: usize, word_end: usize, doc_char_len: usize, word_at_cursor: &str) -> bool {
        self.effective_bridge().map(|b| b.should_skip_word_spelling(cursor_off, word_start, word_end, doc_char_len, word_at_cursor)).unwrap_or(false)
    }

    fn should_skip_sentence_grammar(&self, cursor_off: usize, sent_start: usize, sent_end: usize, ends_with_punct: bool, doc_char_len: usize, word_at_cursor: &str) -> bool {
        self.effective_bridge().map(|b| b.should_skip_sentence_grammar(cursor_off, sent_start, sent_end, ends_with_punct, doc_char_len, word_at_cursor)).unwrap_or(false)
    }
}

// --- Detect if cursor is mid-word or at a word boundary ---

fn is_mid_word(word: &str) -> bool {
    if word.is_empty() {
        return false;
    }
    let last = word.chars().last().unwrap();
    last.is_alphanumeric() || last == '-' || last == '\''
}

/// Extract the prefix being typed (partial word for completion).
fn extract_prefix(word: &str) -> &str {
    word.trim()
}

fn byte_index_for_char(text: &str, char_idx: usize) -> usize {
    text.char_indices()
        .nth(char_idx)
        .map(|(byte_idx, _)| byte_idx)
        .unwrap_or(text.len())
}

fn has_word_text_after_char(text: &str, char_idx: usize) -> bool {
    let byte_idx = byte_index_for_char(text, char_idx.min(text.chars().count()));
    text[byte_idx..].chars().any(|c| c.is_alphanumeric())
}

fn escape_json_str(s: &str) -> String {
    let mut out = String::with_capacity(s.len());
    for c in s.chars() {
        match c {
            '\\' => out.push_str("\\\\"),
            '"' => out.push_str("\\\""),
            '\n' => out.push_str("\\n"),
            '\r' => out.push_str("\\r"),
            '\t' => out.push_str("\\t"),
            c if (c as u32) < 0x20 => out.push_str(&format!("\\u{:04x}", c as u32)),
            c => out.push(c),
        }
    }
    out
}

// --- Pending BERT state types ---

/// Pending spelling BERT re-ranking
struct PendingSpellingBert {
    request_id: bert_worker::RequestId,
    /// Used only for opt-in performance diagnostics. The worker response does
    /// not carry queue time, so the UI owns the end-to-end measurement.
    queued_at: Instant,
    error_idx_word: String,       // word to match in writing_errors
    error_doc_offset: usize,
    candidates: Vec<(String, f32)>, // (candidate, ortho_sim)
    /// Route that owned the request when it was dispatched. BERT runs on a
    /// worker, so a result may arrive after the active editor has changed.
    route_key: String,
    /// When Some(...), the unknown word was underlined immediately with an
    /// empty suggestion. BERT ranking fills in the suggestion, or removes
    /// the mark if the word is later suppressed.
    deferred_push: Option<DeferredSpellingPush>,
}

#[derive(Clone)]
struct DeferredSpellingPush {
    word: String,
    sentence: String,
    paragraph_id: String,
    doc_offset: usize,
    position: usize,
    explanation: String,
}

/// Pending grammar correction BERT ranking
struct PendingGrammarBert {
    request_id: bert_worker::RequestId,
    sentence_context: String,
    doc_offset: usize,
    candidates: Vec<(String, String, String)>, // (corrected_sentence, explanation, rule_name)
    /// Route that owned this grammar correction ranking request.
    route_key: String,
}

/// Pending grammar-filter refinement after a SpellingFull BERT response.
///
/// The BERT worker can only do BERT — it must not block on SWI-Prolog.
/// So we run BERT first (no grammar), push the WritingError with the
/// raw BERT pick so the underline is visible immediately, then dispatch
/// an AsyncBatch to the grammar actor. When the grammar response lands,
/// `apply_grammar_filter` substitutes / penalises candidates and we
/// upgrade the existing WritingError's suggestion if grammar disagrees
/// with BERT's pick.
struct PendingSpellingGrammar {
    request_id: u64,
    word: String,
    paragraph_id: String,
    sentence: String,
    bert_ranked: Vec<(String, f32)>,
    /// Route that owned the post-BERT grammar refinement request.
    route_key: String,
}

/// Grammar errors of one checked sentence, on their way to the error list.
struct HeldGrammar {
    sentence: String,
    paragraph_id: String,
    doc_offset: usize,
    route_key: String,
    errors: Vec<GrammarError>,
    /// They had to wait for the spelling check of a known word.
    waited: bool,
}

/// Pending consonant confusion BERT scoring
struct PendingConsonantBert {
    request_id: bert_worker::RequestId,
    word: String,
    variants: Vec<String>,
    sentence_ctx: String,
    doc_offset: usize,
    paragraph_id: String,
    route_key: String,
    // sentences[0] = original, sentences[1..] = variants
}

/// A successful Spell replacement can immediately echo through a bridge and
/// re-enter the valid-word consonant checker. Keep that acknowledgement scoped
/// to the exact editor sentence so user-entered words are still evaluated.
struct RecentSpellReplacement {
    route_key: String,
    paragraph_id: String,
    doc_offset: usize,
    replacement: String,
    recorded_at: Instant,
}

impl RecentSpellReplacement {
    fn matches(
        &self,
        route_key: &str,
        paragraph_id: &str,
        doc_offset: usize,
        word: &str,
        now: Instant,
    ) -> bool {
        now.duration_since(self.recorded_at) <= Duration::from_secs(3)
            && self.route_key == route_key
            && self.paragraph_id == paragraph_id
            && self.doc_offset == doc_offset
            && self.replacement.eq_ignore_ascii_case(word)
    }
}

// --- egui app ---

/// Items delivered by background startup threads
enum StartupItem {
    Completer {
        model_label: String,
        model: Option<Model>,
        prefix_index: Option<PrefixIndex>,
        baselines: Option<Arc<Baselines>>,
        wordfreq: Option<Arc<HashMap<String, u64>>>,
        embedding_store: Option<Arc<EmbeddingStore>>,
        errors: Vec<String>,
    },
}

/// Lazy-loaded STT engine items
enum WhisperLoadItem {
    Final(Result<Box<dyn stt::SttEngine>, String>),
    Streaming(Result<Box<dyn stt::SttEngine>, String>),
}

struct ContextApp {
    /// Phase 14: runtime-selected language. Resolved once at startup from
    /// the --language CLI flag and shared by every part of the app that
    /// needs language-specific data (FST path, Prolog rules, BERT model,
    /// UI strings, voice/STT/OCR codes, …).
    language: std::sync::Arc<dyn language::LanguageBundle>,
    /// Runtime-selected interface language. This controls app chrome only;
    /// `language` remains the writing/spelling/model language.
    ui_language: std::sync::Arc<dyn language::LanguageBundle>,
    /// Persisted UI language setting: "auto", "nb", "nn", or "en".
    ui_language_setting: String,
    manager: BridgeManager,
    context: CursorContext,
    last_poll: Instant,
    poll_interval: Duration,
    follow_cursor: bool,
    last_caret_pos: Option<(i32, i32)>,
    /// Last non-Spell writing surface. Used for layout while the user clicks
    /// Spell's floating toolbar, because the OS foreground becomes OurApp
    /// before the click finishes.
    last_external_layout_app: platform::ForegroundApp,
    /// After goto, freeze window position for a few seconds so it doesn't jump back
    goto_freeze_until: Option<Instant>,
    /// Anchor position during Cmd+scroll zoom — forced back every frame
    zoom_anchor: Option<egui::Pos2>,
    /// Measured content height from previous frame — used for auto-sizing window
    last_content_height: f32,
    // Grammar checker (kept for main-thread dictionary lookups; SWI grammar ops go through actor)
    checker: Option<AnyChecker>,
    /// Direct analyzer reference for dictionary lookups (cloned from checker before actor takes it)
    analyzer: Option<std::sync::Arc<mtag::Analyzer>>,
    /// Other installed language dictionaries used to avoid cross-language autocorrections.
    foreign_analyzers: Vec<(String, Arc<mtag::Analyzer>)>,
    /// Grammar actor: runs grammar checking on background thread
    grammar_actor: Option<grammar_actor::GrammarActorHandle>,
    grammar_errors: Vec<GrammarError>,
    last_checked_sentence: String,
    /// Shared errors JSON for HTTP /errors endpoint (test verification)
    shared_errors_json: std::sync::Arc<std::sync::Mutex<String>>,
    // Word completer — BERT model lives in dedicated worker thread (no lock contention)
    bert_worker: Option<bert_worker::BertWorkerHandle>,
    bert_ready: bool,
    completion_cancel: Arc<std::sync::atomic::AtomicBool>,
    /// Last time context changed — for debouncing completion dispatch
    last_context_change: Instant,
    /// The cache key we last dispatched (avoid re-dispatching same)
    dispatched_key: String,
    last_dispatched_sentence: String,
    pending_incomplete_sentence: Option<(String, String, usize, Instant)>, // (sentence, para_id, doc_offset, timestamp)
    /// A Word Add-in replacement that is expected to echo back as a changed paragraph.
    /// Its text may shrink, but it is not a user cut/delete.
    pending_addin_replacement: Option<(String, String, String, Instant)>, // (paragraph_id, find, replace, timestamp)
    grammar_inflight: std::collections::HashSet<u64>, // hashes of sentences sent to grammar actor, not yet responded
    paragraph_texts: std::collections::HashMap<String, String>, // paragraph_id → latest text, for building doc text
    /// Word Add-in paragraph start offsets. Mac Word taskpane uses synthetic
    /// offsets from paragraph order, so same-text paragraphs must still be
    /// reprocessed when their document position changes.
    paragraph_doc_starts: std::collections::HashMap<String, usize>,
    /// Last observed Word paragraph count — a DROP means paragraphs were
    /// deleted (cut/select-delete), which the cursor-paragraph feed can't see.
    last_para_count: usize,
    /// Throttle for the background paragraph-count probe (bulk-delete
    /// detection must run even when the Word context doesn't change).
    last_para_probe: Instant,
    /// Final per-sentence verdicts (grammar + BERT-ranked spelling), keyed by
    /// normalized sentence text. Survives doc switches and app restarts.
    sentence_cache: SentenceCache,
    last_grammar_ctx_key: String,
    last_known_cursor_offset: Option<usize>,
    prefix_index: Option<PrefixIndex>,
    baselines: Option<Arc<Baselines>>,
    wordfreq: Option<Arc<HashMap<String, u64>>>,
    /// Raw FST for compound word decomposition (Source 13)
    compound_fst: Option<Arc<fst::raw::Fst<Vec<u8>>>>,
    embedding_store: Option<Arc<EmbeddingStore>>,
    completions: Vec<Completion>,
    /// Open suggestions (any word) for fill-in-the-blank mode
    open_completions: Vec<Completion>,
    last_completed_prefix: String,
    /// Timestamp when last CompleteWord was dispatched (for round-trip measurement)
    last_completion_dispatch: Instant,
    /// Keep window large briefly after replacement so it doesn't shrink instantly
    last_replace_time: Instant,
    /// Cache: (masked_sentence, logits) from single_forward — reused when only prefix changes
    cached_forward: Option<(String, Vec<f32>)>,
    /// Cache: (masked_sentence, right_column) — right column only depends on logits, not prefix
    cached_right_column: Option<(String, Vec<(String, f32)>)>,
    /// Cache: (masked_sentence, scored_words) — mtag supplement BERT-ranked results
    cached_mtag_supplement: Option<(String, Vec<(String, f32)>)>,
    // Embedding sync
    last_embedding_sync: Instant,
    embedding_sync_interval: Duration,
    // Settings
    grammar_completion: bool,
    speak_on_space: bool,
    /// When true, hovering a suggestion/candidate word shows a large-font
    /// tooltip preview to aid dyslexic readers.
    hover_zoom: bool,
    /// Active color theme (0=Krem, 1=Havblå, 2=Sval grå, 3=Mørk).
    theme: u8,
    last_space_speak: Instant,
    quality: u8, // 0=fast, 1=balanced, 2=full
    // Debounce: wait before running completion
    last_prefix_change: Instant,
    debounce_ms: u64,
    pending_completion: bool,
    // Completion selection mode (Ctrl+Space to enter, arrows to navigate, Enter to accept)
    selected_completion: Option<usize>,
    selection_mode: bool,
    /// Target app's HWND to return focus to (Word, Notepad, etc.)
    app_handle: Option<isize>,
    /// Platform abstraction for OS-specific services
    platform: Box<dyn platform::PlatformServices>,
    /// Resolved data paths (S3 cache or local dev)
    resolved_paths: ResolvedPaths,
    /// Mask token for this language's BERT model ("<mask>" or "[MASK]")
    mask_token: String,
    /// Track Ctrl+Space held to prevent repeated activation
    ctrl_space_held: bool,
    /// Which column is selected: 0=left (completions), 1=right (open_completions)
    selected_column: u8,
    // Status
    load_errors: Vec<String>,
    // Tab navigation
    selected_tab: usize, // 0=Innhold, 1=Grammatikk, 2=Innstillinger, 3=Debug
    /// When the user clicked the bulb / pencil icon to manually pick a tab.
    /// Auto-switch (the rule that flips empty tab → tab with content) honours
    /// this for a short grace window so a manual click doesn't get yanked
    /// back the next frame.  Reported 2026-05-18: "by default bulb icon is
    /// off, and when I am trying to toggle it on its not turning on. Its
    /// like something it forcing it back off."  Root cause: the auto-switch
    /// runs every frame BEFORE the click handler, so the click sets tab=0
    /// in frame N and the auto-switch flips it back to 1 in frame N+1
    /// whenever errors exist + completions don't.
    manual_tab_click_at: Option<Instant>,
    show_debug_tab: bool,
    /// Independent panel toggles (replaces tab-radio for bulb/pencil). Both
    /// default true so users see suggestions + grammar errors together;
    /// either can be turned off via the bulb / pencil icons in the toolbar.
    /// Persisted to settings.json.
    show_completions: bool,
    show_grammar: bool,
    /// Error index to scroll to when cursor clicks on an underlined word
    focused_error_idx: Option<usize>,
    focused_error_set_time: Instant,
    focused_error_scroll_done: bool,
    /// Error index pinned to top of list (persists until explicitly cleared)
    // Error list (spelling + grammar)
    writing_errors: Vec<WritingError>,
    /// Words the user has chosen to ignore (spelling)
    ignored_words: std::collections::HashSet<String>,
    /// User dictionary — words added by the user (persisted in redb)
    user_dict: Option<user_dict::UserDict>,
    /// Show user dictionary editor window
    show_settings_window: bool,
    /// Which tab of the settings window is active: 0=Skriving, 1=Tale, 2=Visning, 3=Språk.
    settings_tab: u8,
    show_userdict_window: bool,
    /// Text input for new word in user dict editor
    userdict_new_word: String,
    /// Last word that was spell-checked (to avoid re-checking)
    last_spell_checked_word: String,
    /// Authoritative document text from paragraph reads — used for grammar/spelling/pruning
    last_doc_text: String,
    /// Approximate doc length from masked_sentence — used only for change detection
    last_doc_approx_len: usize,
    /// Word just replaced — reject doc text updates that still contain this word (stale)
    last_replaced_word: Option<String>,
    /// Hash of last document text — skip entire update if doc unchanged
    last_doc_hash: u64,
    /// Document word frequency map — rebuilt when doc hash changes.
    /// Maps lowercase word → count in current document.
    doc_word_counts: HashMap<String, u16>,
    /// Hash when doc_word_counts was last built
    doc_word_counts_hash: u64,
    /// Number of sentences in last scan — detect paste vs fix
    last_sentence_count: usize,
    /// Hashes of sentences already checked for Prolog sub-splitting (expensive, persists across doc changes)
    prolog_checked_hashes: std::collections::HashSet<u64>,
    /// Hashes of sentences grammar-checked and found clean (no errors)
    processed_sentence_hashes: std::collections::HashSet<u64>,
    /// Track which sentence hashes belong to which paragraph (for cleanup on paragraph change/delete)
    paragraph_sentence_hashes: HashMap<String, Vec<u64>>,
    /// Pending spelling work — checked incrementally
    spelling_queue: Vec<SpellingQueueItem>,
    pending_com_midword_check: Option<PendingComMidwordCheck>,
    /// Pending grammar work: sentences still to check (incremental, one per frame)
    grammar_queue: Vec<(String, usize)>,
    /// Total sentences when grammar scan started (for progress bar)
    grammar_queue_total: usize,
    /// Whether a grammar scan is in progress (shows indicator in UI)
    grammar_scanning: bool,
    /// LLM grammar correction
    llm_actor: Option<llm_actor::LlmActorHandle>,
    llm_checked_hashes: std::collections::HashSet<u64>,
    llm_sent_count: Vec<Instant>,           // rate limiting (rolling hour)
    llm_waiting: bool,                      // spinner: waiting for LLM response
    llm_waiting_since: Instant,             // when we started waiting
    /// Cooldown after a fix — don't prune errors until canvas has repainted with new text
    /// Recently fixed words — don't re-detect these as errors (cleared when fresh text arrives from extension)
    /// Deferred find-and-replace (word, replacement, optional sentence context, doc char offset) — executed next frame
    pending_fix: Option<(String, String, String, usize, String)>, // (find, replace, sentence_context, doc_offset, paragraph_id)
    /// Queue of additional find-and-replace ops waiting to run after
    /// `pending_fix` clears. Populated by `dispatch_local_fix_all`
    /// (the ✨ button) so each error gets applied one-frame-at-a-time
    /// through the existing single-fix pipeline — same offset-adjustment
    /// + underline-cleanup logic, no special bulk path needed.
    fix_queue: std::collections::VecDeque<(String, String, String, usize, String)>,
    /// After a successful fix, wait for Word to regain focus before sending the
    /// cursor-placement command. (replacement_word, paragraph_id, target_pid,
    /// started_at). Each frame we check the OS foreground app; when it matches
    /// target_pid, we send `cursorEnd` to the add-in and clear this state.
    /// Times out after 3s.
    pending_cursor_place: Option<(String, String, u32, Instant)>,
    /// Pending consonant confusion candidates — validated with grammar checker after check_spelling
    pending_consonant_checks: Vec<WritingError>,
    /// Pending async BERT scoring for spelling re-ranking
    pending_spelling_bert: Vec<PendingSpellingBert>,
    /// Pending async BERT scoring for grammar correction ranking
    pending_grammar_bert: Vec<PendingGrammarBert>,
    /// Pending async BERT scoring for consonant confusion
    pending_consonant_bert: Vec<PendingConsonantBert>,
    held_grammar: Vec<HeldGrammar>,
    /// Successful Spell replacements awaiting their short-lived bridge echo.
    recent_spell_replacements: Vec<RecentSpellReplacement>,
    /// Pending async grammar-filter refinement (post-BERT spelling)
    pending_spelling_grammar: Vec<PendingSpellingGrammar>,
    /// Suggestion window: (misspelled_word, candidates)
    suggestion_window: Option<(String, Vec<(String, f32)>)>,
    suggestion_selection: std::sync::Arc<std::sync::Mutex<Option<usize>>>,
    /// Rule info popup: (rule_name, explanation, sentence_context, fix_idx, suggestion)
    rule_info_window: Option<(String, String, String, usize, String)>,
    /// When true, the rule-info popup shows the full details (description,
    /// examples, etc). When false, it shows only the minimal teacher's
    /// red-pen diff (dyslexia-friendly). Reset to false each time the
    /// popup opens.
    rule_info_show_more: bool,
    /// LLM changes for the currently open rule_info_window (from, to, why)
    rule_info_llm_changes: Vec<(String, String, String)>,
    // OCR clipboard monitoring
    ocr: Option<ocr::OcrClipboard>,
    ocr_receiver: Option<std::sync::mpsc::Receiver<Result<String, String>>>,
    ocr_text: Option<String>,
    ocr_copy_mode: bool, // true = copy to clipboard, false = speak
    // Math OCR (lazy-loaded)
    math_receiver: Option<std::sync::mpsc::Receiver<Result<String, String>>>,
    // Microphone / Whisper
    whisper_engine: Option<Arc<Mutex<Box<dyn stt::SttEngine>>>>,       // final model (medium-q5 or tiny)
    whisper_streaming: Option<Arc<Mutex<Box<dyn stt::SttEngine>>>>,    // streaming model (base; None in tiny mode)
    mic_handle: Option<stt::MicHandle>,
    mic_transcribing: bool,
    mic_waiting_final_since: Option<Instant>,
    mic_result_text: Option<String>,
    whisper_error_text: Option<String>,
    /// Receiver for "Forbedre" re-transcription result (Windows only)
    improve_rx: Option<std::sync::mpsc::Receiver<String>>,
    improve_running: bool,
    /// 0 = Rask (tiny only, ~75MB), 1 = Beste (base streaming + medium-q5 final, ~690MB)
    whisper_mode: u8,
    /// Receiver for lazy-loaded whisper engines
    whisper_load_rx: Option<std::sync::mpsc::Receiver<WhisperLoadItem>>,
    /// Background download progress for Whisper model files before lazy-load.
    whisper_download: Option<downloader::SharedProgress>,
    /// True while whisper models are being loaded
    whisper_loading: bool,
    /// Status message during whisper model loading
    whisper_load_status: String,
    /// Start recording as soon as whisper finishes loading
    whisper_pending_record: bool,
    // Voice selection window
    show_voice_window: bool,
    ui_scale: f32,
    voice_list: Vec<tts::VoiceInfo>,
    // Startup loading
    startup_rx: Option<std::sync::mpsc::Receiver<StartupItem>>,
    startup_done: Vec<String>,    // labels of completed items
    startup_total: usize,         // total items to load
    /// Tracks whether the foreground app was a browser in the previous poll,
    /// so we can detect the Word→Browser transition and clear stale errors.
    prev_fg_was_browser: bool,
    /// Window title of the last foreground Word window, used to detect
    /// document switches (Document1 → Document2) and clear stale errors.
    prev_word_title: String,
    /// Last writing-surface editor identity: pid, HWND, title, and focused
    /// editor. Same-pid Teams chats and Notepad tabs change this without a
    /// process switch.
    prev_editor_key: String,
    /// Last writing-surface window title. Notepad tab switches still need the
    /// live caption even though editor identity omits volatile first-line titles.
    prev_writing_title: String,
    /// Pid of the last foreground EXTERNAL app (i.e. not our own Spell
    /// window). Used to detect cross-app switches so the BERT completion
    /// popup clears its stale prefix matches when the user moves between
    /// apps. 0 = uninitialised. Updated only for non-OurApp foregrounds so
    /// briefly clicking on Spell's own window doesn't reset the tracker.
    prev_fg_pid: u32,
    /// PID of the last foreground writing surface. This intentionally skips
    /// transient non-writing foregrounds like Explorer and Task Switching.
    prev_writing_fg_pid: u32,
    /// True while Cursor, Slack, or another unsupported app is focused.
    /// Visible errors stay hidden until the same writing editor returns.
    writing_context_suspended: bool,
    parked_writing_pid: u32,
    parked_editor_key: String,
    parked_writing_errors: Vec<WritingError>,
    parked_last_context: Option<CursorContext>,
    /// Whether the previous foreground writing surface was Word. A switch that
    /// involves Word on either side keeps Word error state (partial clear).
    prev_writing_fg_was_word: bool,
    /// True when the foreground app is a browser this frame. Set at the
    /// top of every update() so grammar/BERT pollers can gate on it.
    suppress_errors: bool,
    /// Last frame's writing-app state. None = uninitialised; Some(true) means
    /// the previous foreground app was one Spell can help with (Word, Notes,
    /// browser, ...); Some(false) means it was a code editor / terminal /
    /// system utility. Used to emit Minimized(true)/Minimized(false) only on
    /// the transition rather than every frame.
    prev_was_writing_app: Option<bool>,
    /// Velopack auto-update service. Polls pegesund/spell_binaries on a
    /// background thread; UI reads `update_service.status()` to decide
    /// whether to render the update banner / version label in Settings.
    update_service: std::sync::Arc<crate::updates::UpdateService>,
    /// Last update version we already noted in this process. Mirrors
    /// `UserSettings::last_notified_update_version` but kept on the app
    /// to avoid re-reading settings.json every frame. None initially —
    /// loaded from settings on first frame (so the `Default` works).
    last_notified_update_version: String,
    /// `Some(version, deadline)` when an update toast is on screen. Toast
    /// auto-dismisses at `deadline`. Cleared on click. Drives the
    /// once-per-version notification — if we already toasted for this
    /// version (recorded in `last_notified_update_version`), don't show
    /// it again until a *newer* version appears.
    update_toast: Option<(String, Instant)>,
    /// Tracks the last AlwaysOnTop state we explicitly told the OS about,
    /// so we can keep re-asserting topmost every frame (cheap; recovers
    /// from topmost theft) but only send the WindowLevel(Normal) command
    /// on a real transition (per-frame Normal raised the popup above its
    /// own Settings window because HWND_NOTOPMOST also re-orders).
    last_window_always_on_top: Option<bool>,
    /// egui does not refresh runtime minimized state on macOS. Keep the
    /// manual request active until the restored viewport regains focus.
    #[cfg(target_os = "macos")]
    mac_manual_minimized: bool,
    #[cfg(target_os = "macos")]
    mac_viewport_was_focused: bool,
}

/// Build left completions via BPE extension (when prefix_index has matches).
/// Runs on background thread — no access to self.
fn build_bpe_completions(
    model: &mut Model,
    masked: &str,
    prefix_lower: &str,
    matches: &[(u32, String)],
    logits: &[f32],
    wordfreq: Option<&HashMap<String, u64>>,
    nearby_words: &std::collections::HashSet<String>,
    mtag_valid: &std::collections::HashSet<String>,
    capitalize: bool,
    cancel: &std::sync::atomic::AtomicBool,
) -> Vec<Completion> {
    use std::sync::atomic::Ordering;

    let is_valid = |w: &str| -> bool {
        let key = w.to_lowercase();
        if nearby_words.contains(&key) { return false; }
        wordfreq.map_or(true, |wf| wf.contains_key(&key))
    };
    let cap = |s: &str| -> String {
        let mut c = s.chars();
        match c.next() {
            None => String::new(),
            Some(f) => f.to_uppercase().to_string() + c.as_str(),
        }
    };

    let mut token_scored: Vec<(String, f32)> = matches.iter()
        .map(|(tid, word)| (word.clone(), logits[*tid as usize]))
        .collect();
    token_scored.sort_by(|a, b| b.1.partial_cmp(&a.1).unwrap_or(std::cmp::Ordering::Equal));

    struct Candidate {
        token_ids: Vec<u32>,
        word: String,
        score: f32,
        done: bool,
    }
    let mut candidate_set: std::collections::HashSet<String> = std::collections::HashSet::new();
    let mut candidates: Vec<Candidate> = Vec::new();

    // Top 20 by logit
    for (tok_word, tok_score) in token_scored.iter().take(20) {
        if candidate_set.insert(tok_word.clone()) {
            if let Some((tid, _)) = matches.iter().find(|(_, w)| w == tok_word) {
                candidates.push(Candidate {
                    token_ids: vec![*tid],
                    word: tok_word.clone(),
                    score: *tok_score,
                    done: false,
                });
            }
        }
    }
    // Top 20 long tokens (≥5 chars)
    let mut long_tokens: Vec<&(String, f32)> = token_scored.iter()
        .filter(|(w, s)| w.len() >= 5 && *s > 0.0)
        .collect();
    long_tokens.sort_by(|a, b| b.1.partial_cmp(&a.1).unwrap_or(std::cmp::Ordering::Equal));
    for (tok_word, tok_score) in long_tokens.iter().take(20) {
        if candidate_set.insert(tok_word.clone()) {
            if let Some((tid, _)) = matches.iter().find(|(_, w)| w == tok_word) {
                candidates.push(Candidate {
                    token_ids: vec![*tid],
                    word: tok_word.clone(),
                    score: *tok_score,
                    done: false,
                });
            }
        }
    }

    let mt = model.mask_token_str();
    let mask_parts: Vec<&str> = masked.splitn(2, &mt).collect();
    let ctx_before = mask_parts[0].trim_end();
    let ctx_after = mask_parts.get(1).map(|s| s.trim_start()).unwrap_or(".");

    let max_steps = if prefix_lower.len() <= 3 { 3 } else { 1 };
    for _step in 0..max_steps {
        if cancel.load(Ordering::Acquire) { return vec![]; }
        let best_score = candidates.iter()
            .filter(|c| !c.done)
            .map(|c| c.score)
            .fold(f32::NEG_INFINITY, f32::max);
        let threshold = best_score - 15.0;
        let mut to_extend: Vec<usize> = candidates.iter().enumerate()
            .filter(|(_, c)| !c.done && c.score >= threshold)
            .map(|(i, _)| i)
            .collect();
        for c in candidates.iter_mut() {
            if !c.done && c.score < threshold { c.done = true; }
        }
        let batch_cap = if prefix_lower.len() <= 2 { 5 } else { 10 };
        to_extend.truncate(batch_cap);
        if to_extend.is_empty() { break; }

        let batch_texts: Vec<String> = to_extend.iter()
            .map(|&i| {
                let accumulated = model.tokenizer
                    .decode(&candidates[i].token_ids, false)
                    .unwrap_or_default();
                let accumulated = accumulated.trim();
                format!("{} {}<mask> {}", ctx_before, accumulated, ctx_after)
            })
            .collect();

        match model.batched_forward_argmax(&batch_texts) {
            Ok((argmaxes, _)) => {
                for (k, &i) in to_extend.iter().enumerate() {
                    let best_id = argmaxes[k];
                    let best_token = &model.id_to_token[best_id as usize];
                    let is_continuation = !best_token.starts_with('Ġ')
                        && !matches!(best_token.as_str(), "." | "," | "!" | "?" | ";" | ":");
                    if is_continuation {
                        candidates[i].token_ids.push(best_id);
                        candidates[i].word = model.tokenizer
                            .decode(&candidates[i].token_ids, false)
                            .unwrap_or_default().trim().to_string();
                    } else {
                        candidates[i].done = true;
                    }
                }
            }
            Err(_) => break,
        }
    }

    let mut left_scored: Vec<(String, f32)> = Vec::new();
    let mut seen_words: std::collections::HashSet<String> = std::collections::HashSet::new();
    for c in &candidates {
        let key = c.word.to_lowercase();
        if is_valid(&key) && seen_words.insert(key.clone()) {
            left_scored.push((key, c.score));
        }
    }
    eprintln!("BPE candidates: [{}]",
        candidates.iter().take(10).map(|c| format!("{}({:.1},done={})", c.word, c.score, c.done))
        .collect::<Vec<_>>().join(", "));

    left_scored.sort_by(|a, b| b.1.partial_cmp(&a.1).unwrap_or(std::cmp::Ordering::Equal));
    left_scored.into_iter()
        .take(25)
        .map(|(w, s)| Completion {
            word: if capitalize { cap(&w) } else { w },
            score: s,
            elapsed_ms: 0.0,
        })
        .collect()
}

/// Build left completions from pre-fetched mtag candidates scored by BERT.
/// Runs on background thread — no access to self.
fn build_mtag_completions(
    model: &mut Model,
    masked: &str,
    mtag_candidates: &[String],
    logits: &[f32],
    capitalize: bool,
    cancel: &std::sync::atomic::AtomicBool,
) -> Vec<Completion> {
    use std::sync::atomic::Ordering;
    if mtag_candidates.is_empty() { return vec![]; }

    let cap = |s: &str| -> String {
        let mut c = s.chars();
        match c.next() {
            None => String::new(),
            Some(f) => f.to_uppercase().to_string() + c.as_str(),
        }
    };

    let mt2 = model.mask_token_str();
    let mask_parts: Vec<&str> = masked.splitn(2, &mt2).collect();
    let ctx_before = mask_parts[0].trim_end();
    let ctx_after = mask_parts.get(1).map(|s| s.trim_start()).unwrap_or(".");

    let candidates_with_tokens: Vec<(String, Vec<u32>)> = mtag_candidates.iter()
        .filter_map(|w| {
            let enc = model.tokenizer.encode(format!(" {}", w).as_str(), false).ok()?;
            let ids: Vec<u32> = enc.get_ids().to_vec();
            if ids.is_empty() { return None; }
            Some((w.clone(), ids))
        })
        .collect();

    // First-token score
    let mut scores: Vec<f32> = candidates_with_tokens.iter()
        .map(|(_, ids)| logits[ids[0] as usize])
        .collect();

    // Multi-token scoring
    let max_tokens = candidates_with_tokens.iter().map(|(_, ids)| ids.len()).max().unwrap_or(1);
    for t in 1..max_tokens {
        if cancel.load(Ordering::Acquire) { return vec![]; }
        let to_score: Vec<usize> = candidates_with_tokens.iter().enumerate()
            .filter(|(_, (_, ids))| ids.len() > t)
            .map(|(i, _)| i)
            .collect();
        if to_score.is_empty() { break; }

        let mut unique_prefixes: Vec<Vec<u32>> = Vec::new();
        let mut prefix_to_idx: std::collections::HashMap<Vec<u32>, usize> = std::collections::HashMap::new();
        let mut candidate_to_prefix: Vec<usize> = Vec::new();
        for &i in &to_score {
            let token_prefix = candidates_with_tokens[i].1[..t].to_vec();
            let pidx = if let Some(&existing) = prefix_to_idx.get(&token_prefix) {
                existing
            } else {
                let idx = unique_prefixes.len();
                prefix_to_idx.insert(token_prefix.clone(), idx);
                unique_prefixes.push(token_prefix);
                idx
            };
            candidate_to_prefix.push(pidx);
        }

        let batch_texts: Vec<String> = unique_prefixes.iter()
            .map(|ids| {
                let partial = model.tokenizer.decode(ids, false).unwrap_or_default();
                format!("{} {}<mask> {}", ctx_before, partial.trim(), ctx_after)
            })
            .collect();

        if let Ok((batch_logits, _)) = model.batched_forward(&batch_texts) {
            for (k, &i) in to_score.iter().enumerate() {
                let pidx = candidate_to_prefix[k];
                scores[i] += batch_logits[pidx][candidates_with_tokens[i].1[t] as usize];
            }
        }
    }

    let mut scored: Vec<(String, f32)> = candidates_with_tokens.iter().enumerate()
        .map(|(i, (w, ids))| (w.clone(), scores[i] / ids.len() as f32))
        .collect();
    scored.sort_by(|a, b| b.1.partial_cmp(&a.1).unwrap_or(std::cmp::Ordering::Equal));
    scored.into_iter()
        .take(25)
        .map(|(w, s)| Completion {
            word: if capitalize { cap(&w) } else { w },
            score: s,
            elapsed_ms: 0.0,
        })
        .collect()
}

/// Build right-column completions from logits (no model call needed).
fn build_right_completions(
    model: &Model,
    logits: &[f32],
    wordfreq: Option<&HashMap<String, u64>>,
    nearby_words: &std::collections::HashSet<String>,
    left_words: &std::collections::HashSet<String>,
    baselines: Option<&Baselines>,
    analyzer: Option<&mtag::Analyzer>,
) -> Vec<Completion> {
    let is_valid = |w: &str| -> bool {
        let key = w.to_lowercase();
        if nearby_words.contains(&key) { return false; }
        if !wordfreq.map_or(true, |wf| wf.contains_key(&key)) { return false; }
        // mtag filter: only Norwegian words (removes Danish/English junk)
        if let Some(az) = analyzer {
            if !az.has_word(&key) { return false; }
        }
        true
    };

    // PMI: subtract baseline to demote generically common words,
    // boost contextually relevant ones. "is" is common everywhere (demoted),
    // "idrett" is specific to sports context (boosted).
    let pmi_logits: Vec<f32> = if let Some(bl) = baselines {
        logits.iter().enumerate().map(|(i, &raw)| {
            let base = if i < bl.sentence.len() { bl.sentence[i] } else { 0.0 };
            raw + 1.0 * (raw - base)
        }).collect()
    } else {
        logits.to_vec()
    };

    let mut seen: std::collections::HashSet<String> = std::collections::HashSet::new();
    let mut all_scored: Vec<(String, f32)> = model.id_to_token.iter()
        .enumerate()
        .filter(|(_, tok)| tok.starts_with('Ġ'))
        .filter_map(|(i, _)| {
            let decoded = model.tokenizer
                .decode(&[i as u32], false)
                .unwrap_or_default().trim().to_lowercase();
            if decoded.is_empty() || decoded.len() <= 1 { return None; }
            if !is_valid(&decoded) || left_words.contains(&decoded) { return None; }
            if !seen.insert(decoded.clone()) { return None; }
            Some((decoded, pmi_logits[i]))
        })
        .collect();
    all_scored.sort_by(|a, b| b.1.partial_cmp(&a.1).unwrap_or(std::cmp::Ordering::Equal));
    all_scored.into_iter()
        .take(10)
        .map(|(w, s)| Completion { word: w, score: s, elapsed_ms: 0.0 })
        .collect()
}

/// The Best STT setting downloads a fast model for live partials plus a larger
/// final model; cloud mode streams locally and finalizes via the proxy.
/// Both spend the extra time on a final pass; mode 0 (tiny) does not.
fn should_auto_finalize_stt(whisper_mode: u8) -> bool {
    whisper_mode == 1 || whisper_mode == 2
}

/// Candidate budget for background word completion. Keep the active worker
/// path aligned with the legacy completer's documented quality policy.
fn completion_search_budget(quality: u8) -> (usize, usize) {
    match quality {
        0 | 1 => (5, 1),
        _ => (5, 3),
    }
}

/// Background autocomplete shares the single BERT worker with spelling and
/// grammar analysis, so correction work takes precedence while it is pending.
fn background_completion_yields_to_analysis(pending: [bool; 8]) -> bool {
    pending.into_iter().any(|is_pending| is_pending)
}

#[cfg(test)]
mod stt_quality_tests {
    use super::{
        background_completion_yields_to_analysis, completion_search_budget, should_auto_finalize_stt,
    };

    #[test]
    fn best_mode_uses_the_final_stt_model_after_recording() {
        assert!(!should_auto_finalize_stt(0));
        assert!(should_auto_finalize_stt(1));
    }

    #[test]
    fn completion_budget_respects_the_selected_quality() {
        assert_eq!(completion_search_budget(0), (5, 1));
        assert_eq!(completion_search_budget(1), (5, 1));
        assert_eq!(completion_search_budget(2), (5, 3));
    }

    #[test]
    fn background_completion_yields_while_correction_analysis_is_pending() {
        assert!(!background_completion_yields_to_analysis([false; 8]));
        assert!(background_completion_yields_to_analysis([
            false, false, true, false, false, false, false, false,
        ]));
        assert!(background_completion_yields_to_analysis([
            false, false, false, false, false, false, false, true,
        ]));
    }
}

impl ContextApp {
    fn remember_spell_replacement(
        &mut self,
        replacement: &str,
        paragraph_id: &str,
        doc_offset: usize,
    ) {
        if replacement.is_empty() {
            return;
        }
        let now = Instant::now();
        self.recent_spell_replacements.retain(|marker| {
            now.duration_since(marker.recorded_at) <= Duration::from_secs(3)
        });
        self.recent_spell_replacements.push(RecentSpellReplacement {
            route_key: self.manager.active_route_key.clone(),
            paragraph_id: paragraph_id.to_string(),
            doc_offset,
            replacement: replacement.to_string(),
            recorded_at: now,
        });
        let removed = remove_cached_variant_output(
            &mut self.sentence_cache,
            self.language.code(),
            replacement,
        );
        if removed > 0 {
            save_sentence_cache(&self.sentence_cache);
            log!(
                "Removed {} cached consonant-variant verdict(s) for Spell replacement '{}'.",
                removed,
                replacement,
            );
        }
    }

    fn is_recent_spell_replacement_output(
        &self,
        route_key: &str,
        word: &str,
        paragraph_id: &str,
        doc_offset: usize,
    ) -> bool {
        let now = Instant::now();
        self.recent_spell_replacements.iter().any(|marker| marker.matches(
            route_key,
            paragraph_id,
            doc_offset,
            word,
            now,
        ))
    }

    fn macos_word_error_scope_active(&self) -> bool {
        if !cfg!(target_os = "macos") {
            return false;
        }

        let foreground = self.platform.foreground_app();
        let foreground_kind = self.platform.classify_app(&foreground);
        let effective_foreground = if foreground_kind == platform::AppKind::OurApp
            && self.last_external_layout_app.pid != 0
        {
            &self.last_external_layout_app
        } else {
            &foreground
        };

        self.platform.classify_app(effective_foreground) == platform::AppKind::Word
    }

    fn dedup_writing_errors(&mut self) {
        let before = self.writing_errors.len();
        if before < 2 {
            return;
        }

        let mut seen: std::collections::HashSet<String> = std::collections::HashSet::new();
        let mut kept_reversed: Vec<WritingError> = Vec::with_capacity(before);
        for error in self.writing_errors.drain(..).rev() {
            if error.ignored || seen.insert(writing_error_identity_key(&error)) {
                kept_reversed.push(error);
            }
        }
        kept_reversed.reverse();
        self.writing_errors = kept_reversed;

        let removed = before.saturating_sub(self.writing_errors.len());
        if removed > 0 {
            log!("Deduplicated {} repeated writing error rows", removed);
        }
    }

    /// Clear analysis and replacement work owned by the previous editor route.
    /// The manager context is deliberately retained: callers that already read
    /// a fresh context must not lose it while rejecting stale async work.
    fn clear_route_analysis_state(&mut self) {
        self.writing_errors.clear();
        self.context = Default::default();
        self.spelling_queue.clear();
        self.pending_spelling_bert.clear();
        self.pending_spelling_grammar.clear();
        self.pending_grammar_bert.clear();
        self.pending_consonant_bert.clear();
        self.recent_spell_replacements.clear();
        self.grammar_queue.clear();
        self.grammar_queue_total = 0;
        self.processed_sentence_hashes.clear();
        self.last_doc_hash = 0;
        self.last_doc_text.clear();
        self.last_doc_approx_len = 0;
        self.last_known_cursor_offset = None;
        self.paragraph_texts.clear();
        self.paragraph_doc_starts.clear();
        self.last_para_count = 0;
        self.completions.clear();
        self.open_completions.clear();
        self.last_completed_prefix.clear();
        self.last_dispatched_sentence.clear();
        self.dispatched_key.clear();
        self.cached_forward = None;
        self.cached_right_column = None;
        self.cached_mtag_supplement = None;
        self.selected_completion = None;
        self.doc_word_counts.clear();
        self.grammar_scanning = false;
        // Clear paragraph tracking so in-flight grammar actor results are
        // treated as stale and discarded (the guard checks this map).
        self.paragraph_sentence_hashes.clear();
        self.grammar_inflight.clear();
        self.prolog_checked_hashes.clear();
        self.llm_checked_hashes.clear();
        self.llm_waiting = false;
        self.pending_incomplete_sentence = None;
        self.pending_addin_replacement = None;
        self.pending_fix = None;
        self.fix_queue.clear();
        self.pending_cursor_place = None;
        self.pending_consonant_checks.clear();
        self.focused_error_idx = None;
        self.last_spell_checked_word.clear();
        self.held_grammar.clear();
    }

    /// Reset all error/spelling/grammar state when the user switches to a
    /// different app or document, so stale results don't bleed across contexts.
    fn clear_for_app_switch(&mut self) {
        self.clear_route_analysis_state();
        self.manager.clear_context();
        self.drop_parked_writing_context();
        self.last_poll = Instant::now()
            .checked_sub(self.poll_interval)
            .unwrap_or_else(Instant::now);
    }

    fn drop_parked_writing_context(&mut self) {
        self.writing_context_suspended = false;
        self.parked_writing_pid = 0;
        self.parked_editor_key.clear();
        self.parked_writing_errors.clear();
        self.parked_last_context = None;
    }

    /// Hide the active writing session while an unsupported app is focused.
    /// The parked editor can be restored later; it must not stay live in
    /// `/errors`, tips, or Word underlines.
    fn suspend_writing_context_for_unsupported_app(&mut self) {
        if self.writing_context_suspended {
            return;
        }
        log!(
            "Unsupported foreground — suspending writing context for pid {}",
            self.prev_writing_fg_pid
        );
        let _ = self.manager.clear_all_error_underlines();
        if let Some(word) = self.manager.word_bridge() {
            let _ = word.clear_all_error_underlines();
        }
        for error in &mut self.writing_errors {
            error.underlined = false;
        }
        self.parked_writing_errors = std::mem::take(&mut self.writing_errors);
        self.parked_writing_pid = self.prev_writing_fg_pid;
        self.parked_editor_key = self.prev_editor_key.clone();
        self.parked_last_context = self.manager.last_context.clone();
        self.manager.last_context = None;
        self.writing_context_suspended = true;
        self.completions.clear();
        self.open_completions.clear();
        self.focused_error_idx = None;
        self.context = Default::default();
    }

    fn restore_parked_writing_context(&mut self) {
        log!(
            "Restoring writing context for pid {} editor '{}'",
            self.parked_writing_pid,
            trunc(&self.parked_editor_key, 60)
        );
        self.writing_errors = std::mem::take(&mut self.parked_writing_errors);
        self.manager.last_context = self.parked_last_context.take();
        self.drop_parked_writing_context();
        self.last_poll = Instant::now()
            .checked_sub(self.poll_interval)
            .unwrap_or_else(Instant::now);
        self.sync_error_underlines();
    }

    fn resume_or_drop_parked_writing_context(&mut self, fg_pid: u32, editor_key: &str) {
        if !self.writing_context_suspended {
            return;
        }
        if parked_writing_session_matches(
            self.parked_writing_pid,
            &self.parked_editor_key,
            fg_pid,
            editor_key,
        ) {
            self.restore_parked_writing_context();
            return;
        }
        log!(
            "Dropping parked writing context: parked pid {} editor '{}' → pid {} editor '{}'",
            self.parked_writing_pid,
            trunc(&self.parked_editor_key, 40),
            fg_pid,
            trunc(editor_key, 40)
        );
        let same_pid_other_editor = self.parked_writing_pid != 0 && self.parked_writing_pid == fg_pid;
        self.drop_parked_writing_context();
        if same_pid_other_editor {
            self.clear_route_analysis_state();
            self.manager.clear_context();
        }
    }

    fn cached_word_for_space_tts(&self) -> Option<String> {
        let word = self.context.word.trim();
        if word.is_empty() {
            None
        } else {
            Some(word.to_string())
        }
    }

    fn handle_space_tts(&mut self) {
        if !self.speak_on_space {
            return;
        }

        let fg = self.platform.foreground_app();
        let kind = self.platform.classify_app(&fg);
        if kind == platform::AppKind::OurApp {
            return;
        }

        let route = ForegroundRoute::new(fg, kind);
        if route.is_browser {
            // Clear the native key edge, but wait for the browser's fresh
            // text/cursor payload to identify the completed word.
            let _ = self.platform.take_space_press();
            if self.last_space_speak.elapsed() <= Duration::from_millis(400) {
                return;
            }
            if let Some(word) = self.manager.take_browser_completed_word_for_tts() {
                self.last_space_speak = Instant::now();
                log!("Browser speak-on-space: '{}'", word);
                tts::speak_word(&word);
            }
            return;
        }

        if self.last_space_speak.elapsed() <= Duration::from_millis(400)
            || !self.platform.take_space_press()
        {
            return;
        }

        let word = self
            .platform
            .get_word_before_cursor()
            .or_else(|| self.cached_word_for_space_tts());
        if let Some(word) = word {
            if !word.is_empty() {
                self.last_space_speak = Instant::now();
                log!("Speak-on-space: '{}'", word);
                tts::speak_word(&word);
            }
        }
    }

    fn context_from_paragraph_window(
        base: &CursorContext,
        paragraph_id: &str,
        text: &str,
        start_offset: usize,
    ) -> Option<CursorContext> {
        if text.trim().is_empty() {
            return None;
        }
        let cursor_abs = base.cursor_doc_offset?;
        let text_len = text.chars().count();
        let local_cursor = cursor_abs.saturating_sub(start_offset).min(text_len);
        let split = byte_index_for_char(text, local_cursor);
        let raw = RawCursorText {
            before: text[..split].to_string(),
            after: text[split..].to_string(),
        };
        let mut ctx = build_context(&raw, base.caret_pos);
        if ctx.word.is_empty() && ctx.sentence.is_empty() && ctx.masked_sentence.is_none() {
            return None;
        }
        ctx.cursor_doc_offset = Some(cursor_abs);
        ctx.paragraph_id = paragraph_id.to_string();
        Some(ctx)
    }

    fn new(
        language: std::sync::Arc<dyn language::LanguageBundle>,
        grammar_completion: bool,
        quality: u8,
        show_debug_tab: bool,
        saved_settings: UserSettings,
        paths: ResolvedPaths,
    ) -> Self {
        let saved_settings = apply_first_run_cpu_check(saved_settings);
        stt::set_skip_live_partials(saved_settings.weak_cpu);
        let platform = platform::create_platform();
        platform.init_runtime();

        let update_service = std::sync::Arc::new(crate::updates::UpdateService::new());
        let installed_version = update_service.current_version();
        // No-op when not Velopack-installed (dev runs, plain DMG).
        update_service.start_polling();

        // Auto-register the browser-companion native messaging host with
        // Chrome / Edge / Brave / Chromium. Idempotent — overwrites the
        // existing manifest + registry entry each launch so the path
        // stays accurate after Velopack restages the binary into a new
        // versioned folder. Without this, fresh Windows installs need
        // manual editing of com.cognio.spell.bridge.json + running
        // install_native_host.bat as Administrator before the browser
        // extension can connect (reported 2026-05-19).
        native_host::register_native_messaging_host_best_effort();

        let mut load_errors = Vec::new();

        // Load dictionary from resolved path (S3 cache or local dev).
        log!("Startup: loading dictionary from {}", paths.mtag_fst.display());
        let analyzer: Option<std::sync::Arc<mtag::Analyzer>> = match mtag::Analyzer::new(&paths.mtag_fst) {
            Ok(a) => {
                log!("Startup: dictionary loaded ({} entries)", a.dict_size());
                Some(std::sync::Arc::new(a))
            }
            Err(e) => {
                let msg = format!("Dictionary: {}", e);
                log!("Startup: DICTIONARY LOAD FAILED — {}", msg);
                load_errors.push(msg);
                None
            }
        };
        let compound_fst: Option<Arc<fst::raw::Fst<Vec<u8>>>> =
            compound_walker::load_fst_from_mfst(paths.mtag_fst.to_str().unwrap())
                .ok().map(|f| Arc::new(f));
        let foreign_analyzers = load_cross_language_analyzers(language.code());
        let ui_language_setting = normalize_ui_language_setting(&saved_settings.ui_language);
        let ui_language = resolve_ui_language_bundle(&ui_language_setting, &*language);

        // Spawn heavy model loading on background threads
        let (startup_tx, startup_rx) = std::sync::mpsc::channel();

        // Thread 1: BERT model + completer (using resolved paths)
        let tx2 = startup_tx.clone();
        let onnx_path = paths.onnx.clone();
        let tokenizer_path = paths.tokenizer.clone();
        let wordfreq_path = paths.wordfreq.clone();
        let model_label = language_model_label_for_ui(ui_copy_for(ui_language.code())).to_string();
        let mask_token = language.mask_token().to_string();
        let baseline_preps: Vec<String> = language.baseline_prepositions().iter().map(|s| s.to_string()).collect();
        let baseline_frame = language.baseline_frame_template().to_string();
        std::thread::spawn(move || {
            log!("Startup: {} completer thread started", model_label);
            // Wrap the load in catch_unwind so a panic in Model::load
            // (e.g. missing onnxruntime.dll on Windows, corrupt .onnx
            // file) does NOT silently kill the thread and leave the UI
            // showing "Loading <model>..." forever. Without this, the
            // startup_tx send below never runs on panic and startup_done
            // never gets the model label added — exactly the symptom user
            // reported 2026-05-19 on Windows (stuck loading bar).
            let load_result = std::panic::catch_unwind(std::panic::AssertUnwindSafe(|| {
                let data = data_dir();
                let minilm_onnx = data.join("minilm-onnx/model_optimized.onnx");
                let minilm_tok = data.join("minilm-onnx/tokenizer.json");
                let embed_cache = data.join("word_embeddings.bin");

                let mut errors = Vec::new();
                let (model_opt, prefix_index, baselines, wf, embedding_store) =
                    match ContextApp::load_completer(
                        &onnx_path, &tokenizer_path, &wordfreq_path,
                        &minilm_onnx, &minilm_tok, &embed_cache,
                        &model_label,
                        &mask_token, &baseline_preps, &baseline_frame,
                    ) {
                        Ok(parts) => parts,
                        Err(e) => {
                            let msg = format!("Completer: {}", e);
                            log!("Startup: completer load FAILED — {}", msg);
                            errors.push(msg);
                            (None, None, None, None, None)
                        }
                    };
                (model_opt, prefix_index, baselines, wf, embedding_store, errors)
            }));

            let (model_opt, prefix_index, baselines, wf, embedding_store, mut errors) = match load_result {
                Ok(parts) => parts,
                Err(panic_payload) => {
                    let msg = if let Some(s) = panic_payload.downcast_ref::<&str>() {
                        format!("Language model load panic: {}", s)
                    } else if let Some(s) = panic_payload.downcast_ref::<String>() {
                        format!("Language model load panic: {}", s)
                    } else {
                        "Language model load panic: <non-string payload>".to_string()
                    };
                    log!("Startup: {}", msg);
                    (None, None, None, None, None, vec![msg])
                }
            };

            log!("Startup: BERT-completer thread sending Completer item (model_loaded={}, errors={})",
                model_opt.is_some(), errors.len());
            if errors.is_empty() && model_opt.is_none() {
                // Defensive: if we got Ok but everything is None, surface
                // that as an explicit error so the UI knows.
                errors.push("Language model loaded as None without explicit error".to_string());
            }
            let _ = tx2.send(StartupItem::Completer {
                model_label,
                model: model_opt, prefix_index,
                baselines: baselines.map(|b| Arc::new(b)),
                wordfreq: wf,
                embedding_store: embedding_store.map(|e| Arc::new(e)),
                errors,
            });
        });

        // Whisper models are lazy-loaded on first mic press (saves ~650MB+ RAM)
        drop(startup_tx);

        ContextApp {
            language: language.clone(),
            ui_language,
            ui_language_setting,
            manager: BridgeManager::new(platform::create_platform(), language.word_language_id()),
            context: CursorContext::default(),
            last_poll: Instant::now(),
            poll_interval: Duration::from_millis(100),
            follow_cursor: true,
            goto_freeze_until: None,
            zoom_anchor: None,
            last_content_height: 150.0,
            last_caret_pos: None,
            last_external_layout_app: platform::ForegroundApp::default(),
            checker: None,
            analyzer,
            foreign_analyzers,
            compound_fst,
            grammar_actor: None,
            grammar_errors: Vec::new(),
            last_checked_sentence: String::new(),
            shared_errors_json: std::sync::Arc::new(std::sync::Mutex::new("[]".to_string())),
            bert_worker: None,
            bert_ready: false,
            completion_cancel: Arc::new(std::sync::atomic::AtomicBool::new(false)),
            last_context_change: Instant::now(),
            dispatched_key: String::new(),
            last_dispatched_sentence: String::new(),
            pending_incomplete_sentence: None,
            pending_addin_replacement: None,
            grammar_inflight: std::collections::HashSet::new(),
            paragraph_texts: std::collections::HashMap::new(),
            paragraph_doc_starts: std::collections::HashMap::new(),
            last_para_count: 0,
            last_para_probe: Instant::now(),
            sentence_cache: load_sentence_cache(installed_version.as_deref()),
            last_grammar_ctx_key: String::new(),
            last_known_cursor_offset: None,
            prefix_index: None,
            baselines: None,
            wordfreq: None,
            embedding_store: None,
            completions: Vec::new(),
            open_completions: Vec::new(),
            last_completed_prefix: String::new(),
            last_completion_dispatch: Instant::now(),
            last_replace_time: Instant::now() - Duration::from_secs(10),
            cached_forward: None,
            cached_right_column: None,
            cached_mtag_supplement: None,
            last_embedding_sync: Instant::now(),
            embedding_sync_interval: Duration::from_secs(3),
            grammar_completion,
            speak_on_space: saved_settings.speak_on_space,
            hover_zoom: saved_settings.hover_zoom,
            theme: saved_settings.theme,
            last_space_speak: Instant::now(),
            quality,
            last_prefix_change: Instant::now(),
            debounce_ms: if quality == 0 { 100 } else { 150 },
            pending_completion: false,
            selected_completion: None,
            selection_mode: false,
            app_handle: None,
            platform,
            resolved_paths: paths,
            mask_token: language.mask_token().to_string(),
            ctrl_space_held: false,
            selected_column: 0,
            load_errors,
            selected_tab: 0,
            manual_tab_click_at: None,
            show_debug_tab,
            show_completions: saved_settings.show_completions,
            show_grammar: saved_settings.show_grammar,
            focused_error_idx: None,
            focused_error_set_time: Instant::now() - Duration::from_secs(10),
            focused_error_scroll_done: false,
            writing_errors: Vec::new(),
            ignored_words: std::collections::HashSet::new(),
            user_dict: {
                let dir = dirs::home_dir().unwrap_or_default().join(".spell");
                let _ = std::fs::create_dir_all(&dir);
                match user_dict::UserDict::open(dir.join("user_words.db")) {
                    Ok(ud) => {
                        let count = ud.list_words().len();
                        if count > 0 { eprintln!("User dictionary: {} words loaded", count); }
                        Some(ud)
                    }
                    Err(e) => { eprintln!("User dictionary unavailable: {}", e); None }
                }
            },
            show_settings_window: false,
            settings_tab: 0,
            show_userdict_window: false,
            userdict_new_word: String::new(),
            last_spell_checked_word: String::new(),
            last_doc_text: String::new(),
            last_doc_approx_len: 0,
            last_replaced_word: None,
            last_doc_hash: 0,
            doc_word_counts: HashMap::new(),
            doc_word_counts_hash: 0,
            last_sentence_count: 0,
            prolog_checked_hashes: std::collections::HashSet::new(),
            processed_sentence_hashes: std::collections::HashSet::new(),
            paragraph_sentence_hashes: HashMap::new(),
            spelling_queue: Vec::new(),
            pending_com_midword_check: None,
            grammar_queue: Vec::new(),
            grammar_queue_total: 0,
            grammar_scanning: false,
            llm_actor: None,
            llm_checked_hashes: std::collections::HashSet::new(),
            llm_sent_count: Vec::new(),
            llm_waiting: false,
            llm_waiting_since: Instant::now(),
            pending_fix: None,
            fix_queue: std::collections::VecDeque::new(),
            pending_cursor_place: None,
            pending_consonant_checks: Vec::new(),
            pending_spelling_bert: Vec::new(),
            pending_grammar_bert: Vec::new(),
            pending_consonant_bert: Vec::new(),
            held_grammar: Vec::new(),
            recent_spell_replacements: Vec::new(),
            pending_spelling_grammar: Vec::new(),
            suggestion_window: None,
            suggestion_selection: std::sync::Arc::new(std::sync::Mutex::new(None)),
            rule_info_window: None,
            rule_info_show_more: false,
            rule_info_llm_changes: Vec::new(),
            ocr: match ocr::OcrClipboard::new(&*language) {
                Ok(o) => { eprintln!("OCR clipboard monitor ready"); Some(o) }
                Err(e) => { eprintln!("OCR not available: {}", e); None }
            },
            ocr_receiver: None,
            ocr_text: None,
            ocr_copy_mode: false,
            math_receiver: None,
            whisper_engine: None,
            whisper_streaming: None,
            mic_handle: None,
            mic_transcribing: false,
            mic_waiting_final_since: None,
            mic_result_text: None,
            whisper_error_text: None,
            improve_rx: None,
            improve_running: false,
            whisper_mode: saved_settings.whisper_mode,
            whisper_load_rx: None,
            whisper_download: None,
            whisper_loading: false,
            whisper_load_status: String::new(),
            whisper_pending_record: false,
            show_voice_window: false,
            ui_scale: saved_settings.ui_scale,
            voice_list: Vec::new(),
            startup_rx: Some(startup_rx),
            startup_done: Vec::new(),
            startup_total: 1, // completer only
            prev_fg_was_browser: false,
            prev_word_title: String::new(),
            prev_editor_key: String::new(),
            prev_writing_title: String::new(),
            prev_fg_pid: 0,
            prev_writing_fg_pid: 0,
            writing_context_suspended: false,
            parked_writing_pid: 0,
            parked_editor_key: String::new(),
            parked_writing_errors: Vec::new(),
            parked_last_context: None,
            prev_writing_fg_was_word: false,
            suppress_errors: false,
            prev_was_writing_app: None,
            update_service,
            last_notified_update_version: saved_settings.last_notified_update_version.clone(),
            update_toast: None,
            last_window_always_on_top: None,
            #[cfg(target_os = "macos")]
            mac_manual_minimized: false,
            #[cfg(target_os = "macos")]
            mac_viewport_was_focused: false,
        }
    }

    fn load_swipl_checker(swipl_path: &str, fst_path: &str, prolog_rules: &str, prolog_dir: &str) -> Result<SwiGrammarChecker, Box<dyn std::error::Error>> {
        SwiGrammarChecker::new(
            swipl_path,
            fst_path,
            prolog_rules,
            prolog_dir,
        )
    }

    fn clear_whisper_load_errors(&mut self) {
        self.load_errors.retain(|e| !e.starts_with("Whisper"));
        self.whisper_error_text = None;
    }

    fn start_recording_with_loaded_whisper(&mut self) {
        let Some(final_eng) = self.whisper_engine.as_ref().cloned() else {
            self.whisper_error_text = Some(ui_copy_for(self.ui_language.code()).speech_not_ready().to_string());
            self.whisper_pending_record = false;
            return;
        };
        let stream_eng = self.whisper_streaming.as_ref().unwrap_or(&final_eng).clone();
        // "Best" downloads both the fast streaming model and the larger final
        // model. Keep partials responsive, but do not present the streaming
        // result as the completed transcript in that mode.
        let auto_final = should_auto_finalize_stt(self.whisper_mode);
        match stt::start_recording(
            final_eng,
            stream_eng,
            auto_final,
            self.ui_language.ui_no_audio_captured().to_string(),
        ) {
            Ok(handle) => {
                log!("Microphone recording started");
                self.mic_handle = Some(handle);
                self.mic_transcribing = false;
                self.mic_waiting_final_since = None;
                self.mic_result_text = None;
                self.whisper_error_text = None;
            }
            Err(e) => {
                log!("Microphone error: {}", e);
                self.whisper_error_text = Some(ui_copy_for(self.ui_language.code()).microphone_error(&e));
            }
        }
    }

    #[cfg(target_os = "windows")]
    fn start_windows_whisper_download_or_load(&mut self) {
        if self.whisper_download.is_some() || self.whisper_load_rx.is_some() {
            return;
        }

        self.clear_whisper_load_errors();
        self.whisper_loading = true;
        self.whisper_pending_record = true;
        self.whisper_load_status = self.ui_language.ui_loading_speech_model().to_string();

        let lang_code = self.language.code().to_string();
        if downloader::whisper_cached(&lang_code, self.whisper_mode) {
            self.start_windows_whisper_load();
            return;
        }

        let progress = downloader::download_missing(downloader::whisper_files(&lang_code, self.whisper_mode));
        if downloader::all_done(&progress) {
            self.start_windows_whisper_load();
        } else {
            log!("Whisper: downloading missing model files (mode={})", self.whisper_mode);
            self.whisper_download = Some(progress);
        }
    }

    #[cfg(target_os = "windows")]
    fn start_windows_whisper_load(&mut self) {
        if self.whisper_load_rx.is_some() {
            return;
        }

        self.whisper_loading = true;
        let (fast_model, streaming_model, final_model) = self.language.whisper_model_names();
        self.whisper_load_status = if self.whisper_mode == 0 {
            self.ui_language.ui_loading(self.language.whisper_fast_model_label())
        } else {
            self.ui_language.ui_loading(self.language.whisper_best_model_label())
        };
        let (tx, rx) = std::sync::mpsc::channel();
        self.whisper_load_rx = Some(rx);
        let mode = self.whisper_mode;
        let lang_code = self.language.code().to_string();
        let dll_dir = whisper_dll_dir().to_string_lossy().to_string();
        log!("Whisper: using runtime dir {}", dll_dir);

        if mode == 0 {
            let lang0 = self.language.clone();
            let ui_lang0 = self.ui_language.clone();
            let model_path = downloader::whisper_model_path(&lang_code, fast_model)
                .to_string_lossy()
                .to_string();
            std::thread::spawn(move || {
                let _ = tx.send(WhisperLoadItem::Final(
                    stt::WhisperEngine::load(&dll_dir, &model_path, &*lang0, &*ui_lang0)
                        .map(|mut e| { e.set_threads(stt::whisper_threads(6)); Box::new(e) as Box<dyn stt::SttEngine> })
                ));
            });
        } else if mode == 2 {
            // Cloud mode: local base model streams live text; the FINAL pass
            // goes to the cloud. Proxy when stt_cloud_url is set (production
            // — server holds the Google credentials); otherwise the DEV-only
            // google-direct backend with stt_google_api_key. The parallel-
            // lane machinery works unchanged — cloud segments measure well
            // above the 1.2x give-up threshold.
            let cloud_cfg = load_stt_cloud_config();
            let cloud = if !cloud_cfg.stt_cloud_url.is_empty() {
                stt::CloudSttEngine::new(
                    &cloud_cfg.stt_cloud_url,
                    &cloud_cfg.stt_cloud_key,
                    self.language.stt_language_code(),
                    self.ui_language.ui_no_speech_recognized(),
                )
            } else {
                log!("CloudSTT: DEV mode — direct to Google with API key");
                stt::CloudSttEngine::new_google_direct(
                    &cloud_cfg.stt_google_api_key,
                    self.language.stt_language_code(),
                    self.ui_language.ui_no_speech_recognized(),
                )
            };
            // When the cloud fails (no network, revoked key) the final pass
            // falls back to the local streaming model loaded below.
            let fallback: stt::LocalFallback = std::sync::Arc::new(std::sync::OnceLock::new());
            let cloud = cloud.with_local_fallback(fallback.clone());
            let _ = tx.send(WhisperLoadItem::Final(Ok(Box::new(cloud) as Box<dyn stt::SttEngine>)));
            let lang1 = self.language.clone();
            let ui_lang1 = self.ui_language.clone();
            let streaming_path = downloader::whisper_model_path(&lang_code, streaming_model)
                .to_string_lossy()
                .to_string();
            std::thread::spawn(move || {
                let loaded = stt::WhisperEngine::load(&dll_dir, &streaming_path, &*lang1, &*ui_lang1)
                    .map(|mut e| {
                        e.set_threads(stt::whisper_threads(6));
                        let shared: std::sync::Arc<dyn stt::SttEngine> = std::sync::Arc::new(e);
                        let _ = fallback.set(shared.clone());
                        Box::new(stt::SharedEngine(shared)) as Box<dyn stt::SttEngine>
                    });
                let _ = tx.send(WhisperLoadItem::Streaming(loaded));
            });
        } else {
            let tx2 = tx.clone();
            let dll2 = dll_dir.clone();
            let lang1 = self.language.clone();
            let lang2 = self.language.clone();
            let ui_lang1 = self.ui_language.clone();
            let ui_lang2 = self.ui_language.clone();
            let streaming_path = downloader::whisper_model_path(&lang_code, streaming_model)
                .to_string_lossy()
                .to_string();
            let final_path = downloader::whisper_model_path(&lang_code, final_model)
                .to_string_lossy()
                .to_string();
            // Thread split: the streaming (base) and medium lanes transcribe
            // CONCURRENTLY during recording — give base 4 and medium 8 so
            // they share the CPU without starving each other. (Effective only
            // with a whisper.dll exporting spell_whisper_full_threads.)
            std::thread::spawn(move || {
                let _ = tx2.send(WhisperLoadItem::Streaming(
                    stt::WhisperEngine::load(&dll2, &streaming_path, &*lang1, &*ui_lang1)
                        .map(|mut e| { e.set_threads(stt::whisper_threads(4)); Box::new(e) as Box<dyn stt::SttEngine> })
                ));
            });
            std::thread::spawn(move || {
                let _ = tx.send(WhisperLoadItem::Final(
                    stt::WhisperEngine::load(&dll_dir, &final_path, &*lang2, &*ui_lang2)
                        .map(|mut e| { e.set_threads(stt::whisper_threads(8)); Box::new(e) as Box<dyn stt::SttEngine> })
                ));
            });
        }
        log!("Whisper: lazy-loading models (mode={})", mode);
    }

    #[cfg(target_os = "windows")]
    fn poll_windows_whisper_download(&mut self, ctx: &egui::Context) {
        let Some(progress) = self.whisper_download.clone() else {
            return;
        };

        if let Some(error) = downloader::any_error(&progress) {
            log!("Whisper model download failed: {}", error);
            let ui = ui_copy_for(self.ui_language.code());
            let error = user_facing_download_error(ui.whisper_download_context(), &error, ui);
            self.whisper_error_text = Some(error.clone());
            self.load_errors.push(error);
            self.whisper_download = None;
            self.whisper_loading = false;
            self.whisper_pending_record = false;
            return;
        }

        if downloader::all_done(&progress) {
            log!("Whisper: model downloads complete");
            self.whisper_download = None;
            self.start_windows_whisper_load();
            return;
        }

        if let Ok(rows) = progress.lock() {
            if let Some(row) = rows.iter().find(|row| !row.done) {
                self.whisper_load_status = if row.total > 0 {
                    let pct = (row.downloaded as f32 / row.total as f32 * 100.0).clamp(0.0, 100.0);
                    self.ui_language.ui_loading(&format!(
                        "{} {:.0}%",
                        localized_download_label(&row.label, ui_copy_for(self.ui_language.code())),
                        pct
                    ))
                } else {
                    self.ui_language.ui_loading(&localized_download_label(
                        &row.label,
                        ui_copy_for(self.ui_language.code()),
                    ))
                };
            }
        }
        ctx.request_repaint_after(Duration::from_millis(100));
    }

    fn load_completer(
        onnx_path: &PathBuf, tokenizer_path: &PathBuf, wordfreq_path: &PathBuf,
        minilm_onnx: &PathBuf, minilm_tok: &PathBuf, embed_cache: &PathBuf,
        model_label: &str, mask_token: &str, baseline_preps: &[String], baseline_frame: &str,
    ) -> anyhow::Result<(
        Option<Model>,
        Option<PrefixIndex>,
        Option<Baselines>,
        Option<Arc<HashMap<String, u64>>>,
        Option<EmbeddingStore>,
    )> {
        #[cfg(target_os = "windows")]
        if std::env::var("ORT_DYLIB_PATH").map(|s| s.is_empty()).unwrap_or(true) {
            anyhow::bail!(
                "ONNX Runtime 1.23+ DLL not found for Windows dev run. \
Set ORT_DYLIB_PATH, set SPELL_ORT_DYLIB, or extract ONNX Runtime to \
C:\\onnxruntime\\onnxruntime-win-x64-1.24.4\\lib\\onnxruntime.dll"
            );
        }
        log!("Startup: Loading {} from {}", model_label, onnx_path.display());
        log!("Startup:   tokenizer path: {}", tokenizer_path.display());
        log!("Startup:   onnx exists?    {}", onnx_path.exists());
        log!("Startup:   tokenizer exists? {}", tokenizer_path.exists());
        let mut model = Model::load(
            onnx_path.to_str().unwrap(),
            tokenizer_path.to_str().unwrap(),
        )?;
        log!("Startup: {} loaded. Vocab: {}, backend: {}", model_label, model.vocab_size(), model.backend_name());

        log!("Startup: Building prefix index");
        let pi = prefix_index::build_prefix_index(&model.tokenizer);
        log!("Startup: Prefix index ready ({} prefixes)", pi.len());

        log!("Startup: Computing baselines");
        let prep_refs: Vec<&str> = baseline_preps.iter().map(|s| s.as_str()).collect();
        let baselines = compute_baseline_with(&mut model, mask_token, &prep_refs, baseline_frame)?;

        let wf = wordfreq::load_wordfreq(wordfreq_path.as_path(), 10);
        log!("Startup: WordFreq loaded ({} words)", wf.len());

        // MiniLM embedding store disabled — saves ~500 MB RAM.
        // PMI topic words (via NorBERT4 baselines) still active.
        let embedding_store: Option<EmbeddingStore> = None;

        Ok((Some(model), Some(pi), Some(baselines), Some(Arc::new(wf)), embedding_store))
    }

    fn run_grammar_check(&mut self) {
        let sentence = self.context.sentence.trim().to_string();
        if sentence.is_empty() || sentence == self.last_checked_sentence {
            return;
        }
        self.last_checked_sentence = sentence.clone();

        // Grammar checking happens via the actor/queue path, not this synchronous path.
        // (checker has been moved to the grammar actor)
    }

    /// Check spelling of a word. `sentence_ctx` is the sentence it appears in.
    fn best_dictionary_distance(
        analyzer: &mtag::Analyzer,
        word_lower: &str,
        max_distance: u32,
    ) -> Option<(String, u32)> {
        if analyzer.has_word(word_lower) {
            return Some((word_lower.to_string(), 0));
        }

        analyzer
            .fuzzy_lookup(word_lower, max_distance)
            .into_iter()
            .filter(|(candidate, _)| candidate != word_lower)
            .min_by(|a, b| a.1.cmp(&b.1).then_with(|| a.0.len().cmp(&b.0.len())))
    }

    fn sentence_foreign_context_score(&self, sentence_ctx: &str, target_lower: &str) -> usize {
        let active_code = self.language.code();
        let active_analyzer = self.analyzer.as_deref();

        sentence_ctx
            .split(|c: char| !c.is_alphabetic())
            .map(|token| token.trim().to_lowercase())
            .filter(|token| token.chars().count() >= 2 && token != target_lower)
            .filter(|token| {
                if active_code == "en" && contains_norwegian_letters(token) {
                    return true;
                }
                if token.chars().count() < 3 || self.foreign_analyzers.is_empty() {
                    return false;
                }
                active_analyzer.map_or(false, |analyzer| !analyzer.has_word(token))
                    && self.foreign_analyzers.iter().any(|(_, analyzer)| analyzer.has_word(token))
            })
            .take(3)
            .count()
    }

    fn is_cross_language_spelling_token(&self, word: &str, sentence_ctx: &str) -> bool {
        let clean = word.trim().to_lowercase();
        if self.language.modal_confusion_pairs().iter().any(|(wrong, _)| *wrong == clean.as_str()) {
            return false;
        }
        if self.language.code() == "en" && contains_norwegian_letters(&clean) {
            debug_log!("Cross-language barrier: skip '{}' under English (Norwegian letter)", clean);
            return true;
        }
        if clean.chars().count() < 3 {
            return false;
        }

        let max_distance = if clean.chars().count() <= 4 { 1 } else { 2 };
        let active_best = self
            .analyzer
            .as_deref()
            .and_then(|analyzer| Self::best_dictionary_distance(analyzer, &clean, max_distance))
            .map(|(_, dist)| dist)
            .unwrap_or(u32::MAX);
        let foreign_context_score = self.sentence_foreign_context_score(sentence_ctx, &clean);

        if self.language.code() == "en"
            && clean.chars().count() >= 5
            && foreign_context_score >= 2
            && active_best > 1
        {
            debug_log!(
                "Cross-language barrier: skip '{}' under English because surrounding text looks Norwegian (active_dist={}, foreign_context_score={})",
                clean,
                active_best,
                foreign_context_score
            );
            return true;
        }

        if self.foreign_analyzers.is_empty() {
            return false;
        }

        for (code, analyzer) in &self.foreign_analyzers {
            let Some((foreign_word, foreign_dist)) =
                Self::best_dictionary_distance(analyzer, &clean, max_distance)
            else {
                continue;
            };
            if should_skip_cross_language_match(active_best, foreign_dist, foreign_context_score) {
                debug_log!(
                    "Cross-language barrier: skip '{}' for active={} because {} has '{}' at dist {} (active_dist={}, foreign_context_score={})",
                    clean,
                    self.language.code(),
                    code,
                    foreign_word,
                    foreign_dist,
                    active_best,
                    foreign_context_score
                );
                return true;
            }
        }

        false
    }

    fn transcript_language_mismatch(&self, text: &str) -> bool {
        let trimmed = text.trim();
        if trimmed.is_empty() || trimmed.starts_with("Feil:") || trimmed.starts_with("Error:") {
            return false;
        }

        let tokens: Vec<String> = trimmed
            .split(|c: char| !c.is_alphabetic())
            .map(|token| token.trim().to_lowercase())
            .filter(|token| token.chars().count() >= 2)
            .take(24)
            .collect();
        if tokens.len() < 3 || self.foreign_analyzers.is_empty() {
            return false;
        }

        let active_hits = self.analyzer.as_ref().map_or(0, |analyzer| {
            tokens.iter().filter(|token| analyzer.has_word(token)).count()
        });
        let foreign_hits = tokens
            .iter()
            .filter(|token| self.foreign_analyzers.iter().any(|(_, analyzer)| analyzer.has_word(token)))
            .count();

        if self.language.code() == "en" && contains_norwegian_letters(trimmed) && foreign_hits > active_hits {
            return true;
        }

        foreign_hits >= 3 && active_hits == 0
            || (tokens.len() >= 5 && foreign_hits >= active_hits.saturating_add(3))
    }

    fn should_surface_unknown_spelling_word(&self, word: &str, sentence_ctx: &str) -> bool {
        should_surface_unknown_spelling(
            self.user_dict.as_ref().map_or(false, |ud| ud.has_word(word)),
            self.is_cross_language_spelling_token(word, sentence_ctx),
        )
    }

    fn is_known_active_word(&self, lower_word: &str) -> bool {
        if self.analyzer.as_ref().map_or(false, |a| a.has_word(lower_word)) {
            return true;
        }
        self.language.code() != "en"
            && self.wordfreq.as_ref().map_or(false, |wf| wf.contains_key(lower_word))
    }

    fn casing_correction_for_known_word(&self, word: &str, sentence_ctx: &str) -> Option<String> {
        let clean = clean_word_token(word);
        if clean.chars().filter(|c| c.is_alphabetic()).count() < 2 {
            return None;
        }
        if clean.chars().any(|c| c.is_ascii_digit()) {
            return None;
        }

        let lower = clean.to_lowercase();
        if clean == lower {
            return None;
        }
        let abnormal_mixed = has_mixed_non_titlecase(clean);
        let long_all_upper = is_all_upper_word(clean)
            && clean.chars().filter(|c| c.is_alphabetic()).count() >= 5;
        if !abnormal_mixed && !long_all_upper {
            return None;
        }
        if self.ignored_words.contains(&lower) {
            return None;
        }
        if self.user_dict.as_ref().map_or(false, |ud| ud.has_word(&lower)) {
            return None;
        }
        if !self.is_known_active_word(&lower) {
            return None;
        }
        if self.is_cross_language_spelling_token(&lower, sentence_ctx) {
            return None;
        }

        let suggestion = if sentence_starts_with_word(sentence_ctx, clean) {
            capitalize_first_alpha(&lower)
        } else {
            lower
        };
        (suggestion != clean).then_some(suggestion)
    }

    fn should_force_cased_unknown_spelling(&self, word: &str, sentence_ctx: &str) -> bool {
        let clean = clean_word_token(word);
        let alpha_count = clean.chars().filter(|c| c.is_alphabetic()).count();
        if alpha_count < 5 || !is_all_upper_word(clean) {
            return false;
        }
        let lower = clean.to_lowercase();
        if self.ignored_words.contains(&lower) {
            return false;
        }
        if self.user_dict.as_ref().map_or(false, |ud| ud.has_word(&lower)) {
            return false;
        }
        if self.is_known_active_word(&lower) {
            return false;
        }
        !self.is_cross_language_spelling_token(&lower, sentence_ctx)
    }

    fn spelling_variants_for_suppressed_token(&self, word: &str, sentence_ctx: &str) -> Vec<String> {
        let clean = clean_word_token(word);
        if clean.chars().filter(|c| c.is_alphabetic()).count() < 2 {
            return Vec::new();
        }
        let lower = clean.to_lowercase();
        if self.ignored_words.contains(&lower) {
            return Vec::new();
        }
        if self.user_dict.as_ref().map_or(false, |ud| ud.has_word(&lower)) {
            return Vec::new();
        }
        if Self::is_code_like_spelling_token(&lower) {
            return Vec::new();
        }
        let analyzer = match &self.analyzer {
            Some(analyzer) => analyzer,
            None => return Vec::new(),
        };
        let diacritic = self
            .wordfreq
            .as_deref()
            .map(|wf| diacritic_variants_by_frequency(analyzer, self.language.code(), &lower, wf))
            .unwrap_or_default();
        if self.is_cross_language_spelling_token(&lower, sentence_ctx) {
            // "gar", "sa", "dor" are also English words, but in a Norwegian
            // sentence they are far more likely "går", "så", "dør". Keep the
            // æ/ø/å candidates unless the sentence itself looks foreign.
            if diacritic.is_empty() || self.sentence_foreign_context_score(sentence_ctx, &lower) >= 2 {
                return Vec::new();
            }
            return diacritic;
        }
        let mut variants =
            known_word_spelling_variants_for_analyzer(analyzer, self.language.code(), &lower);
        variants.extend(diacritic);
        variants.sort();
        variants.dedup();
        variants
    }

    fn accept_mic_transcript(&mut self, text: String) {
        // The macOS recognizer reports failures as "Feil: <system message>".
        // Show a clear, translated message instead of inserting that text.
        if let Some(detail) = text.strip_prefix("Feil: ") {
            log!("STT error from recognizer: {}", detail);
            let ui = ui_copy_for(self.ui_language.code());
            self.mic_result_text = None;
            self.whisper_error_text = Some(if detail.contains("Dictation") || detail.contains("Siri") {
                ui.dictation_disabled().to_string()
            } else if detail.starts_with(stt::cloud::SERVICE_UNAVAILABLE) {
                ui.speech_service_unavailable().to_string()
            } else if detail.starts_with(stt::TOO_SLOW) {
                ui.speech_too_slow().to_string()
            } else {
                ui.microphone_error(detail)
            });
            return;
        }
        if self.transcript_language_mismatch(&text) {
            log!(
                "STT language guard: rejected transcript for selected language {}: '{}'",
                self.language.code(),
                trunc(&text, 80)
            );
            self.mic_result_text = None;
            self.whisper_error_text = Some(
                ui_copy_for(self.ui_language.code()).speech_language_mismatch(self.language.display_name())
            );
        } else {
            self.whisper_error_text = None;
            self.mic_result_text = Some(text);
        }
    }

    fn check_spelling(&mut self, word: &str, sentence_ctx: &str, paragraph_id: &str, doc_offset: usize) {
        let original_word = word.trim();
        let clean = original_word.to_lowercase();
        if clean.is_empty() || clean.len() < 2 || clean == self.last_spell_checked_word {
            return;
        }
        self.last_spell_checked_word = clean.clone();

        // Skip if word is in ignore list
        if self.ignored_words.contains(&clean) {
            return;
        }

        // Skip if word is in user dictionary
        if self.user_dict.as_ref().map_or(false, |ud| ud.has_word(&clean)) {
            return;
        }

        // Skip punctuation-only, numbers, or words containing digits
        if clean.chars().all(|c| c.is_ascii_punctuation() || c.is_ascii_digit()) {
            return;
        }
        if !clean.chars().any(|c| c.is_alphabetic()) {
            return;
        }
        if clean.chars().any(|c| c.is_ascii_digit()) {
            return;
        }
        // Skip email addresses and words that are parts of email addresses
        // e.g. "havard.rye@tekna.no" may be split into "havard", "rye", "tekna", "no"
        if clean.contains('@') {
            return;
        }
        if sentence_ctx.contains('@') {
            // Check if this word is part of an email in the sentence
            let word_lower = clean.to_lowercase();
            for token in sentence_ctx.split_whitespace() {
                let t = token.trim_matches(|c: char| c == '(' || c == ')' || c == ',' || c == ';');
                if t.contains('@') {
                    let email_parts: Vec<&str> = t.split(|c: char| c == '@' || c == '.' || c == '-' || c == '_').collect();
                    if email_parts.iter().any(|p| p.to_lowercase() == word_lower) {
                        return;
                    }
                }
            }
        }
        // Split on slash and check each part separately (oppdrag/prosjekt → oppdrag, prosjekt)
        if clean.contains('/') {
            for part in clean.split('/') {
                let part = part.trim();
                if !part.is_empty() && part.len() >= 2 {
                    self.check_spelling(part, sentence_ctx, paragraph_id, doc_offset);
                }
            }
            return;
        }

        // Capitalized words: in-dict proper nouns (Oslo, Bergen, Mari) are silently
        // skipped. Unknown capitalized words used to be skipped too, which meant
        // typos of place names ("Bergeen", "Tronheim") got no spelling help at all.
        // Now we still skip unknown uppercase words unless there's a *strong*
        // single-edit fuzzy match — that catches obvious typos while keeping
        // company/product names (Tekna, etc.) silent because they don't sit
        // edit-distance 1 from any dictionary word.
        if word.trim().chars().next().map_or(false, |c| c.is_uppercase()) {
            let analyzer_opt = self.analyzer.as_ref();
            let in_dict = analyzer_opt.map_or(false, |a| a.has_word(&clean));
            if in_dict {
                return;
            }
            let has_close_match = analyzer_opt
                .map(|a| a.fuzzy_lookup(&clean, 1).iter().any(|(_, dist)| *dist <= 1))
                .unwrap_or(false);
            if !has_close_match {
                return;
            }
        }
        // Skip words with apostrophe/symbol + Norwegian ending (api'er, pdf'en)
        {
            let separators = ['\'', '\u{00b4}', '\u{2019}', '\u{2018}', '\u{0060}', '-'];
            let split = clean.char_indices().find(|(_, c)| separators.contains(c));
            if let Some((byte_pos, sep_char)) = split {
                let before = &clean[..byte_pos];
                let after = &clean[byte_pos + sep_char.len_utf8()..];
                let endings = ["er", "en", "ene", "ens", "et", "ets", "a"];
                if before.len() >= 2 && endings.contains(&after) {
                    return;
                }
            }
        }

        // Phase 14: modal verb misspellings come from the runtime-selected
        // language. BERT can't distinguish forms like "vil" vs "ville"
        // in context, so each language carries its own pair list.
        let modal_fixes = self.language.modal_confusion_pairs();
        if let Some((_, correct)) = modal_fixes.iter().find(|(wrong, _)| *wrong == clean.as_str()) {
            if !self.writing_errors.iter().any(|e| e.word == clean && e.sentence_context == sentence_ctx && e.doc_offset == doc_offset && !e.ignored) {
                let suggestion = apply_original_initial_case(correct, original_word);
                log!("modal fix: '{}' → '{}'", clean, suggestion);
                self.writing_errors.push(WritingError {
                    category: ErrorCategory::Spelling,
                    word: clean.clone(),
                    suggestion: suggestion.clone(),
                    explanation: format!("«{}» → «{}»", clean, suggestion),
                    rule_name: "stavefeil_modal".to_string(),
                    sentence_context: sentence_ctx.to_string(),
                    doc_offset,
                    position: 0,
                    ignored: false,
                    word_doc_start: 0, word_doc_end: 0, underlined: false, pinned: false, paragraph_id: paragraph_id.to_string(), error_word: String::new(), top_candidates: vec![],
                });
            }
            return;
        }

        if self.is_cross_language_spelling_token(&clean, sentence_ctx) {
            return;
        }

        // Phase 1: Dictionary lookups (immutable borrow on checker)
        let mut found;
        let kt_gt_valid_alt: Option<String>;
        let consonant_alts: Vec<String>;
        let original_found;

        {
            let analyzer = match &self.analyzer {
                Some(a) => a,
                None => return,
            };

            found = analyzer.has_word(&clean);
            // Check abbreviation: "osv" without period → try "osv."
            if !found && analyzer.has_word(&format!("{}.", clean)) {
                found = true;
            }
            if !found {
                // Check if it's a valid compound word using the compound walker
                if let Some(fst) = &self.compound_fst {
                    let results = compound_walker::compound_fuzzy_walk(
                        fst, &clean, &*self.language,
                        self.wordfreq.as_ref().map(|w| w.as_ref()),
                        None, None,
                    );
                    if results.iter().any(|r| r.total_edits == 0) {
                        found = true;
                    }
                }
                // Also accept words found in the Norwegian wordfreq corpus.
                // The English corpus is noisy and contains common misspellings
                // like "recieved" and "writting", so it must rank suggestions
                // but not mark analyzer-unknown words as correct.
                if !found && self.language.code() != "en" {
                    if let Some(wf) = &self.wordfreq {
                        if wf.contains_key(&clean) {
                            found = true;
                            log!("spell: '{}' accepted via wordfreq", clean);
                        }
                    }
                }
                if !found {
                    log!("spell: '{}' NOT in dict (sentence: '{}')", clean, trunc(sentence_ctx, 50));
                }
            }

            // kt/gt confusion: check if alt form exists
            kt_gt_valid_alt = if found {
                let alt = if clean.ends_with("kt") {
                    Some(format!("{}gt", &clean[..clean.len()-2]))
                } else if clean.ends_with("gt") {
                    Some(format!("{}kt", &clean[..clean.len()-2]))
                } else {
                    None
                };
                alt.filter(|a| analyzer.has_word(a))
            } else {
                None
            };

            // Consonant confusion: find valid alternatives with shared POS
            consonant_alts = if found && clean.len() >= 4 {
                let orig_pos = {
                    let mut pos = std::collections::HashSet::new();
                    if let Some(readings) = analyzer.dict_lookup(&clean) {
                        for r in &readings { pos.insert(r.pos.to_string()); }
                    }
                    pos
                };
                consonant_variants(&clean).into_iter()
                    .filter(|v| {
                        if !analyzer.has_word(v) { return false; }
                        let v_pos = {
                            let mut pos = std::collections::HashSet::new();
                            if let Some(readings) = analyzer.dict_lookup(v) {
                                for r in &readings { pos.insert(r.pos.to_string()); }
                            }
                            pos
                        };
                        let shared = orig_pos.intersection(&v_pos).count() > 0;
                        if !shared {
                            log!("  consonant skip '{}' → '{}' (no shared POS: {:?} vs {:?})", clean, v, orig_pos, v_pos);
                        }
                        shared
                    })
                    .collect()
            } else {
                Vec::new()
            };

            original_found = if !found { analyzer.has_word(word.trim()) } else { false };
        } // analyzer borrow dropped

        // Phase 2: BERT scoring via worker (async) + writing errors
        if found {
            // kt/gt confusion — send to BERT worker for sentence scoring
            if let Some(ref alt) = kt_gt_valid_alt {
                let mut all_variants = vec![alt.clone()];
                // Merge consonant alts if any
                for a in &consonant_alts {
                    if !all_variants.contains(a) {
                        all_variants.push(a.clone());
                    }
                }
                self.send_consonant_bert(
                    &clean,
                    all_variants,
                    sentence_ctx,
                    paragraph_id,
                    doc_offset,
                );
            } else if !consonant_alts.is_empty() {
                // Consonant confusion only (no kt/gt)
                self.send_consonant_bert(
                    &clean,
                    consonant_alts.clone(),
                    sentence_ctx,
                    paragraph_id,
                    doc_offset,
                );
            }

            return;
        }

        if original_found {
            return;
        }

        // Word not found — unified suggestion pipeline
        // Dedup: skip if this word already has a spelling error in this
        // paragraph OR at the same sentence/document offset. The offset
        // fallback catches Word paragraph-id churn after refocus/save without
        // collapsing copied identical sentences that live elsewhere in the
        // document.
        if self.writing_errors.iter().any(|e| {
            matches!(e.category, ErrorCategory::Spelling)
                && e.word.to_lowercase() == clean
                && !e.ignored
                && same_sentence_occurrence(
                    &e.paragraph_id, &e.sentence_context, e.doc_offset,
                    paragraph_id, sentence_ctx, doc_offset,
                )
        }) {
            return;
        }

        // BERT must be available — no fallback without it
        // Don't set last_spell_checked_word so we retry when BERT loads
        if !self.bert_ready {
            self.last_spell_checked_word.clear();
            return;
        }

        let suggestions = self.find_spelling_suggestions(&clean, sentence_ctx);
        // Fix up doc_offset on any pending BERT re-ranking request
        if let Some(pending) = self.pending_spelling_bert.last_mut() {
            if pending.error_doc_offset == 0 {
                pending.error_doc_offset = doc_offset;
            }
        }
        let best = suggestions.first().map(|(w, _)| w.clone()).unwrap_or_default();
        let rule = "stavefeil_bert";

        // Show best orthographic suggestion immediately; BERT will re-rank and update later.
        let has_pending_bert = self.pending_spelling_bert.last()
            .map(|p| p.error_idx_word == clean.to_lowercase())
            .unwrap_or(false);
        let shown_suggestion = apply_original_initial_case(&best, original_word);
        if !shown_suggestion.is_empty()
            && !spelling_correction_changes_word(original_word, &shown_suggestion)
        {
            log!("Spelling: suppressing no-op correction '{}'", original_word);
            return;
        }

        // Dedup: don't add a second spelling error for the same word in the
        // same paragraph OR at the same sentence/document offset. Mirrors the
        // grammar response guard: paragraph-id churn should dedupe, copied
        // identical sentences at different offsets should remain visible.
        let already_exists = self.writing_errors.iter().any(|e| {
            matches!(e.category, ErrorCategory::Spelling)
                && e.word.to_lowercase() == clean.to_lowercase()
                && !e.ignored
                && same_sentence_occurrence(
                    &e.paragraph_id, &e.sentence_context, e.doc_offset,
                    paragraph_id, sentence_ctx, doc_offset,
                )
        });
        if already_exists {
            log!("Spelling dedup: '{}' already in para={} (same occurrence), skipping push", clean, trunc(paragraph_id, 12));
            return;
        }

        self.writing_errors.push(WritingError {
            category: ErrorCategory::Spelling,
            word: original_word.to_string(),
            suggestion: shown_suggestion,
            explanation: self.language.ui_word_not_in_dict(&clean),
            rule_name: rule.to_string(),
            sentence_context: sentence_ctx.to_string(),
            doc_offset,
            position: 0,
            ignored: false,
            word_doc_start: 0, word_doc_end: 0, underlined: false, pinned: false, paragraph_id: paragraph_id.to_string(), error_word: String::new(), top_candidates: vec![],
        });
        if !best.is_empty() {
            log!("Spelling: '{}' → '{}' (unified pipeline, bert_pending={})", clean, best, has_pending_bert);
        } else {
            log!("Spelling: '{}' not found, no valid suggestion", clean);
        }
    }

    /// Validate pending consonant confusion candidates with grammar checker + word frequency.
    /// Promotes to writing_errors if:
    /// 1. The variant sentence has fewer grammar errors (variant fixes something), OR
    /// 2. Grammar is equal for both BUT the variant is much more frequent (≥10x in wordfreq)
    ///    — catches rare/dialectal forms like "spile" when "spille" is the standard form.
    fn validate_consonant_checks(&mut self) {
        if self.pending_consonant_checks.is_empty() {
            return;
        }
        let pending = std::mem::take(&mut self.pending_consonant_checks);
        // checker has been moved to grammar actor; consonant validation
        // that requires check_sentence is skipped. Accept all BERT-preferred candidates.
        let budget_start = std::time::Instant::now();
        let mut deferred: Vec<WritingError> = Vec::new();
        for mut candidate in pending {
            // Time budget: defer remaining candidates to next frame
            if budget_start.elapsed().as_millis() > 15 {
                deferred.push(candidate);
                continue;
            }
            // Already flagged for this sentence occurrence?
            if self.writing_errors.iter().any(|e| e.sentence_context == candidate.sentence_context && e.doc_offset == candidate.doc_offset && !e.ignored) {
                continue;
            }
            // Extract orig_word and variant_word from rule_name "consonant_confusion:spile:spille"
            let parts: Vec<&str> = candidate.rule_name.splitn(3, ':').collect();
            let (orig_word, variant_word) = if parts.len() == 3 {
                (parts[1].to_string(), parts[2].to_string())
            } else {
                continue;
            };

            // Grammar check skipped (checker moved to actor). Accept BERT-preferred candidates.
            log!("consonant validate (no grammar): '{}' → '{}'", orig_word, variant_word);

            // Clean up rule_name for display
            candidate.rule_name = "consonant_confusion".to_string();

            // BERT already decided the variant is better — accept it
            log!("consonant confirmed: '{}' → '{}' (BERT preferred)", orig_word, variant_word);
            self.writing_errors.push(candidate);
        }
        // Re-queue deferred candidates for next frame
        if !deferred.is_empty() {
            self.pending_consonant_checks.extend(deferred);
        }
    }

    /// Send consonant confusion check to BERT worker for async sentence scoring.
    fn send_consonant_bert(
        &mut self,
        word: &str,
        variants: Vec<String>,
        sentence_ctx: &str,
        paragraph_id: &str,
        doc_offset: usize,
    ) {
        if !self.bert_ready { return; }
        // A sentence may have several independently actionable spelling errors.
        // Only suppress this exact word occurrence, not every error in the sentence.
        if self.writing_errors.iter().any(|e| {
            matches!(e.category, ErrorCategory::Spelling)
                && e.word.eq_ignore_ascii_case(word)
                && !e.ignored
                && same_sentence_occurrence(
                    &e.paragraph_id, &e.sentence_context, e.doc_offset,
                    paragraph_id, sentence_ctx, doc_offset,
                )
        }) {
            return;
        }
        let worker = match &mut self.bert_worker {
            Some(w) => w,
            None => return,
        };
        // Extract context_before/context_after around the word
        let word_lower = word.to_lowercase();
        let sentence_lower = sentence_ctx.to_lowercase();
        let word_pos = sentence_lower.find(&word_lower);
        let (context_before, context_after) = if let Some(pos) = word_pos {
            (sentence_ctx[..pos].trim_end().to_string(), sentence_ctx[pos + word_lower.len()..].trim_start().to_string())
        } else {
            (sentence_ctx.to_string(), String::new())
        };
        // Include original word + variants as candidates
        let mut candidates = vec![word.to_string()];
        candidates.extend(variants.iter().cloned());
        log!("consonant BERT send: '{}' variants={:?}", word, variants);
        // If the user is at a word boundary (pressed space or end-of-sentence),
        // context_after is empty/whitespace — which breaks score_and_rerank's
        // word-position extraction (find("") returns Some(0) → word_lower = "").
        // Append a sentinel "." to BOTH context_after AND sentence so the word
        // extraction inside the scorer hits the else branch and correctly strips
        // the trailing punctuation to recover the misspelled word.
        let (context_after, sentence) = if context_after.trim().is_empty() {
            (".".to_string(), format!("{}.", sentence_ctx))
        } else {
            (context_after, sentence_ctx.to_string())
        };
        let request_id = worker.send(|id| bert_worker::BertRequest::SpellingScore { id, context_before, context_after, candidates, sentence });
        self.pending_consonant_bert.push(PendingConsonantBert {
            request_id,
            word: word.to_string(),
            variants,
            sentence_ctx: sentence_ctx.to_string(),
            doc_offset,
            paragraph_id: paragraph_id.to_string(),
            route_key: self.manager.active_route_key.clone(),
        });
    }

    /// Poll BERT worker for all response types and handle them.
    fn poll_bert_responses(&mut self, ctx: &egui::Context) {
        // Previously this block early-returned + drained BERT responses
        // whenever `suppress_errors` was true (i.e. browser foreground),
        // which is a leftover from the May-13 Word-only lockdown — before
        // the browser-bridge feature existed.  Now the browser bridge
        // dispatches its own BERT completion + spelling requests from
        // browser text, and unconditionally throwing away every response
        // meant `self.completions` stayed empty in browser → the bulb
        // panel never populated. Reported 2026-05-19: "suggestions (bulb
        // feature) still does not show for browser" — comparing SS 2
        // (Word with prefix "th" showing the/that/this/they/their) to
        // SS 3 (browser with prefix "doi" showing nothing).
        //
        // Per-app stale-state isolation is now handled by the cross-app
        // clear (commits 429a200 + b0a2fd8) which wipes writing_errors,
        // last_doc_text, etc. on every cross-pid writing-surface
        // transition.  Discarding live BERT responses on top of that is
        // not needed — and breaks the browser completion path.
        // Collect all available responses first (avoids borrow conflicts)
        let mut responses: Vec<bert_worker::BertResponse> = Vec::new();
        if let Some(worker) = &mut self.bert_worker {
            while let Some(resp) = worker.try_recv() {
                responses.push(resp);
            }
        }

        // Only keep the LAST Completion response — discard older ones
        let mut last_completion: Option<(
            String,
            Vec<Completion>,
            Vec<Completion>,
            bert_worker::CompletionStage,
            bert_worker::CompletionTimings,
        )> = None;
        let mut other_responses = Vec::new();
        for resp in responses {
            match resp {
                bert_worker::BertResponse::Completion { id: _, cache_key, left, right, stage, timings } => {
                    last_completion = Some((cache_key, left, right, stage, timings)); // overwrite — keep latest
                }
                other => other_responses.push(other),
            }
        }
        // Process the one completion result
        if let Some((cache_key, left, right, stage, timings)) = last_completion {
            {
                    let stage_label = match stage {
                        bert_worker::CompletionStage::Preview => "preview",
                        bert_worker::CompletionStage::Final => "final",
                    };
                    log!("BERT completion {} received: {} left [{}] | {} right [{}] (round-trip: {}ms; worker left={}ms right={}ms dict={}ms grammar={}ms total={}ms)",
                        stage_label,
                        left.len(), left.iter().take(10).map(|c| format!("{}({:.1})", c.word, c.score)).collect::<Vec<_>>().join(", "),
                        right.len(), right.iter().take(10).map(|c| format!("{}({:.1})", c.word, c.score)).collect::<Vec<_>>().join(", "),
                        self.last_completion_dispatch.elapsed().as_millis(),
                        timings.left_ms,
                        timings.right_ms,
                        timings.dict_ms,
                        timings.grammar_ms,
                        timings.total_ms);
                    // Preview completions are dictionary-filtered; final completions also pass grammar filtering.
                    // Apply document-frequency and user-dict boosting, then re-sort
                    {
                        self.rebuild_doc_word_counts();
                        // Capitalize all completions if after period or user typed uppercase
                        let capitalize = self.context.sentence.trim().is_empty()
                            || self.context.word.chars().next().map_or(false, |c| c.is_uppercase());
                        let mut left_boosted: Vec<_> = left;
                        for c in &mut left_boosted {
                            c.score *= compute_boost(&c.word, &self.doc_word_counts,
                                self.user_dict.as_ref(), self.wordfreq.as_deref(), &*self.language);
                            if capitalize && c.word.chars().next().map_or(false, |ch| ch.is_lowercase()) {
                                let mut chars = c.word.chars();
                                c.word = chars.next().unwrap().to_uppercase().to_string() + chars.as_str();
                            }
                        }
                        left_boosted.sort_by(|a, b| b.score.partial_cmp(&a.score).unwrap_or(std::cmp::Ordering::Equal));
                        self.completions = left_boosted.into_iter().take(5).collect();

                        if stage == bert_worker::CompletionStage::Final {
                            let mut right_boosted: Vec<_> = right;
                            for c in &mut right_boosted {
                                c.score *= compute_boost(&c.word, &self.doc_word_counts,
                                    self.user_dict.as_ref(), self.wordfreq.as_deref(), &*self.language);
                            }
                            right_boosted.sort_by(|a, b| b.score.partial_cmp(&a.score).unwrap_or(std::cmp::Ordering::Equal));
                            self.open_completions = right_boosted.into_iter().take(5).collect();
                        }

                        // Inject document words and user dict words matching the prefix
                        let prefix = extract_prefix(&self.context.word).to_lowercase();
                        if prefix.len() >= 1 {
                            let existing: std::collections::HashSet<String> = self.completions.iter()
                                .map(|c| c.word.to_lowercase()).collect();

                            // Words already typed in the active sentence before the
                            // cursor. Re-suggesting one of these is almost never what
                            // the user wants — "…liker å spille fotball om s" used to
                            // put "spille" (from this very sentence) above BERT's
                            // contextually perfect "sommeren". Doc/user-dict injection
                            // exists for re-typing names and domain terms from OTHER
                            // parts of the document, so same-sentence words are out.
                            let sentence_words: std::collections::HashSet<String> =
                                self.context.sentence.to_lowercase()
                                    .split(|c: char| !c.is_alphanumeric() && c != '-')
                                    .filter(|w| !w.is_empty())
                                    .map(|w| w.to_string())
                                    .collect();

                            // Inject document words (sorted by count, highest first)
                            log!("Doc inject: prefix='{}' doc_word_counts={} entries, matches: {:?}",
                                prefix, self.doc_word_counts.len(),
                                self.doc_word_counts.iter()
                                    .filter(|(w, _)| w.starts_with(&prefix))
                                    .take(5).collect::<Vec<_>>());
                            let mut doc_matches: Vec<(&String, &u16)> = self.doc_word_counts.iter()
                                .filter(|(w, count)| **count >= 1 && w.starts_with(&prefix) && w.len() > prefix.len()
                                    && !existing.contains(w.as_str())
                                    && !sentence_words.contains(w.as_str()))
                                .collect();
                            doc_matches.sort_by(|a, b| b.1.cmp(a.1));
                            let after_period = self.context.sentence.trim().is_empty()
                                || self.context.word.chars().next().map_or(false, |c| c.is_uppercase());
                            // Doc words supplement BERT's ranking, they don't override
                            // it: insert BELOW BERT's top-2 so a strong contextual pick
                            // keeps the first slots, while doc words stay visible when
                            // the BERT list is sparse (names like "Trussel" give 0-1
                            // BERT candidates, so doc words still land on top there).
                            // The old insert(0) with a fabricated 50+count score put
                            // any prefix-matching doc word above everything.
                            let mut insert_at = self.completions.len().min(2);
                            for (dw, count) in doc_matches.into_iter().take(3) {
                                // Restore original casing from paragraph_texts
                                let mut word = self.paragraph_texts.values()
                                    .flat_map(|t| t.split(|c: char| !c.is_alphanumeric() && c != '-'))
                                    .find(|w| w.to_lowercase() == *dw)
                                    .unwrap_or(dw.as_str())
                                    .to_string();
                                // After period or if user typed uppercase: capitalize
                                if after_period && word.chars().next().map_or(false, |c| c.is_lowercase()) {
                                    let mut chars = word.chars();
                                    word = chars.next().unwrap().to_uppercase().to_string() + chars.as_str();
                                }
                                self.completions.insert(insert_at, nostos_cognio::complete::Completion {
                                    word, score: 50.0 + *count as f32, elapsed_ms: 0.0,
                                });
                                insert_at += 1;
                            }

                            // Inject user dict words — personal words the user added
                            // explicitly, so they keep top placement, but the
                            // same-sentence guard applies to them too.
                            if let Some(ud) = &self.user_dict {
                                let existing: std::collections::HashSet<String> = self.completions.iter()
                                    .map(|c| c.word.to_lowercase()).collect();
                                for uw in ud.list_words() {
                                    if uw.starts_with(&prefix) && uw.len() > prefix.len()
                                        && !existing.contains(&uw)
                                        && !sentence_words.contains(&uw) {
                                        self.completions.insert(0, nostos_cognio::complete::Completion {
                                            word: uw, score: 100.0, elapsed_ms: 0.0,
                                        });
                                    }
                                }
                            }
                            self.completions.truncate(5);
                        }
                    }
                self.last_completed_prefix = cache_key;
            }
        }
        // Process non-completion responses
        let mut spelling_pushed = false;
        for resp in other_responses {
            match resp {
                bert_worker::BertResponse::Completion { .. } => unreachable!(),
                bert_worker::BertResponse::SpellingScore { id, scored_candidates } => {
                    if let Some(idx) = self.pending_spelling_bert.iter().position(|p| p.request_id == id) {
                        let pending = self.pending_spelling_bert.remove(idx);
                        if !async_response_matches_active_route(
                            &self.manager.active_route_key,
                            &pending.route_key,
                        ) {
                            // Do not decrement the sentence-cache pending
                            // counter. Settling here marked a half-finished
                            // verdict replayable after a context switch, so
                            // returning to Notepad restored only the words
                            // whose BERT jobs had already completed.
                            log!(
                                "Stale spelling BERT response discarded: route response='{}' active='{}' word='{}'",
                                pending.route_key,
                                self.manager.active_route_key,
                                pending.error_idx_word,
                            );
                            continue;
                        }
                        let elapsed_ms = pending.queued_at.elapsed().as_millis();
                        if crate::logging::debug_logging_enabled() && elapsed_ms >= 500 {
                            debug_log!(
                                "BERT perf: spelling response id={} word='{}' end_to_end_ms={} pending_after={}",
                                id,
                                pending.error_idx_word,
                                elapsed_ms,
                                self.pending_spelling_bert.len()
                            );
                        }
                        let had_deferred = pending.deferred_push.is_some();
                        self.handle_spelling_bert_response(pending, &scored_candidates);
                        // A deferred push creates a brand-new WritingError that
                        // needs its doc-range computed and the underline applied
                        // in Word. Without this, sync_error_underlines only runs
                        // on paragraph clears and the new underline never paints.
                        if had_deferred {
                            spelling_pushed = true;
                        }
                    } else if let Some(idx) = self.pending_grammar_bert.iter().position(|p| p.request_id == id) {
                        let pending = self.pending_grammar_bert.remove(idx);
                        if !async_response_matches_active_route(
                            &self.manager.active_route_key,
                            &pending.route_key,
                        ) {
                            log!(
                                "Stale grammar BERT response discarded: route response='{}' active='{}'",
                                pending.route_key,
                                self.manager.active_route_key,
                            );
                            continue;
                        }
                        self.handle_grammar_bert_response(pending, &scored_candidates);
                    } else if let Some(idx) = self.pending_consonant_bert.iter().position(|p| p.request_id == id) {
                        let pending = self.pending_consonant_bert.remove(idx);
                        if !async_response_matches_active_route(
                            &self.manager.active_route_key,
                            &pending.route_key,
                        ) {
                            log!(
                                "Stale consonant BERT response discarded: route response='{}' active='{}' word='{}'",
                                pending.route_key,
                                self.manager.active_route_key,
                                pending.word,
                            );
                            continue;
                        }
                        if self.handle_consonant_bert_response(pending, &scored_candidates) {
                            spelling_pushed = true;
                        }
                    }
                }

                bert_worker::BertResponse::MlmForward { .. } => {
                    // MLM results currently unused in async flow
                }
            }
        }
        self.release_held_grammar();
        // Intentionally NO periodic repaint here. BERT results either land
        // before the user looks at the popup (the common case) or the next
        // user interaction (hover, click, focus) triggers a render naturally.
        // Unknown words are underlined immediately with an empty suggestion;
        // this sync refreshes Word/Notepad marks after ranking or suppression.
        if spelling_pushed {
            self.sync_error_underlines();
        }
    }

    fn spelling_error_matches_deferred(error: &WritingError, deferred: &DeferredSpellingPush) -> bool {
        matches!(error.category, ErrorCategory::Spelling)
            && error.word.to_lowercase() == deferred.word.to_lowercase()
            && error.position == deferred.position
            && same_sentence_occurrence(
                &error.paragraph_id,
                &error.sentence_context,
                error.doc_offset,
                &deferred.paragraph_id,
                &deferred.sentence,
                deferred.doc_offset,
            )
    }

    fn spelling_word_is_user_suppressed(&self, word: &str) -> bool {
        let lower = word.to_lowercase();
        self.ignored_words.contains(&lower)
            || self.user_dict.as_ref().map_or(false, |ud| ud.has_word(&lower))
    }

    fn deferred_spelling_was_dismissed(&self, deferred: &DeferredSpellingPush) -> bool {
        self.spelling_word_is_user_suppressed(&deferred.word)
            || self.writing_errors.iter().any(|e| {
                e.ignored && Self::spelling_error_matches_deferred(e, deferred)
            })
    }

    fn push_unranked_spelling_error(&mut self, deferred: &DeferredSpellingPush) -> bool {
        let already = self.writing_errors.iter().any(|e| {
            !e.ignored && Self::spelling_error_matches_deferred(e, deferred)
        });
        if already {
            return false;
        }
        self.writing_errors.push(WritingError {
            category: ErrorCategory::Spelling,
            word: deferred.word.clone(),
            suggestion: String::new(),
            explanation: deferred.explanation.clone(),
            rule_name: "stavefeil".to_string(),
            sentence_context: deferred.sentence.clone(),
            doc_offset: deferred.doc_offset,
            position: deferred.position,
            ignored: false,
            word_doc_start: 0,
            word_doc_end: 0,
            underlined: false,
            pinned: false,
            paragraph_id: deferred.paragraph_id.clone(),
            error_word: String::new(),
            top_candidates: Vec::new(),
        });
        true
    }

    fn remove_deferred_spelling_error(&mut self, deferred: &DeferredSpellingPush) {
        let mut to_clear: Vec<(usize, usize, String, String)> = Vec::new();
        self.writing_errors.retain(|e| {
            if e.ignored || !Self::spelling_error_matches_deferred(e, deferred) {
                return true;
            }
            to_clear.push((
                e.word_doc_start,
                e.word_doc_end,
                e.word.clone(),
                e.paragraph_id.clone(),
            ));
            false
        });
        for (start, end, word, paragraph_id) in to_clear {
            if !paragraph_id.is_empty() {
                self.manager.clear_underline_word(&word, &paragraph_id);
            }
            if start < end {
                self.manager.clear_error_underline(start, end);
            }
        }
    }

    /// Mark a deferred spelling request complete without surfacing a result.
    fn settle_spelling_bert_cache_pending(&mut self, pending: &PendingSpellingBert) {
        if let Some(d) = &pending.deferred_push {
            let ck = sentence_cache_key_for_language(self.language.code(), &d.sentence);
            if let Some(e) = self.sentence_cache.entries.get_mut(&ck) {
                e.pending = e.pending.saturating_sub(1);
            }
        }
    }

    /// Handle BERT spelling score response for spelling re-ranking.
    fn handle_spelling_bert_response(&mut self, pending: PendingSpellingBert, scored_candidates: &[(String, f32)]) {
        // The BERT leg for this sentence's word has completed (whatever the
        // outcome) — count down the sentence-cache pending counter so the
        // entry becomes replayable once every queued word has resolved.
        self.settle_spelling_bert_cache_pending(&pending);
        if scored_candidates.is_empty() {
            // Worker couldn't produce any candidate (compound_walker found
            // nothing for gibberish-like input, BERT returned -inf for all,
            // etc.). Still surface the underline — the user benefits from
            // seeing "this is misspelled" even if we have no suggestion.
            // Without this fallback every unknown-but-unsuggestable word
            // (asdffwh, sadffdsa, fasfwwf) silently disappears after the
            // grammar response.
            log!("spelling BERT response: empty scored_candidates — pushing underline without suggestion");
            if let Some(deferred) = &pending.deferred_push {
                if self.is_cross_language_spelling_token(&deferred.word, &deferred.sentence) {
                    log!(
                        "spelling BERT response: suppressing '{}' after cross-language recheck",
                        deferred.word
                    );
                    self.remove_deferred_spelling_error(deferred);
                    return;
                }
                let already = self.writing_errors.iter().any(|e| {
                    e.word.to_lowercase() == deferred.word.to_lowercase()
                        && e.position == deferred.position
                        && same_sentence_occurrence(
                            &e.paragraph_id, &e.sentence_context, e.doc_offset,
                            &deferred.paragraph_id, &deferred.sentence, deferred.doc_offset,
                        )
                });
                // Cache regardless of the display dedup — the entry's pending
                // counter was already decremented for this word.
                self.cache_sentence_spelling(&deferred.sentence.clone(), CachedSentenceError {
                    is_grammar: false,
                    word: deferred.word.clone(),
                    suggestion: String::new(),
                    explanation: deferred.explanation.clone(),
                    rule_name: "stavefeil".to_string(),
                    error_word: String::new(),
                    position: deferred.position,
                    top_candidates: Vec::new(),
                });
                if self.deferred_spelling_was_dismissed(deferred) {
                    log!(
                        "spelling BERT response: keeping user dismissal of '{}'",
                        deferred.word
                    );
                    return;
                }
                if !already {
                    self.writing_errors.push(WritingError {
                        category: ErrorCategory::Spelling,
                        word: deferred.word.clone(),
                        suggestion: String::new(),
                        explanation: deferred.explanation.clone(),
                        rule_name: "stavefeil".to_string(),
                        sentence_context: deferred.sentence.clone(),
                        doc_offset: deferred.doc_offset,
                        position: deferred.position,
                        ignored: false,
                        word_doc_start: 0, word_doc_end: 0, underlined: false, pinned: false,
                        paragraph_id: deferred.paragraph_id.clone(),
                        error_word: String::new(),
                        top_candidates: Vec::new(),
                    });
                    // Underline is applied by `sync_error_underlines` after this
                    // handler returns — see `poll_bert_responses` `spelling_pushed`
                    // gate. We used to call `b.underline_word` directly here AND
                    // then sync_error_underlines ran again via its COM range
                    // fallback. The double-apply made Word's
                    // `mark_error_underline` return `ok=false` on every
                    // subsequent error in the same paragraph (only the first
                    // underline visible). Removed the direct call so sync is
                    // the single source of truth.
                }
            }
            return;
        }
        // SpellingFull already ran the shared orthographic scorer in the worker.
        // Its pending request intentionally has no candidate map, so applying
        // the old 0.5 fallback here erased exact repairs such as åår -> år.
        // Lightweight SpellingScore requests still carry their original ortho
        // scores and keep the existing sqrt(ortho) weighting here.
        let worker_already_applied_ortho = pending.candidates.is_empty();
        let rescored = rescore_spelling_response(
            scored_candidates,
            &pending.candidates,
            |candidate| compute_boost(
                candidate,
                &self.doc_word_counts,
                self.user_dict.as_ref(),
                self.wordfreq.as_deref(),
                &*self.language,
            ),
        );
        for (candidate, final_score) in &rescored {
            debug_log!(
                "  spelling BERT: '{}' source={} final={:.3}",
                candidate,
                if worker_already_applied_ortho { "worker-ortho" } else { "main-ortho" },
                final_score,
            );
        }

        let Some((best, _)) = rescored.first() else { return };

        let capitalize = |raw: &str, _sentence_ctx: &str, word: &str| -> String {
            apply_original_initial_case(raw, word)
        };

        if let Some(deferred) = &pending.deferred_push {
            // Path A: the unknown word was underlined immediately with an
            // empty suggestion. Fill in the BERT-ranked suggestion now, or
            // remove the mark if ranking suppresses the word.
            let suggestion = capitalize(best, &deferred.sentence, &deferred.word);
            if !suggestion.is_empty()
                && !spelling_correction_changes_word(&deferred.word, &suggestion)
            {
                log!(
                    "spelling deferred push: suppressing no-op correction '{}'",
                    deferred.word
                );
                self.remove_deferred_spelling_error(deferred);
                return;
            }
            // Top 5 alternates = next 4 BERT-ranked candidates (excluding the best pick).
            let top5: Vec<String> = rescored.iter().skip(1).take(5)
                .map(|(c, _)| c.clone()).collect();
            if self.is_cross_language_spelling_token(&deferred.word, &deferred.sentence) {
                log!(
                    "spelling deferred push: suppressing '{}' after cross-language recheck",
                    deferred.word
                );
                self.remove_deferred_spelling_error(deferred);
                return;
            }

            // Cache BEFORE the display dedup below: the verdict belongs in
            // this sentence's cache entry even when a matching error is
            // already on screen (pending was decremented above — skipping
            // the append would leave a "complete" entry missing this word).
            self.cache_sentence_spelling(&deferred.sentence.clone(), CachedSentenceError {
                is_grammar: false,
                word: deferred.word.clone(),
                suggestion: suggestion.clone(),
                explanation: deferred.explanation.clone(),
                rule_name: "stavefeil_bert".to_string(),
                error_word: String::new(),
                position: deferred.position,
                top_candidates: top5.clone(),
            });

            if self.deferred_spelling_was_dismissed(deferred) {
                log!(
                    "spelling deferred push: keeping user dismissal of '{}'",
                    deferred.word
                );
                return;
            }

            if let Some(existing) = self.writing_errors.iter_mut().find(|e| {
                !e.ignored && Self::spelling_error_matches_deferred(e, deferred)
            }) {
                existing.suggestion = suggestion.clone();
                existing.explanation = deferred.explanation.clone();
                existing.rule_name = "stavefeil_bert".to_string();
                existing.top_candidates = top5.clone();
                log!("spelling deferred push: '{}' → '{}' (BERT-ranked)", deferred.word, suggestion);
            } else {
                log!("spelling deferred push: '{}' → '{}' (BERT-ranked)", deferred.word, suggestion);
                self.writing_errors.push(WritingError {
                    category: ErrorCategory::Spelling,
                    word: deferred.word.clone(),
                    suggestion,
                    explanation: deferred.explanation.clone(),
                    rule_name: "stavefeil_bert".to_string(),
                    sentence_context: deferred.sentence.clone(),
                    doc_offset: deferred.doc_offset,
                    position: deferred.position,
                    ignored: false,
                    word_doc_start: 0, word_doc_end: 0, underlined: false, pinned: false,
                    paragraph_id: deferred.paragraph_id.clone(),
                    error_word: String::new(),
                    top_candidates: top5,
                });
            }
            // Sync_error_underlines (called from poll_bert_responses after this
            // handler) is the single source for applying underlines in Word.

            // Dispatch async grammar batch to refine the suggestion. We've
            // already pushed the WritingError with BERT's pick — the grammar
            // pass may upgrade it (e.g. "teksta" → "tekst" after "en") via
            // `apply_grammar_filter`. Update lands when grammar_actor responds;
            // until then the user sees BERT's pick. NO worker-thread blocking.
            if let Some(actor) = &self.grammar_actor {
                let bert_ranked: Vec<(String, f32)> = rescored.iter().take(10).cloned().collect();
                let last_start = deferred.sentence.rfind(|c: char| ".!?".contains(c))
                    .map(|i| i + 1).unwrap_or(0);
                let word_pos_in_sentence = deferred.sentence[last_start..]
                    .to_lowercase()
                    .find(&deferred.word.to_lowercase());
                if let Some(_) = word_pos_in_sentence {
                    let (ctx_before, ctx_after) = {
                        let sl = deferred.sentence.to_lowercase();
                        let wl = deferred.word.to_lowercase();
                        match sl.find(&wl) {
                            Some(p) => (sl[..p].trim_end().to_string(),
                                        sl[p + wl.len()..].trim_start().to_string()),
                            None => (sl.clone(), String::new()),
                        }
                    };
                    let test_sentences = spelling_scorer::build_grammar_test_sentences(
                        &bert_ranked, &ctx_before, &ctx_after,
                    );
                    let req_id = actor.send_async_batch(test_sentences);
                    self.pending_spelling_grammar.push(PendingSpellingGrammar {
                        request_id: req_id,
                        word: deferred.word.clone(),
                        paragraph_id: deferred.paragraph_id.clone(),
                        sentence: deferred.sentence.clone(),
                        bert_ranked,
                        route_key: self.manager.active_route_key.clone(),
                    });
                }
            }
            return;
        }

        // Path B: a WritingError already exists (e.g. from check_spelling),
        // just refresh its suggestion to the BERT-best.
        for e in &mut self.writing_errors {
            if matches!(e.category, ErrorCategory::Spelling)
                && e.word.to_lowercase() == pending.error_idx_word
                && !e.ignored
            {
                if e.suggestion != *best {
                    let suggestion = capitalize(best, &e.sentence_context, &e.word);
                    log!("spelling BERT upgrade: '{}' → '{}' (was '{}')", e.word, suggestion, e.suggestion);
                    e.suggestion = suggestion;
                }
                break;
            }
        }
    }

    /// Append a finished spelling verdict to the sentence cache (replayed on
    /// document re-entry instead of re-running SWI + BERT). Replaces any
    /// previous entry for the same word so re-checks upgrade in place.
    fn cache_sentence_spelling(&mut self, sentence: &str, err: CachedSentenceError) {
        let key = sentence_cache_key_for_language(self.language.code(), sentence);
        if self.sentence_cache.entries.len() >= SENTENCE_CACHE_CAP
            && !self.sentence_cache.entries.contains_key(&key)
        {
            return;
        }
        let e = self.sentence_cache.entries.entry(key).or_default();
        let no_op_spelling = !err.is_grammar
            && !err.suggestion.trim().is_empty()
            && !spelling_correction_changes_word(&err.word, &err.suggestion);
        e.errors.retain(|x| {
            !(x.is_grammar == err.is_grammar
                && x.position == err.position
                && x.word.eq_ignore_ascii_case(&err.word))
        });
        if !no_op_spelling {
            e.errors.push(err);
        }
        save_sentence_cache(&self.sentence_cache);
    }

    /// Apply grammar-filter refinement to a previously-pushed spelling
    /// WritingError. The original WritingError was created with the
    /// raw BERT pick so the underline is visible immediately. Grammar
    /// substitution / penalisation may upgrade it (e.g. "teksta" → "tekst"
    /// after the article "en"). Update the existing WritingError in place;
    /// don't push a new one or change the underline position.
    fn apply_grammar_refinement(
        &mut self,
        pending: PendingSpellingGrammar,
        grammar_results: Vec<Vec<nostos_cognio::grammar::types::GrammarError>>,
    ) {
        let filtered = spelling_scorer::apply_grammar_filter(&pending.bert_ranked, &grammar_results);
        let Some((best_after, _)) = filtered.first() else { return; };
        let word_lower = pending.word.to_lowercase();
        let suggestion = apply_original_initial_case(best_after, &pending.word);
        if !suggestion.is_empty()
            && !spelling_correction_changes_word(&pending.word, &suggestion)
        {
            let ck = sentence_cache_key_for_language(self.language.code(), &pending.sentence);
            if let Some(entry) = self.sentence_cache.entries.get_mut(&ck) {
                entry.errors.retain(|ce| {
                    ce.is_grammar || !ce.word.eq_ignore_ascii_case(&pending.word)
                });
                save_sentence_cache(&self.sentence_cache);
            }
            self.writing_errors.retain(|e| {
                !(matches!(e.category, ErrorCategory::Spelling)
                    && e.word.eq_ignore_ascii_case(&pending.word)
                    && e.paragraph_id == pending.paragraph_id
                    && e.sentence_context == pending.sentence)
            });
            log!(
                "grammar refinement: removed no-op spelling correction '{}'",
                pending.word
            );
            return;
        }
        // Mirror the upgrade into the sentence cache so replays get the
        // grammar-refined suggestion, not the raw BERT pick.
        {
            let ck = sentence_cache_key_for_language(self.language.code(), &pending.sentence);
            if let Some(entry) = self.sentence_cache.entries.get_mut(&ck) {
                for ce in &mut entry.errors {
                    if !ce.is_grammar && ce.word.to_lowercase() == word_lower {
                        ce.suggestion = suggestion.clone();
                    }
                }
                save_sentence_cache(&self.sentence_cache);
            }
        }
        for e in &mut self.writing_errors {
            if !matches!(e.category, ErrorCategory::Spelling) { continue; }
            if e.word.to_lowercase() != word_lower { continue; }
            if e.paragraph_id != pending.paragraph_id { continue; }
            if e.ignored { continue; }
            if e.suggestion != suggestion {
                log!("grammar refinement upgrade: '{}' → '{}' (was '{}')",
                    e.word, suggestion, e.suggestion);
                e.suggestion = suggestion;
            }
            return;
        }
    }

    /// Handle BERT spelling score response for grammar correction ranking.
    fn handle_grammar_bert_response(&mut self, pending: PendingGrammarBert, scored_candidates: &[(String, f32)]) {
        if scored_candidates.is_empty() { return; }
        // scored_candidates is sorted best-first; find the best that matches our candidates
        // Map scored candidate back to the full (sentence, explanation, rule_name) tuple
        let candidate_map: std::collections::HashMap<&str, &(String, String, String)> = pending.candidates.iter()
            .map(|c| (c.0.as_str(), c))
            .collect();
        // The best scored candidate that matches one of our grammar candidates
        let best = scored_candidates.iter()
            .find_map(|(candidate, score)| {
                candidate_map.get(candidate.as_str()).map(|c| (c, *score))
            });
        if let Some(((best_sentence, best_expl, best_rule), best_score)) = best {
            log!("grammar BERT: best='{}' (score={:.3})", best_sentence, best_score);

            // Update matching grammar error
            for e in &mut self.writing_errors {
                if matches!(e.category, ErrorCategory::Grammar)
                    && e.sentence_context == pending.sentence_context
                    && !e.ignored
                {
                    e.suggestion = best_sentence.clone();
                    e.explanation = best_expl.clone();
                    e.rule_name = best_rule.clone();
                    break;
                }
            }
        }
    }

    /// Handle BERT spelling score response for consonant confusion.
    fn handle_consonant_bert_response(&mut self, pending: PendingConsonantBert, scored_candidates: &[(String, f32)]) -> bool {
        if scored_candidates.is_empty() { return false; }
        if self.is_recent_spell_replacement_output(
            &pending.route_key,
            &pending.word,
            &pending.paragraph_id,
            pending.doc_offset,
        ) {
            log!(
                "Skipping known-word variant for Spell replacement echo: '{}' route='{}' para='{}' offset={}",
                pending.word,
                pending.route_key,
                trunc(&pending.paragraph_id, 10),
                pending.doc_offset,
            );
            return false;
        }
        // scored_candidates is sorted best-first; first entry with the original word is the orig score
        let orig_score = scored_candidates.iter()
            .find(|(c, _)| c == &pending.word)
            .map(|(_, s)| *s)
            .unwrap_or(f32::NEG_INFINITY);
        // Find best variant (not the original word)
        let best_alt = scored_candidates.iter()
            .find(|(c, _)| c != &pending.word && pending.variants.contains(c));
        for (candidate, score) in scored_candidates {
            debug_log!("consonant BERT: '{}' orig={:.2}, '{}' score={:.2}", pending.word, orig_score, candidate, score);
        }
        if let Some((best, s_best)) = best_alt {
            if *s_best > orig_score {
                let best = best.clone();
                let suggestion = apply_original_initial_case(&best, &pending.word);
                if !spelling_correction_changes_word(&pending.word, &suggestion) {
                    return false;
                }
                if self.spelling_word_is_user_suppressed(&pending.word) {
                    return false;
                }
                let already = self.writing_errors.iter().any(|e| {
                    matches!(e.category, ErrorCategory::Spelling)
                        && e.word.eq_ignore_ascii_case(&pending.word)
                        && !e.ignored
                        && same_sentence_occurrence(
                            &e.paragraph_id, &e.sentence_context, e.doc_offset,
                            &pending.paragraph_id, &pending.sentence_ctx, pending.doc_offset,
                        )
                });
                if already {
                    return false;
                }
                let top_candidates: Vec<String> = scored_candidates.iter()
                    .filter(|(candidate, _)| candidate != &pending.word && candidate != &best)
                    .take(5)
                    .map(|(candidate, _)| candidate.clone())
                    .collect();
                let explanation = format!(
                    "«{}» → «{}» (enkel/dobbel konsonant)",
                    pending.word, best
                );
                self.cache_sentence_spelling(&pending.sentence_ctx, CachedSentenceError {
                    is_grammar: false,
                    word: pending.word.clone(),
                    suggestion: suggestion.clone(),
                    explanation: explanation.clone(),
                    rule_name: "stavefeil_variant_bert".to_string(),
                    error_word: String::new(),
                    position: 0,
                    top_candidates: top_candidates.clone(),
                });
                log!("known-word spelling variant: '{}' → '{}' (BERT-ranked)", pending.word, suggestion);
                self.writing_errors.push(WritingError {
                    category: ErrorCategory::Spelling,
                    word: pending.word,
                    suggestion,
                    explanation,
                    rule_name: "stavefeil_variant_bert".to_string(),
                    sentence_context: pending.sentence_ctx,
                    doc_offset: pending.doc_offset,
                    position: 0,
                    ignored: false,
                    word_doc_start: 0, word_doc_end: 0, underlined: false, pinned: false,
                    paragraph_id: pending.paragraph_id,
                    error_word: String::new(),
                    top_candidates,
                });
                return true;
            }
        }
        false
    }

    /// Re-run unified suggestion pipeline for spelling errors that were created before
    /// BERT was available. Once BERT loads, this upgrades ortho-only suggestions to BERT-ranked ones.
    fn upgrade_spelling_suggestions(&mut self) {
        if !self.bert_ready { return; }

        // Skip upgrade — find_spelling_suggestions is too slow for main thread.
        // Grammar actor already provides suggestions; BERT re-ranking happens async.
        return;
        #[allow(unreachable_code)]
        let to_upgrade: Vec<(usize, String, String)> = self.writing_errors.iter().enumerate()
            .filter(|(_, e)| {
                matches!(e.category, ErrorCategory::Spelling)
                    && !e.ignored
                    && e.rule_name == "stavefeil" // not yet BERT-ranked
                    && !e.sentence_context.is_empty()
            })
            .map(|(i, e)| (i, e.word.clone(), e.sentence_context.clone()))
            .collect();

        // Process only 1 upgrade per frame to keep GUI responsive
        if let Some((idx, word, sentence_ctx)) = to_upgrade.into_iter().next() {
            // For long words with an existing suggestion that's close (edit distance ≤ 2),
            // keep it — BERT can't score multi-token compound words properly
            let original = &self.writing_errors[idx].suggestion;
            if word.len() >= 10 && !original.is_empty() && original.len() >= 8 {
                let dist = spelling_scorer::levenshtein_distance(&word.to_lowercase(), &original.to_lowercase());
                if dist <= 2 {
                    self.writing_errors[idx].rule_name = "stavefeil_bert".to_string();
                    return;
                }
            }
            let suggestions = self.find_spelling_suggestions(&word, &sentence_ctx);
            if let Some((best, score)) = suggestions.first() {
                if !best.is_empty() {
                    let suggestion = apply_original_initial_case(best, &word);
                    log!("Spelling upgrade: '{}' → '{}' score={:.2}", word, suggestion, score);
                    self.writing_errors[idx].suggestion = suggestion;
                }
            }
            self.writing_errors[idx].rule_name = "stavefeil_bert".to_string();
        }
    }

    /// UNIFIED spelling suggestion pipeline. ALL spelling suggestions go through this function.
    /// 1. Generate candidates from ALL sources (fuzzy, prefix, truncated fuzzy, compound, split, wordfreq)
    /// 2. Filter: must be real dictionary word AND produce valid grammar in context
    /// 3. Rank survivors by BERT (or ortho-only if BERT unavailable)
    /// 4. Walk up to 50 candidates for grammar checking
    /// 5. Fallback: BERT MLM predictions filtered by ortho similarity to misspelled word
    fn find_spelling_suggestions(&mut self, word: &str, sentence_ctx: &str) -> Vec<(String, f32)> {
        if Self::is_code_like_spelling_token(word) {
            return Vec::new();
        }

        let word_lower = word.to_lowercase();

        // ── Phase 1+2+4: Candidate generation + ortho + dict filter ──
        //
        // ALL candidate generation and ortho scoring is done by the shared
        // pipeline in spelling_scorer.rs. Do NOT inline candidate sources
        // here — see the file-level docstring of spelling_scorer.rs and
        // `feedback_spelling_pipeline_duplicated.md`. Duplicating sources
        // here split GUI behaviour from `test_spelling.rs` and shipped
        // unfixed bugs in v0.1.42.
        //
        // Language dispatch (BM/NN → compound walker only, others → plain
        // fuzzy) lives inside the pipeline behind `lang.uses_compound_lookup()`.
        let analyzer = match &self.analyzer {
            Some(a) => a,
            None => return Vec::new(),
        };
        let user_dict_words: Vec<String> = self.user_dict.as_ref()
            .map(|ud| ud.list_words()).unwrap_or_default();
        let mut passing = spelling_scorer::find_candidates_pipeline(
            analyzer,
            self.compound_fst.as_deref(),
            self.wordfreq.as_deref(),
            &user_dict_words,
            &self.doc_word_counts,
            &word_lower,
            sentence_ctx,
            &*self.language,
        );
        log!("find_spelling_suggestions: {} candidates from shared pipeline for '{}'",
             passing.len(), word_lower);

        // Fire MLM forward to the BERT worker — its result lands async via
        // `poll_bert_responses` and is used as a fallback if Phase 4b leaves
        // us with nothing usable.
        if let Some(worker) = &mut self.bert_worker {
            let masked_context = if let Some(pos) = sentence_ctx.to_lowercase().find(&word_lower) {
                let before = &sentence_ctx[..pos];
                let after = &sentence_ctx[pos + word_lower.len()..];
                format!("{} {}{}", before.trim_end(), self.mask_token, after)
            } else {
                format!("{} {}", sentence_ctx, self.mask_token)
            };
            let _mlm_id = worker.send(|id| bert_worker::BertRequest::MlmForward {
                id, masked_text: masked_context, top_k: 100,
            });
        }

        // ── Phase 4b: Grammar filter via actor batch ──
        if let Some(actor) = &self.grammar_actor {
            if !passing.is_empty() {
                let test_sentences: Vec<String> = passing
                    .iter()
                    .map(|(c, _)| replace_word_at_position(sentence_ctx, word, c))
                    .collect();
                let errs_per = actor.check_sentences_batch(&test_sentences);
                let before = passing.len();
                passing = passing
                    .into_iter()
                    .zip(errs_per.into_iter())
                    .filter(|((cand, _), errs)| {
                        let cand_lower = cand.to_lowercase();
                        !errs.iter().any(|e| e.word.to_lowercase() == cand_lower)
                    })
                    .map(|((c, s), _)| (c, s))
                    .collect();
                log!(
                    "find_spelling_suggestions: grammar batch filter {} -> {} for '{}'",
                    before, passing.len(), word_lower
                );
            }
        }

        // ── Phase 6: Send async BERT sentence re-ranking ──
        if passing.len() > 1 {
            if let Some(worker) = &mut self.bert_worker {
                let sentence_lower = sentence_ctx.to_lowercase();
                let word_pos = sentence_lower.find(&word_lower);
                let (context_before, context_after) = if let Some(pos) = word_pos {
                    (sentence_lower[..pos].trim_end().to_string(),
                     sentence_lower[pos + word_lower.len()..].trim_start().to_string())
                } else {
                    (sentence_lower.clone(), String::new())
                };
                let candidates: Vec<String> = passing.iter().take(30).map(|(c, _)| c.clone()).collect();
                let (context_after, sentence) = if context_after.trim().is_empty() {
                    (".".to_string(), format!("{}.", sentence_ctx))
                } else {
                    (context_after, sentence_ctx.to_string())
                };
                let request_id = worker.send(|id| bert_worker::BertRequest::SpellingScore {
                    id, context_before, context_after, candidates, sentence,
                });
                self.pending_spelling_bert.push(PendingSpellingBert {
                    request_id,
                    queued_at: Instant::now(),
                    error_idx_word: word_lower.clone(),
                    error_doc_offset: 0,
                    candidates: passing.iter().take(30).cloned().collect(),
                    route_key: self.manager.active_route_key.clone(),
                    deferred_push: None,
                });
                log!("  sent {} candidates for BERT spelling score (id={})",
                     passing.len().min(30), request_id);
            }
        }

        log!("find_spelling_suggestions: {} grammar-valid for '{}'", passing.len(), word_lower);
        return passing;
    }


    fn is_code_like_spelling_token(word: &str) -> bool {
        let char_count = word.chars().count();
        if char_count > 28 {
            return true;
        }

        if word.contains('\\')
            || word.contains('/')
            || word.contains(':')
            || word.contains('_')
            || word.contains('`')
            || word.contains('@')
        {
            return true;
        }

        let non_word_punct = word
            .chars()
            .filter(|c| !c.is_alphabetic() && *c != '\'' && *c != '’' && *c != '-')
            .count();
        if non_word_punct > 0 && char_count > 8 {
            return true;
        }

        word.chars().any(|c| c.is_ascii_digit()) && char_count > 6
    }

    /// Generate candidate corrections for a sentence with grammar errors,
    /// score each with BERT, and return the top candidates (up to 3).
    fn best_sentence_corrections(&mut self, sentence: &str, errors: &[GrammarError]) -> Vec<(String, String, String, f32)> {
        let mut candidates: Vec<(String, String, String)> = Vec::new(); // (corrected_sentence, explanation, rule_name)

        // 1. Apply each individual grammar suggestion
        //    If suggestion contains '|' (multiple alternatives), try each one separately
        //    Also generate single/double consonant variants (common dyslexia error)
        for e in errors {
            if !e.suggestion.is_empty() {
                let alternatives: Vec<&str> = e.suggestion.split('|').collect();
                for alt in &alternatives {
                    let fixed = replace_word_at_position(sentence, &e.word, alt);
                    let expl = format!("«{}» -> «{}»: {}", e.word, alt, e.explanation);
                    candidates.push((fixed, expl, e.rule_name.clone()));

                    // Try double/single consonant variants of the suggestion
                    for variant in consonant_variants(alt) {
                        if let Some(analyzer) = &self.analyzer {
                            if analyzer.has_word(&variant) {
                                let vfixed = replace_word_at_position(sentence, &e.word, &variant);
                                let vexpl = format!("«{}» -> «{}»: {}", e.word, variant, e.explanation);
                                candidates.push((vfixed, vexpl, e.rule_name.clone()));
                            }
                        }
                    }
                }
            }
        }

        // 2a. Try removing "å" before the error word, and also removing å + applying substitution
        for e in errors {
            let words: Vec<&str> = sentence.split_whitespace().collect();
            if let Some(pos) = words.iter().position(|w| {
                w.trim_matches(|c: char| c.is_ascii_punctuation()).eq_ignore_ascii_case(&e.word)
            }) {
                if pos > 0 {
                    let prev = words[pos - 1].trim_matches(|c: char| c.is_ascii_punctuation());
                    if prev == "å" {
                        // Try just removing å
                        let removed_aa = remove_word_from_sentence(sentence, "å");
                        if removed_aa != sentence {
                            candidates.push((removed_aa.clone(), self.language.ui_removed_aa_before(&e.word), e.rule_name.clone()));
                        }
                        // Try removing å AND applying the substitution
                        // e.g. "har å gikk" → "har gått" (remove å, replace gikk with suggestion)
                        if !e.suggestion.is_empty() {
                            let first_alt = e.suggestion.split('|').next().unwrap_or(&e.suggestion);
                            let combined = replace_word_at_position(&removed_aa, &e.word, first_alt);
                            if combined != sentence && combined != removed_aa {
                                candidates.push((combined, format!("«å {}» → «{}»", e.word, first_alt), e.rule_name.clone()));
                            }
                        }
                    }
                }
            }
        }

        // 2b. Try removing each error word — only if no substitution suggestion exists
        let has_substitution = errors.iter().any(|e| !e.suggestion.is_empty());
        if !has_substitution {
            for e in errors {
                let removed = remove_word_from_sentence(sentence, &e.word);
                if removed != sentence {
                    candidates.push((removed, self.language.ui_removed_word(&e.word), e.rule_name.clone()));
                }
            }
        }

        // 3. Apply all suggestions together (use first alternative for each)
        if errors.len() > 1 {
            let mut all_fixed = sentence.to_string();
            let mut all_expl = Vec::new();
            let mut all_rules = Vec::new();
            for e in errors {
                if !e.suggestion.is_empty() {
                    let first_alt = e.suggestion.split('|').next().unwrap_or(&e.suggestion);
                    all_fixed = replace_word_at_position(&all_fixed, &e.word, first_alt);
                    all_expl.push(format!("«{}» -> «{}»", e.word, first_alt));
                    all_rules.push(e.rule_name.clone());
                }
            }
            if all_fixed != sentence {
                candidates.push((all_fixed, all_expl.join(", "), all_rules.join(",")));
            }
        }

        // Deduplicate by corrected sentence
        candidates.dedup_by(|a, b| a.0 == b.0);
        {
            let mut seen = std::collections::HashSet::new();
            candidates.retain(|(c, _, _)| seen.insert(c.clone()));
        }

        if candidates.is_empty() {
            return Vec::new();
        }

        // Grammar-check skipped (checker moved to actor). Dictionary-filter via analyzer.
        let valid_candidates: Vec<(String, String, String)> = if let Some(analyzer) = &self.analyzer {
            candidates.into_iter()
                .filter(|(c, _, _)| {
                    // Check all words exist in dictionary (catches misspelled suggestions like "spile")
                    for word in c.split_whitespace() {
                        let clean = word.trim_matches(|ch: char| ch.is_ascii_punctuation() || ch == '\u{00ab}' || ch == '\u{00bb}').to_lowercase();
                        if clean.len() >= 2 && !clean.chars().all(|ch| ch.is_ascii_digit()) && !analyzer.has_word(&clean) {
                            eprintln!("    REJECTED (spelling): '{}' — '{}' not in dictionary", c, clean);
                            return false;
                        }
                    }
                    true
                })
                .collect()
        } else {
            candidates
        };

        if valid_candidates.is_empty() {
            log!("  No grammatically valid candidates found");
            return Vec::new();
        }

        // Use first valid candidate immediately. If multiple candidates, send async BERT re-ranking.
        if valid_candidates.len() > 1 {
            if let Some(worker) = &mut self.bert_worker {
                let candidates: Vec<String> = valid_candidates.iter().map(|(c, _, _)| c.clone()).collect();
                // Grammar rerank path: we don't have per-word context_before/after
                // (the grammar check operates on the whole sentence), so pass
                // the full sentence as-is and let the scorer work with it.
                let sentence_full = sentence.to_string();
                let request_id = worker.send(|id| bert_worker::BertRequest::SpellingScore {
                    id,
                    context_before: String::new(),
                    context_after: String::new(),
                    candidates,
                    sentence: sentence_full,
                });
                self.pending_grammar_bert.push(PendingGrammarBert {
                    request_id,
                    sentence_context: sentence.to_string(),
                    doc_offset: 0, // set by caller
                    candidates: valid_candidates.clone(),
                    route_key: self.manager.active_route_key.clone(),
                });
                log!("  Grammar: sent {} candidates for BERT spelling score (id={})", valid_candidates.len(), request_id);
            }
        }

        log!("  Grammar correction (first valid): '{}'", valid_candidates[0].0);
        vec![(valid_candidates[0].0.clone(), valid_candidates[0].1.clone(), valid_candidates[0].2.clone(), 1.0)]
    }

    /// Update last_doc_text, rejecting stale reads that still contain a just-replaced word.
    fn try_update_doc_text(&mut self, doc: String) {
        // Skip when the Word Add-in is the ACTIVE bridge — its own
        // event-driven path (process_addin_changed_paragraphs) owns the
        // doc-text state for Word documents.
        //
        // Previously this checked "any bridge named Word Add-in is
        // REGISTERED", which is always true on Mac (the Add-in bridge is
        // registered at startup regardless of the active app). That made
        // try_update_doc_text a no-op for every non-Word path — Browser,
        // AX-mac, Notepad — so `last_doc_text` stayed empty, and
        // update_grammar_errors bailed at its `if last_doc_text.is_empty
        // { return }` guard. The result was that typing in Gmail / Reddit
        // / etc. produced cursor context + BERT completions (bulb path)
        // but never spell-check underlines (pencil path). Reported during
        // 2026-05-15 browser-bridge testing — same root-cause class as
        // commit e49b58f's fix in update_grammar_errors.
        if self.manager.active_bridge_name() == "Word Add-in" {
            return;
        }
        if looks_like_slack_window_dump(&doc) {
            log!("Rejecting Slack window dump before grammar scan ({} chars)", doc.len());
            return;
        }
        if let Some(old_word) = self.last_replaced_word.clone() {
            if doc.to_lowercase().split(|c: char| !c.is_alphanumeric()).any(|w| w == old_word.as_str()) {
                if self.last_replace_time.elapsed() < Duration::from_millis(1500) {
                    return; // stale — still has the old word
                }
                log!("Post-replace stale guard expired for '{}'; accepting fresh bridge text", old_word);
            }
            self.last_replaced_word = None;
        }
        self.last_doc_text = doc;
    }

    /// Rebuild document word frequency map (cached — skips if text unchanged).
    fn rebuild_doc_word_counts(&mut self) {
        // Get text source — prefer paragraph_texts, fall back to last_doc_text
        let text = if !self.paragraph_texts.is_empty() {
            self.paragraph_texts.values().cloned().collect::<Vec<_>>().join(" ")
        } else if !self.last_doc_text.is_empty() {
            self.last_doc_text.clone()
        } else {
            return; // no text — keep existing counts (don't clear)
        };
        // Quick hash to avoid redundant rebuilds
        let current_hash = hash_str(&text);
        if current_hash == self.doc_word_counts_hash {
            return;
        }
        self.doc_word_counts.clear();
        for word in text.split(|c: char| !c.is_alphanumeric() && c != '-') {
            if word.len() < 2 { continue; }
            let lower = word.to_lowercase();
            *self.doc_word_counts.entry(lower).or_insert(0) += 1;
        }
        self.doc_word_counts_hash = current_hash;
    }

    /// Remove errors whose word has been corrected in the document.
    fn prune_resolved_errors(&mut self) {
        // Build per-paragraph text lookup
        let para_texts_lower: std::collections::HashMap<&str, String> = self.paragraph_texts.iter()
            .map(|(k, v)| (k.as_str(), v.to_lowercase()))
            .collect();
        let paragraph_doc_starts = &self.paragraph_doc_starts;
        // Effective document text — joined paragraphs, or the cached
        // last_doc_text fallback when the bridge doesn't push paragraph
        // events (browser/AX paths).
        let doc_text: String = if !para_texts_lower.is_empty() {
            para_texts_lower.values().cloned().collect::<Vec<_>>().join(" ")
        } else if !self.last_doc_text.is_empty() {
            self.last_doc_text.to_lowercase()
        } else {
            String::new()
        };

        // Document is effectively empty — typical trigger is Cmd+A then
        // Backspace, or switching to a fresh document. Three cases lead
        // here and the older code only handled the third:
        //   1. paragraph_texts has entries but all values are empty
        //      (Word Add-in POSTs text="" for the cleared paragraph)
        //   2. paragraph_texts is empty but last_doc_text is empty
        //   3. both are completely empty (older `return` branch)
        // In all three the tracked errors point at text that no longer
        // exists, so clear them + their underlines, plus drop any
        // in-flight grammar/BERT work that would re-add stale entries.
        if doc_text.trim().is_empty() {
            for e in &mut self.writing_errors {
                if e.underlined {
                    if !e.paragraph_id.is_empty() {
                        self.manager.clear_underline_word(&e.word, &e.paragraph_id);
                    }
                    if e.word_doc_start < e.word_doc_end {
                        self.manager.clear_error_underline(e.word_doc_start, e.word_doc_end);
                    }
                }
            }
            if !self.writing_errors.is_empty() {
                log!("Doc emptied — clearing {} stale errors", self.writing_errors.len());
            }
            self.writing_errors.clear();
            self.grammar_queue.clear();
            self.spelling_queue.clear();
            self.pending_spelling_bert.clear();
            self.pending_spelling_grammar.clear();
            self.pending_grammar_bert.clear();
            self.pending_consonant_bert.clear();
            return;
        }
        // Clear underlines for errors that will be removed
        for e in &mut self.writing_errors {
            let should_remove = if e.ignored {
                true
            } else if matches!(e.category, ErrorCategory::Spelling)
                && !e.suggestion.trim().is_empty()
                && !spelling_correction_changes_word(&e.word, &e.suggestion)
            {
                true
            } else if !e.paragraph_id.is_empty() && !para_texts_lower.contains_key(e.paragraph_id.as_str()) {
                // Error's paragraph no longer in cache — paragraph was deleted or document changed
                true
            } else {
                // Check within the error's own paragraph text (not full doc)
                let check_text = if !e.paragraph_id.is_empty() {
                    para_texts_lower.get(e.paragraph_id.as_str()).map(|s| s.as_str()).unwrap_or("")
                } else {
                    doc_text.as_str()
                };
                match e.category {
                    ErrorCategory::Grammar => !check_text.contains(&e.sentence_context.to_lowercase()),
                    ErrorCategory::Spelling => !spelling_error_still_present_in_tracked_paragraph(
                        check_text,
                        &e.word,
                        &e.sentence_context,
                        e.doc_offset,
                        paragraph_doc_starts.get(&e.paragraph_id).copied(),
                    ),
                    ErrorCategory::SentenceBoundary => !check_text.contains(&e.word.to_lowercase()),
                }
            };
            if should_remove && e.underlined {
                if !e.paragraph_id.is_empty() {
                    self.manager.clear_underline_word(&e.word, &e.paragraph_id);
                }
                if e.word_doc_start < e.word_doc_end {
                    self.manager.clear_error_underline(e.word_doc_start, e.word_doc_end);
                }
                e.underlined = false;
            }
        }
        self.writing_errors.retain(|e| {
            if e.ignored {
                log!("Pruning ignored: {:?} '{}'", e.category, trunc(&e.word, 40));
                return false;
            }
            if matches!(e.category, ErrorCategory::Spelling)
                && !e.suggestion.trim().is_empty()
                && !spelling_correction_changes_word(&e.word, &e.suggestion)
            {
                log!("Pruning no-op spelling correction: '{}'", trunc(&e.word, 40));
                return false;
            }
            if !e.paragraph_id.is_empty() && !para_texts_lower.contains_key(e.paragraph_id.as_str()) {
                log!("Error resolved: {:?} '{}' paragraph gone", e.category, trunc(&e.word, 40));
                return false;
            }
            let check_text = if !e.paragraph_id.is_empty() {
                para_texts_lower.get(e.paragraph_id.as_str()).map(|s| s.as_str()).unwrap_or("")
            } else {
                doc_text.as_str()
            };
            let still_present = match e.category {
                ErrorCategory::Grammar => check_text.contains(&e.sentence_context.to_lowercase()),
                ErrorCategory::Spelling => spelling_error_still_present_in_tracked_paragraph(
                    check_text,
                    &e.word,
                    &e.sentence_context,
                    e.doc_offset,
                    paragraph_doc_starts.get(&e.paragraph_id).copied(),
                ),
                ErrorCategory::SentenceBoundary => check_text.contains(&e.word.to_lowercase()),
            };
            if !still_present {
                log!("Error resolved: {:?} '{}' no longer in paragraph", e.category, trunc(&e.word, 40));
            }
            still_present
        });
    }

    /// Incremental paragraph-based document scanning using ParaID.
    /// Only processes paragraphs whose text changed since last scan.
    fn update_grammar_errors_incremental(&mut self, paragraphs: Vec<(String, String, usize)>) {
        let current_ids: std::collections::HashSet<String> = paragraphs.iter().map(|(id, _, _)| id.clone()).collect();

        // Detect deleted paragraphs — remove their errors and sentence hashes
        let old_ids: Vec<String> = self.paragraph_texts.keys().cloned().collect();
        for old_id in &old_ids {
            if !current_ids.contains(old_id) {
                log!("Para deleted: {}", old_id);
                self.paragraph_texts.remove(old_id);
                self.paragraph_doc_starts.remove(old_id);
                if let Some(hashes) = self.paragraph_sentence_hashes.remove(old_id) {
                    for h in &hashes {
                        self.processed_sentence_hashes.remove(h);
                    }
                }
                // Remove errors for this paragraph
                self.writing_errors.retain(|e| e.paragraph_id != *old_id);
            }
        }

        // Process each paragraph — only if text changed
        for (para_id, text, char_start) in &paragraphs {
            let text_trimmed = text.trim();
            if text_trimmed.is_empty() { continue; }

            // Check if paragraph text changed
            let changed = match self.paragraph_texts.get(para_id) {
                Some(old_text) => old_text != text_trimmed,
                None => true, // new paragraph
            };
            if !changed { continue; }

            log!("Para changed: id={} offset={} text='{}'", para_id, char_start, trunc(text_trimmed, 50));
            self.paragraph_texts.insert(para_id.clone(), text_trimmed.to_string());

            // Clear old sentence hashes for this paragraph
            if let Some(old_hashes) = self.paragraph_sentence_hashes.remove(para_id) {
                for h in &old_hashes {
                    self.processed_sentence_hashes.remove(h);
                }
            }

            // Remove stale errors for this paragraph
            self.writing_errors.retain(|e| {
                if e.paragraph_id == *para_id { return false; }
                // Also remove errors whose sentence is no longer in this paragraph
                if e.doc_offset >= *char_start && e.doc_offset < char_start + text.len() {
                    return false;
                }
                true
            });

            // Split into sentences and queue for grammar checking
            let sentences = split_sentences(text_trimmed);
            let mut new_hashes = Vec::new();
            for sent in &sentences {
                let sent_trimmed = sent.trim();
                if sent_trimmed.is_empty() { continue; }
                let sent_h = hash_str(&format!("{}|{}", para_id, sent_trimmed));
                new_hashes.push(sent_h);

                if self.processed_sentence_hashes.contains(&sent_h) {
                    continue; // already checked and clean
                }

                // Queue for grammar checking
                self.grammar_queue.push((sent_trimmed.to_string(), *char_start));

            }
            self.paragraph_sentence_hashes.insert(para_id.clone(), new_hashes);
        }

        // Update full doc text for other consumers (completion context etc.)
        let full_text = paragraphs.iter().map(|(_, text, _)| text.as_str()).collect::<Vec<_>>().join(" ");
        if !full_text.is_empty() {
            self.last_doc_text = full_text;
        }

        if !self.grammar_queue.is_empty() {
            self.grammar_scanning = true;
            self.grammar_queue_total = self.grammar_queue.len();
            self.process_grammar_queue();
        }
    }

    /// Paste/cut/move/delete detection for Word COM. The cursor-paragraph feed
    /// only ever sees ONE paragraph, so bulk edits are invisible to it: pasted
    /// paragraphs never get checked, and deleting paragraphs leaves their
    /// errors orphaned in the list forever. One cheap COM property read
    /// (Paragraphs.Count) tells us when either happened:
    ///
    ///  - count GREW by more than a single Enter → paste/doc-open → sweep and
    ///    process every paragraph.
    ///  - count SHRANK since last look → paragraphs deleted → sweep and prune
    ///    errors whose para_id no longer exists in the doc.
    ///
    /// `cursor_para_id`: the paragraph the cursor is in when called from the
    /// context poll — lets a single Enter (count+1 with the cursor in the new
    /// paragraph) skip the sweep. The throttled background probe passes None.
    /// read_paragraphs() (the expensive full read) only runs on real bulk
    /// changes.
    fn check_word_bulk_change(&mut self, cursor_para_id: Option<&str>) {
        let doc_count = match self.manager.paragraph_count() {
            Some(c) => c,
            None => return,
        };
        // grew must NOT require the cursor to sit in an unknown paragraph:
        // after a paste Word leaves the cursor in the paragraph FOLLOWING the
        // pasted content — an id we've already cached. Compare against the
        // count we saw last time instead.
        let is_new_para = cursor_para_id
            .map_or(false, |id| !self.paragraph_texts.contains_key(id));
        let grew = if self.last_para_count > 0 {
            let plain_enter = doc_count == self.last_para_count + 1 && is_new_para;
            doc_count > self.last_para_count && !plain_enter
        } else {
            // First look at this doc since connect/clear.
            doc_count > self.paragraph_texts.len() + 1
        };
        let shrank = self.last_para_count > 0 && doc_count < self.last_para_count;
        self.last_para_count = doc_count;
        if !grew && !shrank {
            return;
        }
        let all_paras = match self.manager.read_paragraphs() {
            Some(p) => p,
            None => return,
        };
        log!(
            "Bulk doc change ({}): sweeping {} paragraphs (cached {}, doc has {})",
            if grew { "paste/open" } else { "delete/cut" },
            all_paras.len(),
            self.paragraph_texts.len(),
            doc_count
        );
        // Prune state for Word paragraphs that no longer exist. Only numeric
        // ids are Word COM ParaIDs — leave uia:/browser paragraphs from other
        // apps alone so a Word sweep can't wipe their errors.
        let live: std::collections::HashSet<&String> =
            all_paras.iter().map(|(id, _, _)| id).collect();
        let dead: Vec<String> = self.paragraph_texts.keys()
            .filter(|id| id.parse::<i64>().is_ok() && !live.contains(id))
            .cloned().collect();
        for id in dead {
            log!("Paragraph deleted: pruning errors/caches for para={}", trunc(&id, 10));
            self.paragraph_texts.remove(&id);
            self.paragraph_doc_starts.remove(&id);
            if let Some(hashes) = self.paragraph_sentence_hashes.remove(&id) {
                for h in hashes {
                    self.processed_sentence_hashes.remove(&h);
                    self.grammar_inflight.remove(&h);
                }
            }
            self.writing_errors.retain(|e| e.paragraph_id != id);
            self.pending_spelling_bert.retain(|p| {
                p.deferred_push.as_ref().map_or(true, |d| d.paragraph_id != id)
            });
            self.pending_spelling_grammar.retain(|p| p.paragraph_id != id);
        }
        // Re-anchor surviving errors: paragraphs after a deleted/inserted one
        // shifted, so stored char offsets are stale. Word moves the underline
        // formatting with the text, but "Rett opp" and re-marking need fresh
        // offsets — zeroing the range makes sync_error_underlines recompute it
        // from the paragraph's new start.
        for (pid, ptext, pstart) in &all_paras {
            for e in &mut self.writing_errors {
                if e.paragraph_id == *pid {
                    let sent_lower = e.sentence_context.to_lowercase();
                    if let Some(idx) = ptext.to_lowercase().find(&sent_lower) {
                        let new_off = pstart + ptext[..idx].chars().count();
                        if new_off != e.doc_offset {
                            e.doc_offset = new_off;
                            e.word_doc_start = 0;
                            e.word_doc_end = 0;
                        }
                    }
                }
            }
        }
        for (pid, ptext, pstart) in all_paras {
            if cursor_para_id == Some(pid.as_str()) {
                continue;
            }
            self.process_com_changed_paragraph(pid, ptext, pstart, None, false);
        }
    }

    /// Surface unknown words from the dictionary before SWI grammar returns.
    /// Uses the same unknown-word detector and visibility filters as the
    /// grammar response path, so the early underline matches the later verdict.
    fn fast_surface_unknown_words(
        &mut self,
        sentence: &str,
        doc_offset: usize,
        para_id: &str,
        doc_text: &str,
    ) -> Vec<DeferredSpellingPush> {
        let Some(analyzer) = self.analyzer.clone() else {
            return Vec::new();
        };
        let tokens = analyzer.analyze(sentence);
        let compound = |word: &str| nostos_cognio::grammar::is_novel_compound(&analyzer, word);
        let unknowns = nostos_cognio::grammar::find_unknown_words_full(
            &analyzer,
            &tokens,
            sentence,
            None,
            doc_text,
            Some(&compound),
        );
        let mut unknown_items: Vec<(String, usize)> = unknowns
            .iter()
            .map(|unk| {
                let display_word = word_token_at_position(sentence, &unk.word, unk.position)
                    .unwrap_or_else(|| unk.word.clone());
                (display_word, unk.position)
            })
            .collect();
        let mut unknown_lowers: std::collections::HashSet<String> = unknown_items
            .iter()
            .map(|(word, _)| word.to_lowercase())
            .collect();
        let mut token_position = 0usize;
        for token in sentence.split_whitespace() {
            let clean = clean_word_token(token);
            if clean.is_empty() {
                continue;
            }
            let lower = clean.to_lowercase();
            if !unknown_lowers.contains(&lower)
                && self.should_force_cased_unknown_spelling(clean, sentence)
            {
                unknown_lowers.insert(lower);
                unknown_items.push((clean.to_string(), token_position));
            }
            token_position += 1;
        }

        let mut surfaced = Vec::new();
        for (unk_word, unk_position) in unknown_items {
            if !self.should_surface_unknown_spelling_word(&unk_word, sentence)
                && !self.should_force_cased_unknown_spelling(&unk_word, sentence)
            {
                continue;
            }
            let deferred = DeferredSpellingPush {
                explanation: self.language.ui_word_not_in_dict(&unk_word),
                word: unk_word,
                sentence: sentence.to_string(),
                paragraph_id: para_id.to_string(),
                doc_offset,
                position: unk_position,
            };
            if self.deferred_spelling_was_dismissed(&deferred) {
                continue;
            }
            let already_pending = self.pending_spelling_bert.iter().any(|p| {
                p.deferred_push.as_ref().map_or(false, |d| {
                    d.word.eq_ignore_ascii_case(&deferred.word)
                        && d.position == deferred.position
                        && same_sentence_occurrence(
                            &d.paragraph_id,
                            &d.sentence,
                            d.doc_offset,
                            &deferred.paragraph_id,
                            &deferred.sentence,
                            deferred.doc_offset,
                        )
                })
            });
            if already_pending {
                continue;
            }
            if self.push_unranked_spelling_error(&deferred) {
                log!(
                    "  fast spelling underline: '{}' (before grammar, para={})",
                    deferred.word,
                    trunc(para_id, 10)
                );
            }
            surfaced.push(deferred);
        }
        surfaced
    }

    /// Publish the current writing errors to `/errors` and the active bridges.
    /// Called as soon as dictionary underlines exist, so a later grammar poll
    /// cannot hide those marks until ranking starts.
    fn publish_writing_errors_json(&mut self) {
        let active_error_bridge = self.manager.active_bridge_name().to_string();
        let macos_word_foreground = self.macos_word_error_scope_active();
        let json = if self.writing_context_suspended {
            "[]".to_string()
        } else {
            format!("[{}]", self.writing_errors.iter()
            .filter(|e| {
                !e.ignored
                    && error_paragraph_matches_surface(
                        &e.paragraph_id,
                        &active_error_bridge,
                        macos_word_foreground,
                    )
                    && writing_error_has_visible_panel_text(e)
            })
            .map(|e| {
                let cat = match e.category {
                    ErrorCategory::Spelling => "spelling",
                    ErrorCategory::Grammar => "grammar",
                    ErrorCategory::SentenceBoundary => "sentence_boundary",
                };
                format!(r#"{{"category":"{}","word":"{}","suggestion":"{}","rule":"{}","sentence":"{}","paragraph_id":"{}","doc_offset":{}}}"#,
                    cat, escape_json_str(&e.word), escape_json_str(&e.suggestion),
                    escape_json_str(&e.rule_name), escape_json_str(&e.sentence_context),
                    escape_json_str(&e.paragraph_id), e.doc_offset)
            })
            .collect::<Vec<_>>()
            .join(","))
        };
        for bridge in &self.manager.bridges {
            bridge.update_errors_json(&json);
        }
        if let Ok(mut shared) = self.shared_errors_json.lock() {
            *shared = json;
        }
    }

    /// Process a single paragraph read via COM — mirrors process_addin_changed_paragraphs for Mac.
    /// Called on each keystroke with the paragraph at cursor. Only reprocesses if text changed.
    fn process_com_changed_paragraph(
        &mut self,
        para_id: String,
        text: String,
        char_start: usize,
        cursor_offset: Option<usize>,
        force_midword_check: bool,
    ) {
        // Clean control characters
        let clean_text: String = text.chars()
            .map(|c| if c.is_control() && c != '\n' && c != '\r' && c != '\t' { ' ' } else { c })
            .collect();

        // Evict stale paragraph entries: if a NEW para_id appears at a position where
        // we had a DIFFERENT para_id cached, the old one is from a previous document state.
        // This handles document restore/reload where all paragraph IDs change.
        if !self.paragraph_texts.contains_key(&para_id) {
            // Check if any existing entry overlaps this char_start position
            // (paragraph at same position but different ID = document reloaded)
            let para_char_end = char_start + clean_text.chars().count();
            let stale: Vec<String> = self.writing_errors.iter()
                .filter(|e| e.paragraph_id != para_id && e.doc_offset >= char_start && e.doc_offset < para_char_end)
                .map(|e| e.paragraph_id.clone())
                .collect::<std::collections::HashSet<_>>()
                .into_iter().collect();
            for id in &stale {
                log!("Evicting stale paragraph {} (replaced by {} at offset {})", trunc(id, 10), trunc(&para_id, 10), char_start);
                self.paragraph_texts.remove(id);
                self.paragraph_doc_starts.remove(id);
                if let Some(hashes) = self.paragraph_sentence_hashes.remove(id) {
                    for h in hashes { self.processed_sentence_hashes.remove(&h); }
                }
                self.writing_errors.retain(|e| e.paragraph_id != *id);
            }
        }

        // Skip if text identical to cached
        if !force_midword_check && self.paragraph_texts.get(&para_id).map_or(false, |t| t == &clean_text) {
            return;
        }

        // Detect whether the user just FINISHED a word (typed any whitespace
        // char). Comparing the COUNT of whitespace characters between the
        // previous and new paragraph text catches both "started next word"
        // (already had a space, just typed first letter — count unchanged) and
        // "typed trailing space and stopped" (last word completed with space
        // but no next letter yet — count goes up by one). The earlier
        // `split_whitespace().count()` heuristic missed the second case so
        // a final word "skriffxe " never got sent.
        //
        // Why count instead of `ends_with(' ')`: Word reports paragraphs with
        // an unpredictable amount of trailing whitespace on every keystroke,
        // so an absolute ends-with-space check fires per keystroke.
        let prev_text_for_words = self.paragraph_texts.get(&para_id).cloned();
        let prev_ws_count = prev_text_for_words.as_deref()
            .map(|t| t.chars().filter(|c| c.is_whitespace()).count())
            .unwrap_or(0);
        let new_ws_count = clean_text.chars().filter(|c| c.is_whitespace()).count();
        let user_finished_word = new_ws_count > prev_ws_count;
        let para_first_seen = prev_text_for_words.is_none();
        let editing_existing_text = !para_first_seen
            && cursor_offset
                .map(|off| {
                    let cursor_in_para = off.saturating_sub(char_start);
                    has_word_text_after_char(&clean_text, cursor_in_para)
                })
                .unwrap_or(false);

        debug_log!("COM paragraph changed: '{}' (para={} start={})", trunc(&clean_text, 50), trunc(&para_id, 10), char_start);
        self.paragraph_texts.insert(para_id.clone(), clean_text.clone());

        // Clear all underlines in this paragraph range — will be re-applied for remaining errors
        let para_char_end = char_start + clean_text.chars().count();
        self.manager.clear_error_underline(char_start, para_char_end);
        // Mark all errors in this paragraph as not underlined so they get re-applied
        for e in &mut self.writing_errors {
            if e.paragraph_id == para_id && e.underlined {
                e.underlined = false;
            }
        }

        // Split into sentences
        let mut sentences = split_sentences(&clean_text);
        // "Vent på space" for lone words: split_sentences drops trailing
        // unpunctuated fragments with fewer than two words, so a single
        // gibberish word ("Aweffwfwfwf ") was NEVER checked — the sentence
        // list stayed empty until a second word plus a following space
        // arrived. Once the user has finished the word (or the paragraph is
        // first seen, e.g. during a paste sweep), append the fragment as its
        // own sentence so it flows through the same hash/cache/send gates.
        // If the cursor has real word text after it, the user is editing an
        // existing paragraph in place; in that case we also check immediately
        // instead of requiring a space after the edited word.
        if user_finished_word || para_first_seen || editing_existing_text || force_midword_check {
            let trailing = clean_text.rsplit(['.', '!', '?', ':']).next().unwrap_or("");
            let frag = trailing.trim();
            if !frag.is_empty()
                && frag.split_whitespace().count() == 1
                && frag.chars().count() >= 3
                && !sentences.iter().any(|s| s == frag)
            {
                sentences.push(frag.to_string());
            }
        }
        let sentences = sentences;
        let sentence_occurrences =
            sentence_occurrences_with_offsets(&clean_text, &sentences, char_start);
        let sentence_order = sentence_check_order(&sentence_occurrences, cursor_offset);
        let fast_doc_text = self.last_doc_text.clone();
        let new_hashes: Vec<u64> = sentence_occurrences
            .iter()
            .map(|(sentence, doc_offset)| {
                hash_str(&format!("{}|{}|{}", para_id, doc_offset, sentence))
            })
            .collect();

        // Remove old sentence hashes for this paragraph
        if let Some(old_hashes) = self.paragraph_sentence_hashes.get(&para_id) {
            for old_h in old_hashes {
                if !new_hashes.contains(old_h) {
                    self.processed_sentence_hashes.remove(old_h);
                }
            }
        }

        // Clear stale errors for this paragraph — also clear their underlines
        let mut to_clear: Vec<(usize, usize)> = Vec::new();
        self.writing_errors.retain(|e| {
            if e.paragraph_id != para_id { return true; }
            if sentence_occurrences.iter().any(|(sentence, doc_offset)| {
                e.doc_offset == *doc_offset
                    && e.sentence_context.eq_ignore_ascii_case(sentence)
            }) { return true; }
            // Removing this error — clear its underline
            if e.underlined && e.word_doc_start < e.word_doc_end {
                to_clear.push((e.word_doc_start, e.word_doc_end));
            }
            false
        });
        for (start, end) in &to_clear {
            log!("Clearing underline {}..{} (error removed from paragraph)", start, end);
            self.manager.clear_error_underline(*start, *end);
        }

        // Send new/changed sentences to grammar actor.
        // Per "vent på space" rule: only send when the user has finished a
        // word (or the sentence ends with terminal punctuation, or this is
        // the first time we've seen the paragraph). Word's trailing-space
        // padding made the old `para_ends_with_boundary` check fire on every
        // keystroke, saturating the SWI-Prolog actor and starving the
        // completion path. In-place edits are allowed through because the word
        // already has surrounding prose and the user expects feedback without
        // pressing space.
        let mut any_replayed = false;
        let mut fast_painted = false;
        let grammar_user_words = self.user_dict.as_ref().map_or(vec![], |ud| ud.list_words());
        if self.grammar_actor.is_some() {
            for idx in sentence_order {
                let (sentence_text, doc_offset) = &sentence_occurrences[idx];
                let sent_h = hash_str(&format!("{}|{}|{}", para_id, doc_offset, sentence_text));
                let is_complete = sentence_text.ends_with('.') || sentence_text.ends_with('!')
                    || sentence_text.ends_with('?') || sentence_text.ends_with(':');

                if self.processed_sentence_hashes.contains(&sent_h)
                    || self.grammar_inflight.contains(&sent_h) {
                    continue;
                }

                // Clear errors for this changed sentence
                let sentence_lower = sentence_text.to_lowercase();
                self.writing_errors.retain(|e| {
                    !(e.paragraph_id == para_id
                        && e.doc_offset == *doc_offset
                        && e.sentence_context.to_lowercase() == sentence_lower)
                });

                // Normal end-of-paragraph typing still waits for the word to
                // finish. In-place edits are allowed through immediately
                // because the cursor has existing prose after it.
                if !(is_complete || user_finished_word || para_first_seen || editing_existing_text || force_midword_check) {
                    self.pending_com_midword_check = Some(PendingComMidwordCheck {
                        para_id: para_id.clone(),
                        text: clean_text.clone(),
                        char_start,
                        cursor_offset,
                        due_at: Instant::now() + Duration::from_millis(650),
                    });
                    continue;
                }

                // Sentence cache: replay a finished verdict instead of
                // re-running SWI + BERT. Keyed by writing language + sentence
                // text, so verdicts survive doc switches but never leak
                // between English, Bokmål, and Nynorsk sessions.
                // Entries with pending > 0 (spelling still in flight when
                // they were written) are skipped and re-checked normally.
                let cached_verdict = self.sentence_cache.entries
                    .get(&sentence_cache_key_for_language(self.language.code(), sentence_text))
                    .filter(|v| sentence_cache_entry_replayable(v))
                    .cloned();
                if let Some(verdict) = cached_verdict {
                    self.processed_sentence_hashes.insert(sent_h);
                    let mut replayed = 0usize;
                    for ce in &verdict.errors {
                        if ce.is_grammar && !is_complete {
                            continue;
                        }
                        if !ce.is_grammar
                            && !ce.suggestion.trim().is_empty()
                            && !spelling_correction_changes_word(&ce.word, &ce.suggestion)
                        {
                            log!(
                                "Sentence cache: skipping no-op spelling correction '{}'",
                                ce.word
                            );
                            continue;
                        }
                        if !ce.is_grammar {
                            let wl = ce.word.to_lowercase();
                            if self.ignored_words.contains(&ce.word)
                                || self.ignored_words.contains(&wl) {
                                continue;
                            }
                            if self.user_dict.as_ref().map_or(false, |ud| ud.has_word(&ce.word)) {
                                continue;
                            }
                            if self.is_cross_language_spelling_token(&ce.word, sentence_text) {
                                continue;
                            }
                            let already = self.writing_errors.iter().any(|e| {
                                e.word.to_lowercase() == wl
                                    && e.position == ce.position
                                    && same_sentence_occurrence(
                                        &e.paragraph_id,
                                        &e.sentence_context,
                                        e.doc_offset,
                                        &para_id,
                                        sentence_text,
                                        *doc_offset,
                                    )
                                    && !e.ignored
                            });
                            if already { continue; }
                        }
                        self.writing_errors.push(WritingError {
                            category: if ce.is_grammar { ErrorCategory::Grammar } else { ErrorCategory::Spelling },
                            word: if ce.is_grammar { sentence_text.to_string() } else { ce.word.clone() },
                            suggestion: ce.suggestion.clone(),
                            explanation: ce.explanation.clone(),
                            rule_name: ce.rule_name.clone(),
                            sentence_context: sentence_text.to_string(),
                            doc_offset: *doc_offset,
                            position: ce.position,
                            ignored: false,
                            word_doc_start: 0, word_doc_end: 0, underlined: false, pinned: false,
                            paragraph_id: para_id.clone(),
                            error_word: ce.error_word.clone(),
                            top_candidates: ce.top_candidates.clone(),
                        });
                        replayed += 1;
                    }
                    log!("Sentence cache hit: '{}' → {} errors replayed",
                        trunc(sentence_text, 50), replayed);
                    if replayed > 0 {
                        any_replayed = true;
                    }
                    continue;
                }

                // Dictionary pass first: SWI grammar currently runs before
                // unknown-word detection, so the underline used to wait for
                // the full sentence check. Surface the same unknown words
                // now, then let grammar and BERT catch up.
                let newly = self.fast_surface_unknown_words(
                    sentence_text,
                    *doc_offset,
                    &para_id,
                    &fast_doc_text,
                );
                if !newly.is_empty() {
                    fast_painted = true;
                    // Show the caret sentence underline before the rest of
                    // the paragraph is scanned. Ranking still starts from the
                    // grammar response, after these marks are already visible.
                    self.sync_error_underlines();
                    self.publish_writing_errors_json();
                }
                // Start SWI on this sentence now. Waiting until every later
                // sentence has been scanned would delay grammar and ranking.
                self.grammar_inflight.insert(sent_h);
                if let Some(actor) = &self.grammar_actor {
                    actor.check_sentence_with_doc(
                        sentence_text,
                        *doc_offset,
                        &para_id,
                        0,
                        &fast_doc_text,
                        &grammar_user_words,
                        &self.manager.active_route_key,
                    );
                    log!("Grammar send (COM): '{}' (para={} doc_off={})", trunc(sentence_text, 50), trunc(&para_id, 10), doc_offset);
                }
            }
        }
        if fast_painted {
            self.sync_error_underlines();
            self.publish_writing_errors_json();
        }

        // Store new sentence hashes
        self.paragraph_sentence_hashes.insert(para_id.clone(), new_hashes);

        // Replayed errors need their underlines drawn (they bypass the
        // BERT-response path that normally triggers the sync).
        if any_replayed {
            self.sync_error_underlines();
        }

        // COM mode: last_doc_text = current paragraph only.
        // paragraph_texts accumulates all visited paragraphs for error tracking/pruning,
        // but feeding them all into last_doc_text would cause update_grammar_errors()
        // to rescan the entire document on every keystroke instead of just the active paragraph.
        self.last_doc_text = clean_text.clone();

        // Rebuild word counts + prune
        self.rebuild_doc_word_counts();
        self.prune_resolved_errors();
    }

    fn process_pending_com_midword_check(&mut self) {
        let Some(pending) = self.pending_com_midword_check.clone() else {
            return;
        };
        if Instant::now() < pending.due_at {
            return;
        }
        if self.manager.active_bridge_name() != "Word COM" {
            self.pending_com_midword_check = None;
            return;
        }
        if self.paragraph_texts.get(&pending.para_id).map_or(false, |text| text != &pending.text) {
            self.pending_com_midword_check = None;
            return;
        }

        self.pending_com_midword_check = None;
        self.process_com_changed_paragraph(
            pending.para_id,
            pending.text,
            pending.char_start,
            pending.cursor_offset,
            true,
        );
    }

    /// Prepare grammar scan: read document, split sentences, compute offsets, fill queue.
    /// This is fast (no SWI/BERT calls) and runs every poll when document changes.
    /// The actual per-sentence grammar checking happens incrementally in process_grammar_queue().
    fn update_grammar_errors(&mut self) {
        // When the Word Add-in is the ACTIVE bridge, sentence detection and
        // error management is handled by the add-in's event-driven pipeline
        // (process_addin_changed_paragraphs), so the full-doc fallback here
        // would duplicate the work.
        //
        // Previously this checked `bridges.iter().any(|b| b.name() == "Word Add-in")`
        // — i.e. "is the Word Add-in bridge REGISTERED?" — which is always
        // true on Mac because the add-in bridge is registered at startup
        // regardless of which app is foreground. That early-return killed
        // spell/grammar processing for every non-Word app on Mac:
        // typing in Gmail / Reddit / Notes via the Browser or AX-mac
        // bridges produced cursor-context (bulb completions worked) but
        // never produced spelling underlines. Reported by user during
        // browser-bridge testing on 2026-05-14.
        if self.manager.active_bridge_name() == "Word Add-in" {
            return;
        }

        // Word COM mode: grammar checking is handled paragraph-by-paragraph in
        // process_com_changed_paragraph. paragraph_texts is non-empty when COM is (or was)
        // active — skip the full-doc scan so we never reprocess stale accumulated text.
        if !self.paragraph_texts.is_empty() && !self.manager.last_user_was_browser {
            return;
        }

        // DISABLED: incremental scanning causes freeze.
        // Fall through to original full-doc path below.
        // Called on paste/cut/move only — not on every keystroke.
        // Queue processing happens at word boundaries in the main poll loop.

        // Use cached document text — never read COM here (race condition causes garbled text)
        // last_doc_text is updated in poll_context() when Word is confirmed foreground
        let doc_text = if self.last_doc_text.is_empty() { return; } else { self.last_doc_text.clone() };

        // Quick check: if document hasn't changed at all, skip everything
        let doc_hash = hash_str(&doc_text);
        if doc_hash == self.last_doc_hash {
            // Error removal is handled by the add-in's sentence change detection
            // (process_addin_changed_paragraphs clears errors when a sentence changes).
            // No pruning based on full doc text — the add-in bridge doesn't have it.
            if false {
                // Force rescan by invalidating doc hash
                self.last_doc_hash = 0;
            }
            return;
        }
        log!("Doc hash changed ({} → {}), rescanning {} chars", self.last_doc_hash, doc_hash, doc_text.len());
        log!("  Full doc text: '{}'", trunc(&doc_text, 300));
        self.last_doc_hash = doc_hash;

        // Count sentences to detect paste (large change) vs fix (small change)
        let new_sentence_count = split_sentences(&doc_text).len();
        let old_sentence_count = self.last_sentence_count;
        self.last_sentence_count = new_sentence_count;
        let is_major_change = (new_sentence_count as isize - old_sentence_count as isize).unsigned_abs() > 2;

        if is_major_change {
            // Major change (window switch, paste, etc.) — clear all stale state
            log!("Major doc change: {} → {} sentences, clearing all queues + clean hashes",
                old_sentence_count, new_sentence_count);
            self.manager.clear_all_error_underlines();
            self.writing_errors.clear();
self.writing_errors.clear();
            self.spelling_queue.clear();
            self.pending_spelling_bert.clear();
            self.pending_spelling_grammar.clear();
            self.grammar_queue.clear();
            self.grammar_queue_total = 0;
            ; self.processed_sentence_hashes.clear();
        }

        {
            // On any doc change, prune errors whose text is no longer in the document
            // and clear sentence hashes so those sentences get re-scanned
            let doc_lower = doc_text.to_lowercase();
            let mut pruned_contexts2: Vec<String> = Vec::new();
            self.writing_errors.retain(|e| {
                let keep = doc_lower.contains(&e.word.to_lowercase());
                if !keep { pruned_contexts2.push(e.sentence_context.clone()); }
                keep
            });
            for ctx in &pruned_contexts2 {
                self.processed_sentence_hashes.remove(&hash_str(ctx));
            }
        }

        let mut sentences = split_sentences(&doc_text);
        // Track which original sentences were sub-split by Prolog
        // (original_text → split_sentences) for boundary suggestions
        let mut prolog_splits: Vec<(String, Vec<String>)> = Vec::new();

        // If no punctuated sentences but text exists, try Prolog sentence splitting
        if sentences.is_empty() && nostos_cognio::punctuation::needs_punctuation_check(&doc_text) {
            let doc_h = hash_str(&doc_text);
            if !self.prolog_checked_hashes.contains(&doc_h) {
                // Prolog splitting skipped (checker moved to actor, split_by_prolog not on Analyzer)

                // BERT sentence splitting skipped — Prolog handles most cases.
                // (BERT model is owned by worker thread, not accessible here)
                self.prolog_checked_hashes.insert(doc_h);
            }
        }

        // Also check each punctuated sentence for internal boundaries
        // e.g. "Jeg spiller fotball jeg går tur." — has final period but missing internal one
        // Time-budgeted: process max 10ms of Prolog splits per frame to avoid freezing.
        // Unprocessed sentences pass through without splitting — they'll be split next frame.
        // Prolog sub-splitting skipped (checker moved to actor, split_by_prolog not on Analyzer)

        if sentences.is_empty() {
            // No sentence-ending punctuation in the document. In Word this
            // is rare — people write prose ending in `.` / `!` / `?`. In
            // browser textareas (Gmail compose, Reddit comments, Slack
            // input, chat boxes generally) users routinely send half-typed
            // fragments without terminating punctuation, especially while
            // mid-message. Bail-without-checking left those fragments with
            // zero spell-check / grammar feedback, which is exactly the
            // "extension working in browser?" symptom user reported on
            // 2026-05-15: bridge sent text, hash changed, `Doc hash
            // changed` logged, then this guard silently returned.
            //
            // Fall back: treat the whole trimmed doc as a single
            // pseudo-sentence so per-word spelling lookup still runs.
            // Punctuation-dependent grammar rules will skip naturally;
            // that's the right trade-off for casual writing surfaces.
            let trimmed = doc_text.trim();
            if trimmed.is_empty() {
                return;
            }
            sentences = vec![trimmed.to_string()];
        }

        // All sentences in the current document with their char offsets.
        // For duplicate sentences, each occurrence gets its own offset.
        let doc_lower = doc_text.to_lowercase();
        let new_sentences: Vec<(String, usize)> = {
            let trimmed_list: Vec<String> = sentences.iter()
                .map(|s| s.trim().to_string())
                .filter(|s| !s.is_empty())
                .collect();
            let mut result = Vec::new();
            let mut claimed_offsets: Vec<usize> = Vec::new();
            for s in &trimmed_list {
                let s_lower = s.to_lowercase();
                // Find the next unclaimed occurrence of this sentence in the doc
                let mut search_from = 0usize;
                let mut found_offset = None;
                while let Some(byte_pos) = doc_lower[search_from..].find(&s_lower) {
                    let abs_byte = search_from + byte_pos;
                    // Use doc_lower for char_offset since abs_byte is from doc_lower
                    let char_offset = if abs_byte <= doc_lower.len() && doc_lower.is_char_boundary(abs_byte) {
                        doc_lower[..abs_byte].chars().count()
                    } else {
                        0
                    };
                    if !claimed_offsets.contains(&char_offset) {
                        found_offset = Some(char_offset);
                        claimed_offsets.push(char_offset);
                        break;
                    }
                    // Advance past this match — must land on a char boundary
                    search_from = abs_byte + 1;
                    while search_from < doc_lower.len() && !doc_lower.is_char_boundary(search_from) {
                        search_from += 1;
                    }
                }
                result.push((s.clone(), found_offset.unwrap_or(0)));
            }
            result
        };

        // --- Step 0: Re-map existing errors to new offsets, remove stale ones ---
        let mut stale_sentences: Vec<String> = Vec::new();
        log!("  Step 0: re-mapping {} errors to {} sentences", self.writing_errors.len(), new_sentences.len());
        for e in &self.writing_errors {
            if !e.ignored {
                log!("    error: '{}' in '{}' off={}", trunc(&e.word, 20), trunc(&e.sentence_context, 40), e.doc_offset);
            }
        }
        {
            let mut available_offsets: std::collections::HashMap<String, Vec<usize>> = std::collections::HashMap::new();
            for (s, off) in &new_sentences {
                available_offsets.entry(s.clone()).or_default().push(*off);
            }
            // Distribute errors round-robin across occurrences of a
            // duplicated sentence — if the sentence appears once, all
            // sibling errors map to that single offset (the common
            // case of multiple misspellings in one sentence).  If it
            // appears N times, errors get spread across the N
            // occurrences in order.
            //
            // Previously this tracked SPECIFIC offsets as "claimed" by
            // a single error each. That broke when N errors shared one
            // sentence: only the first error matched Try 1 and the
            // rest fell to Try 2 (relocate + remove). End result:
            // every keystroke that changed the trimmed sentence text
            // removed all but the first error, and the subsequent
            // has_errors check ("queue empty if any error matches this
            // sentence") blocked re-dispatch, so the dropped errors
            // never came back until the cursor moved enough to
            // invalidate the remaining first error too. Reported
            // 2026-05-19 as "press space → only 1st error visible,
            // type next char → all errors come back".
            let mut per_key_index: std::collections::HashMap<String, usize> = std::collections::HashMap::new();
            for e in &mut self.writing_errors {
                if e.ignored { continue; }
                let key = e.sentence_context.clone();
                // Try 1: exact sentence match.  If the same sentence
                // appears multiple times in the doc, distribute errors
                // across occurrences round-robin so duplicate sentences
                // get balanced error counts.  If there's only one
                // occurrence (the common case), all sibling errors map
                // to that single offset — which is correct since they
                // share the sentence.
                if let Some(offsets) = available_offsets.get(&key) {
                    if !offsets.is_empty() {
                        let idx = per_key_index.entry(key.clone()).or_insert(0);
                        let off = offsets[*idx % offsets.len()];
                        *idx += 1;
                        e.doc_offset = off;
                        continue; // success
                    }
                }
                // Try 2: find any new sentence containing this error word
                // But if the sentence changed, the error may no longer be valid — mark stale
                let word_lower = e.word.to_lowercase();
                let mut relocated = false;
                for (s, off) in &new_sentences {
                    if s.to_lowercase().contains(&word_lower) {
                        log!("Relocated error '{}' to sentence '{}' off={} — clearing hash for rescan", trunc(&e.word, 20), trunc(s, 40), off);
                        // Sentence changed — error may be stale. Remove it and force rescan.
                        stale_sentences.push(e.sentence_context.clone());
                        stale_sentences.push(s.clone());
                        e.word.clear(); // mark for removal
                        relocated = true;
                        break;
                    }
                }
                if !relocated {
                    let word_copy = e.word.clone();
                    stale_sentences.push(e.sentence_context.clone());
                    e.word.clear(); // mark for removal below
                    log!("Stale error: '{}' (not found in any sentence) — will rescan", trunc(&word_copy, 40));
                }
            }
        }
        // Remove errors marked for removal and clear their sentence hashes for rescan
        self.writing_errors.retain(|e| !e.word.is_empty());
        for ctx in &stale_sentences {
            self.processed_sentence_hashes.remove(&hash_str(ctx));
        }

        // --- Step 1: Sentence boundary suggestions (shown first, highest priority) ---
        for (original_text, split_sents) in &prolog_splits {
            // Only suggest if we haven't already suggested for this exact text
            if self.writing_errors.iter().any(|e| {
                matches!(e.category, ErrorCategory::SentenceBoundary)
                    && e.word == *original_text
                    && !e.ignored
            }) {
                continue;
            }
            // Build the punctuated version from the split sentences
            let punctuated = split_sents.join(" ");
            // Skip if suggestion is same as original
            if punctuated.trim() == original_text.trim() {
                continue;
            }
            eprintln!("Sentence boundary suggestion: '{}' -> '{}'",
                trunc(&original_text, 60),
                trunc(&punctuated, 60));

            self.writing_errors.push(WritingError {
                category: ErrorCategory::SentenceBoundary,
                word: original_text.clone(),
                suggestion: punctuated,
                explanation: format!("Setningsgrense: teksten ser ut til å inneholde {} setninger uten punktum.", split_sents.len()),
                rule_name: "setningsgrense".to_string(),
                sentence_context: original_text.clone(),
                doc_offset: 0,
                position: 0,
                ignored: false,
                word_doc_start: 0, word_doc_end: 0, underlined: false, pinned: false, paragraph_id: String::new(), error_word: String::new(), top_candidates: vec![],
            });
        }

        // --- Step 2: Check each sentence — skip already-known ones, only scan new ---
        // Clear spell-check dedup so words get re-checked with correct sentence/offset
        self.last_spell_checked_word.clear();
        log!("  {} sentences to process, {} existing errors:", new_sentences.len(), self.writing_errors.len());
        for (s, off) in &new_sentences {
            log!("    [off={}] '{}'", off, trunc(s, 80));
        }
        let mut queue: Vec<(String, usize)> = Vec::new();
        for (trimmed, doc_offset) in &new_sentences {
            let sent_h = grammar_response_sentence_hash("", trimmed, *doc_offset);

            // Also skip if this occurrence already has errors recorded (re-mapped in Step 0)
            let has_errors = self.writing_errors.iter().any(|e| {
                e.sentence_context == *trimmed && e.doc_offset == *doc_offset && !e.ignored
            });

            // Skip sentences already checked and clean (both grammar AND spelling)
            if self.processed_sentence_hashes.contains(&sent_h) {
                log!("  SKIP (clean hash): '{}'", trunc(trimmed, 60));
                continue;
            }

            let cursor_off = self.context.cursor_doc_offset.unwrap_or(0);
            let doc_char_len = doc_text.chars().count();

            if has_errors {
                log!("  SKIP (has errors): '{}'", trunc(trimmed, 60));
                continue;
            }

            // Grammar: bridge decides whether to skip this sentence
            if !is_major_change && old_sentence_count > 0 {
                let sent_end = *doc_offset + trimmed.chars().count();
                let ends_with_punct = trimmed.ends_with('.') || trimmed.ends_with('!') || trimmed.ends_with('?');
                if self.manager.should_skip_sentence_grammar(cursor_off, *doc_offset, sent_end, ends_with_punct, doc_char_len, &self.context.word) {
                    log!("  SKIP (bridge): '{}' cursor={} range={}..{}", trunc(trimmed, 60), cursor_off, doc_offset, sent_end);
                    continue;
                }
            }

            let has_spelling_errors = self.writing_errors.iter().any(|e| {
                e.sentence_context == *trimmed
                    && e.doc_offset == *doc_offset
                    && !e.ignored
                    && matches!(e.category, ErrorCategory::Spelling)
            });
            if has_spelling_errors {
                log!("  Skipping grammar check — spelling errors pending in '{}'", trimmed);
                continue;
            }

            queue.push((trimmed.clone(), *doc_offset));
        }

        if !queue.is_empty() {
            log!("Grammar queue: {} sentences to check", queue.len());
            self.grammar_queue_total = queue.len();
            self.grammar_queue = queue;
            self.grammar_scanning = true;
            // Process first one immediately
            self.process_grammar_queue();
        }
    }

    /// Process a few words from the spelling queue per call.
    /// Keeps UI responsive when many words need checking (e.g. English text).
    fn process_spelling_queue(&mut self) {
        // DISABLED: check_spelling runs find_spelling_suggestions on main thread = freeze
        // Grammar actor handles spelling detection via unknown words.
        return;
        #[allow(unreachable_code)]
        let mut processed = 0;
        while let Some(item) = self.spelling_queue.first().cloned() {
            self.spelling_queue.remove(0);
            self.check_spelling(&item.word, &item.sentence_ctx, &item.paragraph_id, 0);
            processed += 1;
            if processed >= 1 { break; } // max 1 word per frame — keeps GUI responsive
        }
        if processed > 0 {
            self.validate_consonant_checks();
        }
    }

    /// Drain changed paragraphs from Word Add-in, split into sentences, and send to grammar actor + spelling queue.
    fn process_addin_changed_paragraphs(&mut self) {
        let actor = match &self.grammar_actor {
            Some(a) => a,
            None => return,
        };

        // Drop /changed POSTs from the Word Add-in pane while the user is
        // in a different app (typically Browser). The Add-in's JavaScript
        // polls Word's document content and POSTs updates regardless of
        // which app is foreground — without this gate, those POSTs add
        // Word's errors back to writing_errors after the cross-app clear,
        // and the browser pencil panel keeps showing Word content while
        // the user types in Gmail / Reddit. User-reported 2026-05-15.
        //
        // Drain the queue + reset flag below still runs (we don't want
        // the queue to grow unbounded while user is away from Word), but
        // we skip processing the payloads here. Word's next focus will
        // trigger request_word_rescan which re-emits paragraphs cleanly.
        {
            let fg = self.platform.foreground_app();
            let fg_kind = self.platform.classify_app(&fg);
            if !matches!(fg_kind, platform::AppKind::Word | platform::AppKind::OurApp) {
                // Drain any pending paragraphs + reset flags so they
                // don't pile up; just don't act on them.
                for bridge in &self.manager.bridges {
                    let _ = bridge.take_reset();
                    let _ = bridge.drain_changed_paragraphs();
                    let _ = bridge.drain_deleted_paragraphs();
                }
                return;
            }
        }

        // Check for reset (new document opened)
        for bridge in &self.manager.bridges {
            if bridge.take_reset() {
                log!("Reset: clearing errors + underlines (keeping sentence hashes)");
                self.manager.clear_all_error_underlines();
                // Collect hashes of sentences that HAD errors — these need re-checking
                let error_hashes: std::collections::HashSet<u64> = self.writing_errors.iter()
                    .map(|e| {
                        if self.paragraph_doc_starts.contains_key(&e.paragraph_id) {
                            addin_sentence_hash(&e.paragraph_id, &e.sentence_context, e.doc_offset)
                        } else {
                            hash_str(&format!("{}|{}", e.paragraph_id, e.sentence_context))
                        }
                    })
                    .collect();
                self.writing_errors.clear();
                // Only remove hashes for sentences that had errors — forces re-check
                // Sentences that were clean stay "processed" (no need to re-check)
                for h in &error_hashes {
                    self.processed_sentence_hashes.remove(h);
                }
                self.paragraph_sentence_hashes.clear();
                self.paragraph_texts.clear();
                self.paragraph_doc_starts.clear();
                self.last_para_count = 0;
                self.last_doc_text.clear();
                self.grammar_inflight.clear();
                self.llm_checked_hashes.clear();
                self.llm_waiting = false;
                self.spelling_queue.clear();
                self.grammar_queue.clear();
self.grammar_queue.clear();
                self.grammar_scanning = false;
                self.grammar_errors.clear();
                self.pending_spelling_bert.clear();
                self.pending_spelling_grammar.clear();
                self.pending_grammar_bert.clear();
                self.pending_consonant_bert.clear();
                self.pending_consonant_checks.clear();
                self.last_spell_checked_word.clear();
                self.last_doc_text.clear();
                self.last_doc_hash = 0;
                self.last_doc_approx_len = 0;
                self.last_sentence_count = 0;
                self.prolog_checked_hashes.clear();
                self.completions.clear();
                self.open_completions.clear();
                self.last_checked_sentence.clear();
            }
        }

        let mut completion_context_refreshed = false;
        let mut underline_refresh_needed = false;

        // Drain from all bridges that support it
        for bridge in &self.manager.bridges {
            let changed = bridge.drain_changed_paragraphs();
            for p in changed {
                let para_char_start = p.char_start.unwrap_or(0);
                let previous_text = self.paragraph_texts.get(&p.paragraph_id).cloned();
                let same_text = previous_text.as_ref().map_or(false, |t| t == &p.text);
                let previous_start = self.paragraph_doc_starts.get(&p.paragraph_id).copied();
                let same_start = previous_start == Some(para_char_start);
                let start_changed = previous_start.map_or(false, |old| old != para_char_start);
                // Skip exact duplicates. A paragraph moving to a new document
                // offset is not a duplicate even when the text is unchanged.
                if same_text && same_start {
                    continue;
                }

                log!(
                    "Addin changed paragraph: '{}' (para={} start={} cursor={:?})",
                    trunc(&p.text, 50),
                    trunc(&p.paragraph_id, 10),
                    para_char_start,
                    p.cursor_start
                );
                self.paragraph_texts.insert(p.paragraph_id.clone(), p.text.clone());
                self.paragraph_doc_starts.insert(p.paragraph_id.clone(), para_char_start);
                if !self.context.paragraph_id.is_empty()
                    && self.context.paragraph_id == p.paragraph_id
                    && self.context.masked_sentence.is_some()
                {
                    completion_context_refreshed = true;
                }

                // Derive cursor context from paragraph text for fast suggestion triggering
                // (don't wait for the slow /context POST — use paragraph data directly)
                if let Some(_cursor_abs) = p.cursor_start {
                    let text = &p.text;
                    // Extract last word (what user is typing) — everything after last whitespace
                    let last_word = text.rsplit(|c: char| c.is_whitespace())
                        .next().unwrap_or("").trim_matches(|c: char| c.is_ascii_punctuation() && c != '-');
                    // Extract sentence context — text after last sentence-ending punctuation
                    let sent_start = text.rfind(|c: char| ".!?:".contains(c))
                        .map(|i| {
                            // Skip whitespace after punctuation
                            let after = i + 1;
                            text[after..].find(|c: char| !c.is_whitespace()).map(|j| after + j).unwrap_or(after)
                        })
                        .unwrap_or(0);
                    let sentence = text[sent_start..].trim();
                    // Build masked sentence for BERT: sentence with mask token replacing the word
                    let mt = &self.mask_token;
                    let masked = if !last_word.is_empty() && sentence.ends_with(last_word) {
                        let before = sentence[..sentence.len() - last_word.len()].trim_end();
                        if before.is_empty() { mt.clone() } else { format!("{} {}", before, mt) }
                    } else {
                        format!("{} {}", sentence, mt)
                    };
                    let new_word = last_word.to_string();
                    let new_sentence = sentence.to_string();
                    // Only update context if word changed (avoids redundant completion dispatches)
                    if new_word != self.context.word || new_sentence != self.context.sentence {
                        self.context.word = new_word;
                        self.context.sentence = new_sentence;
                        self.context.masked_sentence = Some(masked);
                        self.context.paragraph_id = p.paragraph_id.clone();
                        self.context.cursor_doc_offset =
                            p.cursor_start.map(|c| para_char_start + c);
                        self.last_prefix_change = Instant::now();
                        self.pending_completion = true;
                    }
                }

                // Strip control characters (vertical tab etc.) — now properly decoded by JSON parser
                let clean_text: String = p.text.chars()
                    .map(|c| if c.is_control() && c != '\n' && c != '\r' && c != '\t' { ' ' } else { c })
                    .collect();
                let addin_replacement_echo = self.pending_addin_replacement.as_ref().map_or(false, |
                    (expected_paragraph_id, find, replacement, _started_at)
                | {
                    p.spell_replacement
                        && expected_paragraph_id == &p.paragraph_id
                        && previous_text.as_ref().map_or(false, |old| {
                            addin_change_matches_expected_replacement(
                                old,
                                &clean_text,
                                find,
                                replacement,
                            )
                        })
                });
                if addin_replacement_echo {
                    log!(
                        "  Word replacement echo accepted: para={} text='{}'",
                        trunc(&p.paragraph_id, 10),
                        trunc(&clean_text, 50),
                    );
                    self.pending_addin_replacement = None;
                } else if self.pending_addin_replacement.as_ref().map_or(false, |(expected_paragraph_id, _, _, _)| {
                    expected_paragraph_id == &p.paragraph_id
                }) {
                    log!(
                        "  Word replacement echo rejected: para={} explicit={} text='{}'",
                        trunc(&p.paragraph_id, 10),
                        p.spell_replacement,
                        trunc(&clean_text, 50),
                    );
                    self.pending_addin_replacement = None;
                }

                // A cut/delete keeps the paragraph id but shifts any surviving
                // sentence to a new document occurrence. Unlike normal typing,
                // queued results for the old occurrence must not be accepted.
                // A verified Word Add-in replacement can also shrink text; that
                // echo must preserve the remaining errors in the paragraph.
                let paragraph_shrank = !addin_replacement_echo && previous_text.as_ref().map_or(false, |old| {
                    clean_text.chars().count() < old.chars().count()
                });
                let discard_obsolete_work = start_changed || paragraph_shrank;
                let cursor_just_finished_word = addin_cursor_just_finished_word(
                    &clean_text,
                    p.cursor_start,
                );

                // Extract email parts to skip in spelling checks
                let email_skip_words: std::collections::HashSet<String> = if clean_text.contains('@') {
                    clean_text.split_whitespace()
                        .map(|t| t.trim_matches(|c: char| c == '(' || c == ')' || c == ',' || c == ';'))
                        .filter(|t| t.contains('@'))
                        .flat_map(|email| email.split(|c: char| c == '@' || c == '.' || c == '-' || c == '_')
                            .filter(|p| p.len() >= 2 && p.chars().all(|c| c.is_alphanumeric()))
                            .map(|p| p.to_lowercase()))
                        .collect()
                } else {
                    std::collections::HashSet::new()
                };
                if !email_skip_words.is_empty() {
                    log!("  Email skip words: {:?}", email_skip_words);
                }

                // Split paragraph into sentences. Mac Word Add-in sends the
                // paragraph start offset so copied identical sentences still
                // get distinct document positions, matching the Windows COM path.
                let sentences = split_sentences_with_offsets(&clean_text);
                let new_hashes: Vec<u64> = sentences.iter()
                    .map(|(s, sent_offset)| addin_sentence_hash(
                        &p.paragraph_id,
                        s,
                        para_char_start + *sent_offset,
                    ))
                    .collect();

                let old_hashes = self.paragraph_sentence_hashes
                    .get(&p.paragraph_id)
                    .cloned()
                    .unwrap_or_default();
                let obsolete_hashes: Vec<u64> = old_hashes.iter()
                    .copied()
                    .filter(|old_h| !new_hashes.contains(old_h))
                    .collect();

                if start_changed {
                    let before = self.writing_errors.len();
                    self.writing_errors.retain(|e| e.paragraph_id != p.paragraph_id);
                    if self.writing_errors.len() < before {
                        log!(
                            "  Removed {} moved-paragraph errors for para={} old_start={:?} new_start={}",
                            before - self.writing_errors.len(),
                            trunc(&p.paragraph_id, 10),
                            previous_start,
                            para_char_start
                        );
                    }
                }

                // Remove old sentence hashes for this paragraph from clean set
                // and clear errors for sentences that no longer exist
                for old_h in &obsolete_hashes {
                    // Sentence no longer exists at this occurrence — remove its
                    // completed verdict so a moved sentence is rechecked.
                    self.processed_sentence_hashes.remove(old_h);
                }
                if discard_obsolete_work && !obsolete_hashes.is_empty() {
                    // Keep the normal typing path responsive: responses for a
                    // growing sentence remain valid. Structural edits (cut,
                    // delete, or a moved paragraph) are different because old
                    // results would belong to text that no longer occupies this
                    // document location.
                    for old_h in &obsolete_hashes {
                        self.grammar_inflight.remove(old_h);
                    }
                    let pending_before = self.pending_spelling_bert.len();
                    self.pending_spelling_bert.retain(|pending| {
                        pending.deferred_push.as_ref().map_or(true, |deferred| {
                            deferred.paragraph_id != p.paragraph_id
                                || addin_sentence_is_current(
                                    &new_hashes,
                                    &deferred.paragraph_id,
                                    &deferred.sentence,
                                    deferred.doc_offset,
                                )
                        })
                    });
                    if self.pending_spelling_bert.len() < pending_before {
                        log!(
                            "  Cancelled {} stale spelling jobs after structural edit for para={}",
                            pending_before - self.pending_spelling_bert.len(),
                            trunc(&p.paragraph_id, 10),
                        );
                    }
                    if self.pending_incomplete_sentence.as_ref().map_or(false, |(_, para_id, _, _)| {
                        para_id == &p.paragraph_id
                    }) {
                        self.pending_incomplete_sentence = None;
                    }
                }
                // Clear errors for sentences that are no longer in the paragraph
                let new_sentence_set: std::collections::HashSet<String> =
                    sentences.iter().map(|(s, _)| s.to_lowercase()).collect();
                let para_text_lower = sentences.iter()
                    .map(|(s, _)| s.to_lowercase())
                    .collect::<Vec<_>>()
                    .join(" ");
                let before_count = self.writing_errors.len();
                // Track whether a spelling error was removed because its word is
                // no longer in the paragraph text (user manually corrected it).
                // In that case the old underline in Word is ORPHANED — the word
                // it was attached to is gone, but Word's wave formatting may
                // remain on whatever text now occupies that range.
                let mut orphan_word_removed = false;
                self.writing_errors.retain(|e| {
                    if e.paragraph_id != p.paragraph_id { return true; }
                    // For a shrinking paragraph, preserve only the exact
                    // sentence occurrence that still exists. Matching text by
                    // itself is insufficient: a cut can move the same sentence
                    // to a new offset, where it will be scanned again.
                    if paragraph_shrank
                        && !addin_sentence_is_current(
                            &new_hashes,
                            &e.paragraph_id,
                            &e.sentence_context,
                            e.doc_offset,
                        )
                    {
                        orphan_word_removed = true;
                        log!(
                            "  Removing moved/deleted error after structural edit: word='{}' offset={}",
                            e.word,
                            e.doc_offset,
                        );
                        return false;
                    }
                    // Exact sentence match — keep
                    let e_sent_lower = e.sentence_context.to_lowercase();
                    if new_sentence_set.contains(&e_sent_lower) { return true; }
                    // For spelling errors: keep if the misspelled word is still in the paragraph
                    if matches!(e.category, ErrorCategory::Spelling) {
                        let word_lower = e.word.to_lowercase();
                        if para_text_lower.contains(&word_lower) { return true; }
                        // Spelling error's word is GONE from paragraph — orphan
                        orphan_word_removed = true;
                    }
                    log!("  Removing stale error: word='{}' sentence='{}' (not in set: {:?})",
                        e.word, trunc(&e.sentence_context, 60),
                        new_sentence_set.iter().take(3).map(|s| trunc(s, 40)).collect::<Vec<_>>());
                    false
                });
                if self.writing_errors.len() < before_count {
                    log!("  Cleared {} stale errors for para={}", before_count - self.writing_errors.len(), trunc(&p.paragraph_id, 10));
                }
                if orphan_word_removed {
                    self.manager.clear_paragraph_underlines(&p.paragraph_id);
                    for e in &mut self.writing_errors {
                        if e.paragraph_id == p.paragraph_id {
                            e.underlined = false;
                        }
                    }
                    underline_refresh_needed = true;
                    log!("  Refreshed Word underline formatting for para={} orphan={}",
                        trunc(&p.paragraph_id, 10), orphan_word_removed);
                }

                // Check each sentence: skip if already processed (hash unchanged)
                for (sentence_text, sent_offset) in &sentences {
                    let doc_offset = para_char_start + *sent_offset;
                    let sent_h = addin_sentence_hash(&p.paragraph_id, sentence_text, doc_offset);

                    let is_complete = sentence_text.ends_with('.') || sentence_text.ends_with('!')
                        || sentence_text.ends_with('?') || sentence_text.ends_with(':');
                    // Word's paragraph.text always ends with whitespace (Word artifact),
                    // so clean_text.ends_with(' ') is unreliable. We use two signals
                    // that mean "stop and check":
                    //   - cursor just past a space/tab → user pressed space
                    //   - cursor_start = None         → cursor left this paragraph, user
                    //                                   is no longer mid-word here
                    let just_finished_word = cursor_just_finished_word;

                    if self.processed_sentence_hashes.contains(&sent_h) {
                        log!("  SKIP processed: '{}'", trunc(sentence_text, 50));
                        continue;
                    }
                    if self.grammar_inflight.contains(&sent_h) {
                        log!("  SKIP inflight: '{}'", trunc(sentence_text, 50));
                        continue;
                    }

                    // This sentence is new or changed — clear old errors (underlines stay if word still exists)
                    let sentence_lower = sentence_text.to_lowercase();
                    self.writing_errors.retain(|e| {
                        !(e.paragraph_id == p.paragraph_id
                            && e.doc_offset == doc_offset
                            && e.sentence_context.to_lowercase() == sentence_lower
                            && !keep_error_during_verified_addin_replacement(
                                addin_replacement_echo,
                                &e.category,
                            ))
                    });

                    // Send to grammar actor for spelling + grammar checking.
                    // Triggers: complete sentence, first view of paragraph, or user just
                    // finished a word (pressed space) — per "spell check after space" rule.
                    let first_seen = !self.paragraph_sentence_hashes.contains_key(&p.paragraph_id);
                    if is_complete || first_seen || just_finished_word {
                        let mut uw = self.user_dict.as_ref().map_or(vec![], |ud| ud.list_words());
                        uw.extend(email_skip_words.iter().cloned());
                        actor.check_sentence_with_doc(
                            sentence_text,
                            doc_offset,
                            &p.paragraph_id,
                            0,
                            &self.last_doc_text,
                            &uw,
                            &self.manager.active_route_key,
                        );
                        self.grammar_inflight.insert(sent_h);
                        self.pending_incomplete_sentence = None;
                    } else {
                        // Not at a word boundary, not first view — record as pending.
                        // If the user pauses for >1 s, the main poll sends it so
                        // manual corrections made mid-sentence still get checked.
                        self.pending_incomplete_sentence = Some((
                            sentence_text.clone(),
                            p.paragraph_id.clone(),
                            doc_offset,
                            Instant::now(),
                        ));
                    }

                    // Spelling handled by grammar actor's check_sentence_full — no separate queue needed
                }

                // Store new sentence hashes for this paragraph
                self.paragraph_sentence_hashes.insert(p.paragraph_id.clone(), new_hashes);
            }
        }

        // Handle deleted paragraphs
        for bridge in &self.manager.bridges {
            let deleted = bridge.drain_deleted_paragraphs();
            for para_id in deleted {
                let before = self.writing_errors.len();
                for e in &self.writing_errors {
                    if e.paragraph_id == para_id && e.underlined {
                        self.manager.clear_underline_word(&e.word, &e.paragraph_id);
                    }
                }
                self.writing_errors.retain(|e| e.paragraph_id != para_id);
                if self.writing_errors.len() < before {
                    log!("Cleared {} errors for deleted para={}", before - self.writing_errors.len(), trunc(&para_id, 10));
                }
                self.paragraph_texts.remove(&para_id);
                self.paragraph_doc_starts.remove(&para_id);
                // Remove sentence hashes for deleted paragraph
                if let Some(hashes) = self.paragraph_sentence_hashes.remove(&para_id) {
                    for h in hashes {
                        self.processed_sentence_hashes.remove(&h);
                    }
                }
            }
        }

        // Clean stale paragraph_texts entries (paragraphs that were deleted/merged)
        let active_para_ids: std::collections::HashSet<&String> = self.paragraph_sentence_hashes.keys().collect();
        self.paragraph_texts.retain(|k, _| active_para_ids.contains(k));
        self.paragraph_doc_starts.retain(|k, _| active_para_ids.contains(k));

        // Update last_doc_text from accumulated paragraph texts (for prune_resolved_errors)
        if !self.paragraph_texts.is_empty() {
            self.last_doc_text = self.paragraph_texts.values().cloned().collect::<Vec<_>>().join(" ");
        }

        // Rebuild document word counts for suggestion boosting
        self.rebuild_doc_word_counts();

        if completion_context_refreshed {
            log!("Word Add-in paragraph cache refreshed current completion context; retrying bulb suggestions");
            self.completions.clear();
            self.open_completions.clear();
            self.last_completed_prefix.clear();
            self.last_dispatched_sentence.clear();
            self.dispatched_key.clear();
            self.cached_forward = None;
            self.cached_right_column = None;
            self.cached_mtag_supplement = None;
            self.last_context_change = Instant::now()
                .checked_sub(Duration::from_millis(self.debounce_ms))
                .unwrap_or_else(Instant::now);
            self.completion_cancel
                .store(true, std::sync::atomic::Ordering::Release);
        }

        if underline_refresh_needed {
            self.sync_error_underlines();
        }

        // Prune errors whose word is no longer in the document (e.g., after cut)
        self.prune_resolved_errors();

        // Process spelling queue (1 word per call, same as Windows)
        if !self.spelling_queue.is_empty() {
            self.process_spelling_queue();
        }
    }

    /// Send grammar queue items to the grammar actor (non-blocking).
    /// Results come back via poll_grammar_responses().
    fn process_grammar_queue(&mut self) {
        let actor = match &self.grammar_actor {
            Some(a) => a,
            None => return,
        };

        // Send up to 3 queued sentences per frame to avoid flooding the actor
        let mut sent_count = 0;
        while sent_count < 3 {
            let (trimmed, doc_offset) = match self.grammar_queue.first().cloned() {
                Some(v) => v,
                None => break,
            };
            self.grammar_queue.remove(0);

            // Skip if already has errors
            let has_errors = self.writing_errors.iter().any(|e| {
                e.sentence_context == trimmed && e.doc_offset == doc_offset && !e.ignored
            });
            if has_errors {
                continue;
            }

            // Skip if already checked and clean
            let sent_h = grammar_response_sentence_hash("", &trimmed, doc_offset);
            if self.processed_sentence_hashes.contains(&sent_h) {
                continue;
            }

            log!("Grammar send: '{}' (offset={})", trunc(&trimmed, 60), doc_offset);
            let uw = self.user_dict.as_ref().map_or(vec![], |ud| ud.list_words());
            actor.check_sentence_with_doc(
                &trimmed,
                doc_offset,
                "",
                0,
                &self.last_doc_text,
                &uw,
                &self.manager.active_route_key,
            );
            sent_count += 1;
        }
        if self.grammar_queue.is_empty() {
            self.grammar_scanning = false;
        }
    }

    /// Send all current error sentences to LLM for AI correction (button-triggered).
    /// Apply each active error's primary suggestion to the document
    /// via the existing single-fix pipeline. The ✨ button used to call
    /// `dispatch_llm_fix_all`, which silently returned when no LLM
    /// endpoint was configured — so on installs without an AI backend
    /// (default on Mac), clicking did literally nothing. This version
    /// runs locally with the suggestions Spell has already computed,
    /// so it works regardless of LLM availability.
    ///
    /// Approach: enqueue every active error's (find, replace, context,
    /// offset, paragraph_id) tuple onto `fix_queue`. The main update
    /// loop pops one item per frame into `pending_fix`, which is
    /// processed by the existing fix machinery (same code path as
    /// clicking a single error). That code adjusts `doc_offset` of
    /// remaining errors after each replacement, so applying N fixes
    /// sequentially is safe.
    ///
    /// Errors without a primary suggestion (rare — usually grammar
    /// errors that need <DELETE>, or LLM-only items) are skipped.
    fn dispatch_local_fix_all(&mut self) {
        // Mirror the single-fix click path exactly (search at line ~7453
        // where pending_fix = Some((word, suggestion, ...))). The
        // bridge's find_and_replace works on `word` (= the full
        // original sentence for grammar errors, the misspelled token
        // for spelling errors, the unpunctuated run for sentence-
        // boundary errors). Using `error_word` would substitute the
        // trigger token but try to insert the full corrected sentence
        // — pure garbage. The suggestion field is already a fully-
        // resolved replacement (no pipe-separated alternatives at this
        // point; the | splitting happens upstream when the WritingError
        // is constructed).
        let mut seen: std::collections::HashSet<(String, usize, String)> =
            std::collections::HashSet::new();
        let mut count = 0;
        let active_bridge = self.manager.active_bridge_name().to_string();
        let macos_word_foreground = self.macos_word_error_scope_active();
        for e in &self.writing_errors {
            if e.ignored { continue; }
            if !error_paragraph_matches_surface(
                &e.paragraph_id,
                &active_bridge,
                macos_word_foreground,
            ) { continue; }
            if e.suggestion.is_empty() { continue; }
            if e.suggestion == "<DELETE>" { continue; }      // needs special remove flow
            if e.rule_name == "llm_correction" { continue; } // LLM owns these
            // Skip duplicates: grammar errors with multiple suggestions
            // for the SAME sentence land in writing_errors as separate
            // entries that share (word, doc_offset, paragraph_id). The
            // first fix removes them all (the existing pending_fix
            // post-processing retains errors whose word+offset don't
            // match), so queueing additional copies just produces
            // wasted find_and_replace calls that look for text that's
            // already gone.
            let key = (e.word.to_lowercase(), e.doc_offset, e.paragraph_id.clone());
            if !seen.insert(key) { continue; }
            self.fix_queue.push_back((
                e.word.clone(),
                e.suggestion.clone(),
                e.sentence_context.clone(),
                e.doc_offset,
                e.paragraph_id.clone(),
            ));
            count += 1;
        }
        if count > 0 {
            log!("Fix-all: queued {} local fixes", count);
        }
    }

    fn dispatch_llm_fix_all(&mut self) {
        if self.llm_actor.is_none() || self.llm_waiting { return; }

        // Collect unique sentences from current errors
        let mut seen = std::collections::HashSet::new();
        let mut batch: Vec<(String, String)> = Vec::new();
        let mut hashes: Vec<u64> = Vec::new();
        for e in &self.writing_errors {
            if e.ignored || e.sentence_context.is_empty() { continue; }
            if e.rule_name == "llm_correction" { continue; } // already LLM-corrected
            let llm_hash = hash_str(&format!("llm|{}|{}", e.paragraph_id, e.sentence_context));
            if self.llm_checked_hashes.contains(&llm_hash) { continue; }
            if !seen.insert(llm_hash) { continue; }
            batch.push((e.sentence_context.clone(), e.paragraph_id.clone()));
            hashes.push(llm_hash);
        }

        if batch.is_empty() { return; }

        // Rate limit: 300 sentences/hour
        self.llm_sent_count.retain(|t| t.elapsed() < Duration::from_secs(3600));
        let batch_size = batch.len().min(10);
        if self.llm_sent_count.len() + batch_size > 300 {
            log!("LLM rate limit: {}/300 sentences this hour", self.llm_sent_count.len());
            return;
        }
        let batch: Vec<_> = batch.into_iter().take(batch_size).collect();
        let hashes: Vec<_> = hashes.into_iter().take(batch_size).collect();
        for _ in 0..batch_size { self.llm_sent_count.push(Instant::now()); }

        log!("LLM fix-all: {} sentences (rate: {}/300)", batch_size, self.llm_sent_count.len());
        if let Some(actor) = &mut self.llm_actor {
            actor.send(batch, hashes);
            self.llm_waiting = true;
            self.llm_waiting_since = Instant::now();
        }
    }

    /// Poll LLM actor for correction results.
    fn poll_llm_responses(&mut self) {
        let actor = match &self.llm_actor { Some(a) => a, None => return };
        while let Some(resp) = actor.try_recv() {
            for c in &resp.corrections {
                if c.corrected == c.original { continue; }

                // Build summary and find first changed word
                let error_word = if let Some((from, _, _)) = c.changes.first() {
                    from.clone()
                } else {
                    find_diff_word(&c.original, &c.corrected)
                };
                let explanation = if c.changes.len() == 1 {
                    let (from, to, why) = &c.changes[0];
                    if why.is_empty() { format!("«{}» → «{}»", from, to) }
                    else { format!("«{}» → «{}»: {}", from, to, why) }
                } else if c.changes.len() > 1 {
                    format!("Flere endringer ({})", c.changes.len())
                } else {
                    format!("AI: «{}» → «{}»", error_word, c.corrected)
                };
                log!("LLM correction: '{}' changes={} para={}", explanation, c.changes.len(), trunc(&c.paragraph_id, 10));

                // Remove ALL existing local errors for this sentence (LLM replaces them)
                // Clear underlines for removed errors
                for e in &self.writing_errors {
                    if e.paragraph_id == c.paragraph_id
                        && e.sentence_context.to_lowercase() == c.original.to_lowercase()
                        && e.underlined
                    {
                        let w = if !e.error_word.is_empty() { &e.error_word } else { &e.word };
                        self.manager.clear_underline_word(w, &e.paragraph_id);
                    }
                }
                self.writing_errors.retain(|e| {
                    !(e.paragraph_id == c.paragraph_id
                        && e.sentence_context.to_lowercase() == c.original.to_lowercase())
                });

                // Encode changes as JSON in explanation for 💡 popup
                let changes_json = serde_json::to_string(&c.changes.iter()
                    .map(|(f, t, w)| serde_json::json!({"from": f, "to": t, "why": w}))
                    .collect::<Vec<_>>()).unwrap_or_default();
                let full_explanation = format!("LLM_CHANGES:{}\n{}", changes_json, explanation);

                // Add LLM correction
                self.writing_errors.push(WritingError {
                    category: ErrorCategory::Grammar,
                    word: c.original.clone(),
                    suggestion: c.corrected.clone(),
                    explanation: full_explanation,
                    rule_name: "llm_correction".to_string(),
                    sentence_context: c.original.clone(),
                    doc_offset: 0,
                    position: 0,
                    ignored: false,
                    word_doc_start: 0, word_doc_end: 0, underlined: false, pinned: false,
                    paragraph_id: c.paragraph_id.clone(),
                    error_word: error_word.clone(), top_candidates: vec![],
                });

                for b in &self.manager.bridges {
                    b.underline_word(&error_word, &c.paragraph_id, "#0000FF");
                }
            }
            for h in &resp.checked_hashes {
                self.llm_checked_hashes.insert(*h);
            }
            self.llm_waiting = false;
        }
    }

    /// Poll grammar actor for results and create WritingErrors.
    /// Show the grammar errors that are not waiting for a spelling check any
    /// more.
    ///
    /// A known word can have a spelling variant ("lese" / "lesse"), and BERT is
    /// asked which one fits. Spelling comes first, so the grammar errors of that
    /// sentence wait for the answer. When the word was right they are shown;
    /// when it was a spelling error they are dropped, and the sentence is
    /// checked again after the correction.
    fn release_held_grammar(&mut self) {
        if self.held_grammar.is_empty() {
            return;
        }
        let pending = &self.pending_consonant_bert;
        let (waiting, ready): (Vec<_>, Vec<_>) = std::mem::take(&mut self.held_grammar)
            .into_iter()
            .partition(|h| pending.iter().any(|p| same_sentence_occurrence(
                &p.paragraph_id, &p.sentence_ctx, p.doc_offset,
                &h.paragraph_id, &h.sentence, h.doc_offset,
            )));
        self.held_grammar = waiting;

        for held in ready {
            if held.waited {
                if !async_response_matches_active_route(&self.manager.active_route_key, &held.route_key)
                    || !self.held_sentence_is_current(&held)
                {
                    // The cache entry stays pending, so the sentence is checked
                    // again when the pupil comes back to it.
                    log!("Held grammar errors dropped, the text has changed: '{}'", trunc(&held.sentence, 50));
                    continue;
                }
                let ck = sentence_cache_key_for_language(self.language.code(), &held.sentence);
                if let Some(entry) = self.sentence_cache.entries.get_mut(&ck) {
                    entry.pending = entry.pending.saturating_sub(1);
                }
                let has_spelling_error = self.writing_errors.iter().any(|e| {
                    matches!(e.category, ErrorCategory::Spelling)
                        && !e.ignored
                        && same_sentence_occurrence(
                            &e.paragraph_id, &e.sentence_context, e.doc_offset,
                            &held.paragraph_id, &held.sentence, held.doc_offset,
                        )
                });
                if has_spelling_error {
                    log!("Skipping grammar errors until spelling is resolved: '{}'", trunc(&held.sentence, 60));
                    continue;
                }
            }
            self.show_grammar_errors(&held);
        }
    }

    /// Is the sentence still in the text it was checked in?
    fn held_sentence_is_current(&self, held: &HeldGrammar) -> bool {
        if held.paragraph_id.is_empty() {
            return normalized_contains_sentence(&self.last_doc_text, &held.sentence);
        }
        let hash = grammar_response_sentence_hash(&held.paragraph_id, &held.sentence, held.doc_offset);
        self.paragraph_sentence_hashes
            .get(&held.paragraph_id)
            .map_or(false, |hashes| hashes.contains(&hash))
    }

    /// Add the grammar errors of one sentence to the list, the sentence cache
    /// and the document's underlines.
    fn show_grammar_errors(&mut self, resp: &HeldGrammar) {
        let mut cache_dirty = false;
        for ge in &resp.errors {
            log!("  Grammar error: '{}' → '{}' ({})", ge.word, ge.suggestion, ge.rule_name);
        }

        let mut errors_with_suggestions: Vec<_> = resp.errors.iter()
            .filter(|e| !e.suggestion.is_empty())
            .collect();
        // The first one is what the pupil gets with one click.
        let found: Vec<(&str, usize)> = resp.errors.iter()
            .map(|e| (e.rule_name.as_str(), e.position))
            .collect();
        errors_with_suggestions.sort_by_key(|e| {
            apply_suggestion::article_waits_for_split_word(&e.rule_name, e.position, &found)
        });

        if !errors_with_suggestions.is_empty() {
            for (i, ge) in errors_with_suggestions.iter().enumerate() {
                let first_alt = ge.suggestion.split('|').next().unwrap_or(&ge.suggestion);
                // Joins or swaps two words, removes a word or takes a whole
                // sentence when the suggestion asks for it.
                let Some(mut corrected) = apply_suggestion::apply_suggestion(
                    &resp.sentence, &ge.rule_name, &ge.word, ge.position, first_alt,
                ) else {
                    log!("  Grammar fix skipped: '{}' is not in the sentence [{}]", ge.word, ge.rule_name);
                    continue;
                };
                // When article gender changes (en↔et), also fix adjective agreement.
                // Dispatched through the language trait so the actual articles
                // and rules come from the active LanguageBundle (Bokmål here;
                // Nynorsk and other languages override the trait method).
                if ge.rule_name.contains("kjoenn") || ge.rule_name.contains("kjønn") {
                    let adjusted = self.language.fix_adjective_agreement(&corrected);
                    let has_reading = |word: &str, pos: mtag::types::Pos| {
                        self.analyzer.as_ref()
                            .and_then(|a| a.dict_lookup(word))
                            .map_or(false, |readings| readings.iter().any(|r| r.pos == pos))
                    };
                    corrected = apply_suggestion::keep_adjective_changes(
                        &corrected,
                        &adjusted,
                        |w| has_reading(w, mtag::types::Pos::Adj),
                        |w| has_reading(w, mtag::types::Pos::Subst),
                    );
                }
                if corrected.trim() == resp.sentence.trim() {
                    continue;
                }
                let display_alt = apply_suggestion::display_suggestion(first_alt);
                log!("  Grammar fix: '{}' → '{}' [{}]", ge.word, display_alt, ge.rule_name);
                let explanation = format!("«{}» → «{}»: {}", ge.word, display_alt, ge.explanation);
                self.writing_errors.push(WritingError {
                    category: ErrorCategory::Grammar,
                    word: resp.sentence.to_string(),
                    suggestion: corrected.clone(),
                    explanation: explanation.clone(),
                    rule_name: ge.rule_name.clone(),
                    sentence_context: resp.sentence.to_string(),
                    doc_offset: resp.doc_offset,
                    position: i,
                    ignored: false,
                    word_doc_start: 0, word_doc_end: 0, underlined: false, pinned: false, paragraph_id: resp.paragraph_id.clone(), error_word: ge.word.clone(), top_candidates: vec![],
                });
                // Sentence cache: grammar verdict is final at push time.
                let ck = sentence_cache_key_for_language(self.language.code(), &resp.sentence);
                if self.sentence_cache.entries.len() < SENTENCE_CACHE_CAP
                    || self.sentence_cache.entries.contains_key(&ck)
                {
                    let entry = self.sentence_cache.entries.entry(ck).or_default();
                    entry.errors.retain(|x| !(x.is_grammar
                        && x.rule_name == ge.rule_name && x.error_word == ge.word));
                    entry.errors.push(CachedSentenceError {
                        is_grammar: true,
                        word: resp.sentence.to_string(),
                        suggestion: corrected,
                        explanation,
                        rule_name: ge.rule_name.clone(),
                        error_word: ge.word.clone(),
                        position: i,
                        top_candidates: vec![],
                    });
                    cache_dirty = true;
                }
                // Blue underline for grammar errors
                for b in &self.manager.bridges {
                    b.underline_word(&ge.word, &resp.paragraph_id, "#0000FF");
                }
            }
        } else {
            let first = &resp.errors[0];
            log!("  Flagging without correction: '{}' ({})", first.word, first.rule_name);
            self.writing_errors.push(WritingError {
                category: ErrorCategory::Grammar,
                word: resp.sentence.to_string(),
                suggestion: String::new(),
                explanation: first.explanation.clone(),
                rule_name: first.rule_name.clone(),
                sentence_context: resp.sentence.to_string(),
                doc_offset: resp.doc_offset,
                position: 0,
                ignored: false,
                word_doc_start: 0, word_doc_end: 0, underlined: false, pinned: false, paragraph_id: resp.paragraph_id.clone(), error_word: first.word.clone(), top_candidates: vec![],
            });
            let ck = sentence_cache_key_for_language(self.language.code(), &resp.sentence);
            if self.sentence_cache.entries.len() < SENTENCE_CACHE_CAP
                || self.sentence_cache.entries.contains_key(&ck)
            {
                let entry = self.sentence_cache.entries.entry(ck).or_default();
                entry.errors.retain(|x| !(x.is_grammar
                    && x.rule_name == first.rule_name && x.error_word == first.word));
                entry.errors.push(CachedSentenceError {
                    is_grammar: true,
                    word: resp.sentence.to_string(),
                    suggestion: String::new(),
                    explanation: first.explanation.clone(),
                    rule_name: first.rule_name.clone(),
                    error_word: first.word.clone(),
                    position: 0,
                    top_candidates: vec![],
                });
                cache_dirty = true;
            }
            // Blue underline for grammar errors without suggestions too
            for b in &self.manager.bridges {
                b.underline_word(&first.word, &resp.paragraph_id, "#0000FF");
            }
        }
        if cache_dirty {
            save_sentence_cache(&self.sentence_cache);
        }
    }

    fn poll_grammar_responses(&mut self) {
        let t_poll_start = Instant::now();

        // ── Async grammar-filter refinements (post-BERT spelling) ──────────
        // Drain all AsyncBatch responses first. Take the actor reference in
        // a narrow scope so the apply_grammar_refinement call (mut self)
        // doesn't conflict with the long-lived `actor` borrow below.
        let mut batch_refinements: Vec<(PendingSpellingGrammar, Vec<Vec<nostos_cognio::grammar::types::GrammarError>>)> = Vec::new();
        if let Some(actor) = &self.grammar_actor {
            while let Some(batch) = actor.try_recv_batch() {
                if let Some(idx) = self.pending_spelling_grammar.iter().position(|p| p.request_id == batch.request_id) {
                    let pending = self.pending_spelling_grammar.remove(idx);
                    if !async_response_matches_active_route(
                        &self.manager.active_route_key,
                        &pending.route_key,
                    ) {
                        log!(
                            "Stale spelling grammar refinement discarded: route response='{}' active='{}' word='{}'",
                            pending.route_key,
                            self.manager.active_route_key,
                            pending.word,
                        );
                        continue;
                    }
                    batch_refinements.push((pending, batch.results));
                }
            }
        }
        for (pending, grammar_results) in batch_refinements {
            self.apply_grammar_refinement(pending, grammar_results);
        }

        let actor = match &self.grammar_actor {
            Some(a) => a,
            None => return,
        };

        // Collected during the while-loop (where `self` is immutably borrowed
        // via `actor`), processed after it ends so we can call &mut self
        // methods like find_spelling_suggestions.
        let mut unknown_words_to_rank: Vec<(DeferredSpellingPush, Vec<String>)> = Vec::new();
        let mut known_variant_checks_to_send: Vec<(String, Vec<String>, String, String, usize)> = Vec::new();
        let mut variant_scan_responses: Vec<(String, String, usize)> = Vec::new();
        let mut cache_dirty = false;

        while let Some(resp) = actor.try_recv() {
            // Always process responses — they belong to the Word doc the user
            // tabbed away from. The paragraph_sentence_hashes stale check
            // below prevents bleeding. Dropping during browser focus made
            // errors disappear after even brief tab-outs.
            log!("Grammar response: sentence='{}' errors={} unknown={} para='{}'",
                trunc(&resp.sentence, 40), resp.errors.len(), resp.unknown_words.len(),
                trunc(&resp.paragraph_id, 10));
            let sent_h = grammar_response_sentence_hash(
                &resp.paragraph_id,
                &resp.sentence,
                resp.doc_offset,
            );

            if !async_response_matches_active_route(
                &self.manager.active_route_key,
                &resp.route_key,
            ) {
                log!(
                    "Stale grammar response discarded: route response='{}' active='{}' para={}",
                    resp.route_key,
                    self.manager.active_route_key,
                    trunc(&resp.paragraph_id, 10),
                );
                self.grammar_inflight.remove(&sent_h);
                continue;
            }

            // Guard: discard if the paragraph is no longer tracked (app switched and
            // paragraph_sentence_hashes was cleared). The sentence-hash-still-current
            // check used to live here too but it threw away every response for a
            // sentence the user had typed past — even though the unknown_words it
            // carried were still valid typos in the paragraph. Trust
            // `grammar_inflight`: if this hash was in_flight, the response is
            // legitimately ours regardless of how much the user has typed since.
            if !resp.paragraph_id.is_empty() {
                let paragraph_gone = !self.paragraph_sentence_hashes.contains_key(&resp.paragraph_id);
                let was_in_flight = self.grammar_inflight.contains(&sent_h);
                if paragraph_gone || !was_in_flight {
                    log!("Stale grammar response discarded: paragraph gone={} in_flight={} para={}",
                        paragraph_gone, was_in_flight, trunc(&resp.paragraph_id, 10));
                    self.grammar_inflight.remove(&sent_h);
                    continue;
                }
            } else {
                let stale_full_doc = self.last_doc_text.is_empty()
                    || !normalized_contains_sentence(&self.last_doc_text, &resp.sentence);
                if stale_full_doc {
                    log!("Stale grammar response discarded: full-doc sentence no longer current '{}'",
                        trunc(&resp.sentence, 50));
                    self.grammar_inflight.remove(&sent_h);
                    self.processed_sentence_hashes.remove(&sent_h);
                    continue;
                }
            }

            self.grammar_inflight.remove(&sent_h);
            self.processed_sentence_hashes.insert(sent_h); // Mark sentence as processed

            // Sentence cache: a fresh check of this exact text supersedes
            // whatever the entry held — RESET it before rebuilding. Without
            // this, entries built while the user typed the sentence
            // incrementally only contained the words that were NEW at each
            // boundary (the dedup below skips already-displayed words), so a
            // replay after a doc switch showed just the last error.
            let ck_resp = sentence_cache_key_for_language(self.language.code(), &resp.sentence);
            if self.sentence_cache.entries.len() < SENTENCE_CACHE_CAP
                || self.sentence_cache.entries.contains_key(&ck_resp)
            {
                let entry = self.sentence_cache.entries.entry(ck_resp.clone()).or_default();
                entry.errors.clear();
                entry.pending = 0;
                cache_dirty = true;
            }

            self.held_grammar.retain(|h| !same_sentence_occurrence(
                &h.paragraph_id, &h.sentence, h.doc_offset,
                &resp.paragraph_id, &resp.sentence, resp.doc_offset,
            ));

            let mut added_casing_error = false;
            let mut seen_casing_words = std::collections::HashSet::new();
            for token in resp.sentence.split_whitespace() {
                let clean = clean_word_token(token);
                if clean.is_empty() {
                    continue;
                }
                let clean_lower = clean.to_lowercase();
                if !seen_casing_words.insert(clean_lower.clone()) {
                    continue;
                }
                let Some(suggestion) = self.casing_correction_for_known_word(clean, &resp.sentence) else {
                    continue;
                };
                let already = self.writing_errors.iter().any(|e| {
                    matches!(e.category, ErrorCategory::Spelling)
                        && e.word.eq_ignore_ascii_case(clean)
                        && !e.ignored
                        && same_sentence_occurrence(
                            &e.paragraph_id, &e.sentence_context, e.doc_offset,
                            &resp.paragraph_id, &resp.sentence, resp.doc_offset,
                        )
                });
                if already {
                    continue;
                }

                log!("casing spelling: '{}' -> '{}'", clean, suggestion);
                let explanation = format!("{} -> {}", clean, suggestion);
                self.writing_errors.push(WritingError {
                    category: ErrorCategory::Spelling,
                    word: clean.to_string(),
                    suggestion: suggestion.clone(),
                    explanation: explanation.clone(),
                    rule_name: "stavefeil_case".to_string(),
                    sentence_context: resp.sentence.clone(),
                    doc_offset: resp.doc_offset,
                    position: 0,
                    ignored: false,
                    word_doc_start: 0,
                    word_doc_end: 0,
                    underlined: false,
                    pinned: false,
                    paragraph_id: resp.paragraph_id.clone(),
                    error_word: String::new(),
                    top_candidates: vec![],
                });
                let ck = sentence_cache_key_for_language(self.language.code(), &resp.sentence);
                if self.sentence_cache.entries.len() < SENTENCE_CACHE_CAP
                    || self.sentence_cache.entries.contains_key(&ck)
                {
                    let entry = self.sentence_cache.entries.entry(ck).or_default();
                    entry.errors.retain(|x| !(!x.is_grammar && x.word.eq_ignore_ascii_case(clean)));
                    entry.errors.push(CachedSentenceError {
                        is_grammar: false,
                        word: clean.to_string(),
                        suggestion,
                        explanation,
                        rule_name: "stavefeil_case".to_string(),
                        error_word: String::new(),
                        position: 0,
                        top_candidates: vec![],
                    });
                }
                added_casing_error = true;
                cache_dirty = true;
            }

            // Variant candidate generation is deferred until unknown-word
            // ranking has been queued. Doing it here made BERT wait behind
            // the whole grammar-response batch.
            variant_scan_responses.push((
                resp.sentence.clone(),
                resp.paragraph_id.clone(),
                resp.doc_offset,
            ));

            let has_actionable_unknown_words = resp.unknown_words.iter().any(|unk| {
                self.should_surface_unknown_spelling_word(&unk.word, &resp.sentence)
            });
            if (has_actionable_unknown_words || added_casing_error) && !resp.errors.is_empty() {
                log!(
                    "Skipping grammar errors until spelling is resolved: '{}' (errors={} unknown={})",
                    trunc(&resp.sentence, 60),
                    resp.errors.len(),
                    resp.unknown_words.len()
                );
            }

            let sentence_complete = resp.sentence.ends_with('.') || resp.sentence.ends_with('!')
                || resp.sentence.ends_with('?') || resp.sentence.ends_with(':');
            if !resp.errors.is_empty()
                && sentence_complete
                && !has_actionable_unknown_words
                && !added_casing_error
            {
                // Shown after the loop. When a known word is still being
                // compared with its spelling variants, they wait for that
                // answer (see release_held_grammar).
                self.held_grammar.push(HeldGrammar {
                    sentence: resp.sentence.clone(),
                    paragraph_id: resp.paragraph_id.clone(),
                    doc_offset: resp.doc_offset,
                    route_key: resp.route_key.clone(),
                    errors: resp.errors.clone(),
                    waited: false,
                });
            }

            // Handle unknown words (spelling errors) — from check_sentence_full.
            //
            // The underline is painted as soon as the word is known to be
            // unknown. The suggestion stays empty until BERT ranks candidates,
            // so the user never sees a transient ortho-first guess such as
            // "fiska" for "fiskk". The `actor` borrow keeps `self` immutable
            // for the duration of the while-loop, so we queue the deferred
            // work here and process it after the loop ends.
            let mut unknown_items: Vec<(String, usize, Vec<String>)> = resp.unknown_words.iter()
                .map(|unk| {
                    let display_word = word_token_at_position(&resp.sentence, &unk.word, unk.position)
                        .unwrap_or_else(|| unk.word.clone());
                    (display_word, unk.position, unk.spelling_suggestions.clone())
                })
                .collect();
            let mut unknown_lowers: std::collections::HashSet<String> = unknown_items.iter()
                .map(|(word, _, _)| word.to_lowercase())
                .collect();
            let mut token_position = 0usize;
            for token in resp.sentence.split_whitespace() {
                let clean = clean_word_token(token);
                if clean.is_empty() {
                    continue;
                }
                let lower = clean.to_lowercase();
                if !unknown_lowers.contains(&lower)
                    && self.should_force_cased_unknown_spelling(clean, &resp.sentence)
                {
                    unknown_lowers.insert(lower);
                    unknown_items.push((clean.to_string(), token_position, Vec::new()));
                }
                token_position += 1;
            }

            for (unk_word, unk_position, fuzzy_fallback) in unknown_items {
                if !self.should_surface_unknown_spelling_word(&unk_word, &resp.sentence)
                    && !self.should_force_cased_unknown_spelling(&unk_word, &resp.sentence)
                {
                    continue;
                }

                let unk_word_lower = unk_word.to_lowercase();
                let already_displayed = self.writing_errors.iter().any(|e| {
                    e.word.to_lowercase() == unk_word_lower
                        && e.position == unk_position
                        && !e.ignored
                        && same_sentence_occurrence(
                            &e.paragraph_id, &e.sentence_context, e.doc_offset,
                            &resp.paragraph_id, &resp.sentence, resp.doc_offset,
                        )
                });
                let already_pending = self.pending_spelling_bert.iter().any(|p| {
                    p.deferred_push.as_ref().map_or(false, |d| {
                        d.word.to_lowercase() == unk_word_lower
                            && d.position == unk_position
                            && same_sentence_occurrence(
                                &d.paragraph_id, &d.sentence, d.doc_offset,
                                &resp.paragraph_id, &resp.sentence, resp.doc_offset,
                            )
                    })
                });
                let already_in_queue = unknown_words_to_rank.iter().any(|(d, _): &(DeferredSpellingPush, _)| {
                    d.word.to_lowercase() == unk_word_lower
                        && d.position == unk_position
                        && same_sentence_occurrence(
                            &d.paragraph_id, &d.sentence, d.doc_offset,
                            &resp.paragraph_id, &resp.sentence, resp.doc_offset,
                        )
                });
                if already_pending || already_in_queue {
                    // Verdict for this word is in flight for an earlier text
                    // of the sentence — we can't complete this entry now.
                    // Bump pending with no matching decrement so the entry
                    // never replays half a verdict; the next fresh check of
                    // this sentence will rebuild it. This must win over
                    // `already_displayed`: unknown words are underlined
                    // immediately with an empty suggestion while BERT ranks.
                    if let Some(e) = self.sentence_cache.entries
                        .get_mut(&sentence_cache_key_for_language(self.language.code(), &resp.sentence))
                    {
                        e.pending += 1;
                        cache_dirty = true;
                    }
                    continue;
                }
                let displayed_ranked = self.writing_errors.iter().any(|e| {
                    matches!(e.category, ErrorCategory::Spelling)
                        && e.word.to_lowercase() == unk_word_lower
                        && e.position == unk_position
                        && !e.ignored
                        && !e.suggestion.trim().is_empty()
                        && same_sentence_occurrence(
                            &e.paragraph_id, &e.sentence_context, e.doc_offset,
                            &resp.paragraph_id, &resp.sentence, resp.doc_offset,
                        )
                });
                if already_displayed && displayed_ranked {
                    // The word won't be re-queued for BERT (its verdict was
                    // computed when an earlier prefix of this sentence was
                    // checked) — but THIS sentence's cache entry still needs
                    // the full verdict. Copy it from the displayed error.
                    // An early dictionary underline with an empty suggestion
                    // still falls through so ranking can start.
                    let src = self.writing_errors.iter().find(|e| {
                        matches!(e.category, ErrorCategory::Spelling)
                            && e.word.to_lowercase() == unk_word_lower
                            && e.position == unk_position
                            && !e.ignored
                    }).map(|e| (e.word.clone(), e.suggestion.clone(), e.explanation.clone(),
                                e.rule_name.clone(), e.top_candidates.clone()));
                    if let Some((w, sug, expl, rule, top)) = src {
                        if let Some(entry) = self.sentence_cache.entries
                            .get_mut(&sentence_cache_key_for_language(self.language.code(), &resp.sentence))
                        {
                            entry.errors.retain(|x| {
                                !(!x.is_grammar
                                    && x.position == unk_position
                                    && x.word.eq_ignore_ascii_case(&w))
                            });
                            entry.errors.push(CachedSentenceError {
                                is_grammar: false,
                                word: w,
                                suggestion: sug,
                                explanation: expl,
                                rule_name: rule,
                                error_word: String::new(),
                                position: unk_position,
                                top_candidates: top,
                            });
                            cache_dirty = true;
                        }
                    }
                    continue;
                }

                let explanation = self.language.ui_word_not_in_dict(&unk_word);
                let deferred = DeferredSpellingPush {
                    word: unk_word,
                    sentence: resp.sentence.to_string(),
                    paragraph_id: resp.paragraph_id.clone(),
                    doc_offset: resp.doc_offset,
                    position: unk_position,
                    explanation,
                };
                unknown_words_to_rank.push((deferred, fuzzy_fallback));
            }
            // (The cache entry for this response was created/reset right
            // after the stale guards; empty entry = clean sentence.)

            // Stale underlines from previous sessions are cleared at app startup
            // via AppleScript (set underline of font to underline none).
        }

        // Now the actor borrow is released — underline unknown words
        // immediately, then fire one SpellingFull request per unknown word
        // to the BERT worker. Known-word variant checks run after that so
        // real typos are ranked first. If BERT isn't ready we fall back to
        // the grammar checker's fuzzy suggestion.
        let user_dict_words_snapshot: Vec<String> = self.user_dict.as_ref()
            .map(|ud| ud.list_words()).unwrap_or_default();
        let doc_word_counts_snapshot = self.doc_word_counts.clone();
        let mut painted_unknown_word = false;
        // Paint every underline in this batch before ranking starts, so a
        // slow CPU is not busy with BERT while the first marks are still
        // waiting to be drawn.
        for (deferred, _) in &unknown_words_to_rank {
            if self.push_unranked_spelling_error(deferred) {
                painted_unknown_word = true;
            }
        }
        if painted_unknown_word {
            self.sync_error_underlines();
        }
        for (deferred, fuzzy_fallback) in unknown_words_to_rank {
            let mut request_id_opt: Option<bert_worker::RequestId> = None;
            if self.bert_ready {
                if let Some(worker) = &mut self.bert_worker {
                    let id = worker.send(|id| bert_worker::BertRequest::SpellingFull {
                        id,
                        word: deferred.word.clone(),
                        sentence: deferred.sentence.clone(),
                        doc_word_counts: doc_word_counts_snapshot.clone(),
                        user_dict_words: user_dict_words_snapshot.clone(),
                    });
                    request_id_opt = Some(id);
                }
            }
            if let Some(request_id) = request_id_opt {
                // Sentence-cache entry can't replay until this word's BERT
                // result lands — handle_spelling_bert_response decrements.
                if let Some(e) = self.sentence_cache.entries.get_mut(
                    &sentence_cache_key_for_language(self.language.code(), &deferred.sentence)
                ) {
                    e.pending += 1;
                    cache_dirty = true;
                }
                self.pending_spelling_bert.push(PendingSpellingBert {
                    request_id,
                    queued_at: Instant::now(),
                    error_idx_word: deferred.word.to_lowercase(),
                    error_doc_offset: deferred.doc_offset,
                    // Ortho scores are computed on the worker; main thread
                    // doesn't see them. handle_spelling_bert_response only
                    // uses the BERT-scored result so this is fine empty.
                    candidates: Vec::new(),
                    route_key: self.manager.active_route_key.clone(),
                    deferred_push: Some(deferred.clone()),
                });
                log!("  immediate spelling underline: '{}' (waiting for BERT rank, id={})",
                     deferred.word, request_id);
            } else {
                if !self.bert_ready && self.startup_rx.is_some() {
                    log!(
                        "  Spelling deferred while BERT loads: '{}' (will rescan when ready)",
                        deferred.word
                    );
                    if let Some(e) = self.sentence_cache.entries.get_mut(
                        &sentence_cache_key_for_language(self.language.code(), &deferred.sentence)
                    ) {
                        e.pending += 1;
                        cache_dirty = true;
                    }
                    continue;
                }
                let pipeline_fallback: Vec<String> = self.analyzer.as_ref()
                    .map(|analyzer| {
                        spelling_scorer::find_candidates_pipeline(
                            analyzer,
                            self.compound_fst.as_deref(),
                            self.wordfreq.as_deref(),
                            &user_dict_words_snapshot,
                            &doc_word_counts_snapshot,
                            &deferred.word.to_lowercase(),
                            &deferred.sentence,
                            &*self.language,
                        )
                        .into_iter()
                        .map(|(candidate, _)| candidate)
                        .collect()
                    })
                    .unwrap_or_default();
                let fallback_words = if pipeline_fallback.is_empty() {
                    fuzzy_fallback
                } else {
                    pipeline_fallback
                };
                let best = apply_original_initial_case(
                    &fallback_words.first().cloned().unwrap_or_default(),
                    &deferred.word,
                );
                let top5: Vec<String> = fallback_words.iter().skip(1).take(5).cloned().collect();
                if self.is_cross_language_spelling_token(&deferred.word, &deferred.sentence) {
                    log!(
                        "spelling fallback: suppressing '{}' after cross-language recheck",
                        deferred.word
                    );
                    continue;
                }
                log!("  Spelling (no BERT): '{}' → '{}'", deferred.word, best);
                if let Some(existing) = self.writing_errors.iter_mut().find(|e| {
                    !e.ignored && Self::spelling_error_matches_deferred(e, &deferred)
                }) {
                    existing.suggestion = best.clone();
                    existing.top_candidates = top5.clone();
                    self.cache_sentence_spelling(&deferred.sentence, CachedSentenceError {
                        is_grammar: false,
                        word: deferred.word.clone(),
                        suggestion: best,
                        explanation: deferred.explanation.clone(),
                        rule_name: "stavefeil".to_string(),
                        error_word: String::new(),
                        position: deferred.position,
                        top_candidates: top5,
                    });
                    continue;
                }
                self.writing_errors.push(WritingError {
                    category: ErrorCategory::Spelling,
                    word: deferred.word.clone(),
                    suggestion: best.clone(),
                    explanation: deferred.explanation.clone(),
                    rule_name: "stavefeil".to_string(),
                    sentence_context: deferred.sentence.clone(),
                    doc_offset: deferred.doc_offset,
                    position: deferred.position,
                    ignored: false,
                    word_doc_start: 0, word_doc_end: 0, underlined: false, pinned: false,
                    paragraph_id: deferred.paragraph_id.clone(),
                    error_word: String::new(),
                    top_candidates: top5.clone(),
                });
                self.cache_sentence_spelling(&deferred.sentence, CachedSentenceError {
                    is_grammar: false,
                    word: deferred.word.clone(),
                    suggestion: best,
                    explanation: deferred.explanation.clone(),
                    rule_name: "stavefeil".to_string(),
                    error_word: String::new(),
                    position: deferred.position,
                    top_candidates: top5,
                });
                for b in &self.manager.bridges {
                    b.underline_word(&deferred.word, &deferred.paragraph_id, "#FF0000");
                }
            }
        }
        for (sentence, paragraph_id, doc_offset) in variant_scan_responses {
            let mut seen_variant_words = std::collections::HashSet::new();
            let mut added_known_variant_check = false;
            for token in sentence.split_whitespace() {
                let clean = clean_word_token(token);
                if clean.is_empty() {
                    continue;
                }
                let clean_lower = clean.to_lowercase();
                if !seen_variant_words.insert(clean_lower.clone()) {
                    continue;
                }
                if !self.bert_ready {
                    continue;
                }
                let active_route_key = self.manager.active_route_key.clone();
                if self.is_recent_spell_replacement_output(
                    &active_route_key,
                    clean,
                    &paragraph_id,
                    doc_offset,
                ) {
                    log!(
                        "Skipping known-word variant dispatch for Spell replacement echo: '{}' para='{}' offset={}",
                        clean,
                        trunc(&paragraph_id, 10),
                        doc_offset,
                    );
                    continue;
                }
                let variants = self.spelling_variants_for_suppressed_token(clean, &sentence);
                if variants.is_empty() {
                    continue;
                }
                let already_displayed = self.writing_errors.iter().any(|e| {
                    e.word.eq_ignore_ascii_case(clean)
                        && !e.ignored
                        && same_sentence_occurrence(
                            &e.paragraph_id, &e.sentence_context, e.doc_offset,
                            &paragraph_id, &sentence, doc_offset,
                        )
                });
                let already_pending = self.pending_consonant_bert.iter().any(|pending| {
                    pending.word.eq_ignore_ascii_case(&clean_lower)
                        && pending.sentence_ctx == sentence
                        && pending.doc_offset == doc_offset
                });
                let already_queued = known_variant_checks_to_send.iter().any(|(word, _, queued_sentence, queued_paragraph, queued_offset)| {
                    word.eq_ignore_ascii_case(&clean_lower)
                        && queued_sentence == &sentence
                        && queued_paragraph == &paragraph_id
                        && *queued_offset == doc_offset
                });
                if already_displayed || already_pending || already_queued {
                    continue;
                }

                log!(
                    "known-word spelling variant check: '{}' variants={:?}",
                    clean_lower,
                    variants
                );
                known_variant_checks_to_send.push((
                    clean_lower,
                    variants,
                    sentence.clone(),
                    paragraph_id.clone(),
                    doc_offset,
                ));
                added_known_variant_check = true;
            }
            if added_known_variant_check {
                if let Some(held) = self.held_grammar.iter_mut().find(|held| {
                    same_sentence_occurrence(
                        &held.paragraph_id, &held.sentence, held.doc_offset,
                        &paragraph_id, &sentence, doc_offset,
                    )
                }) {
                    if !held.waited {
                        held.waited = true;
                        let ck = sentence_cache_key_for_language(self.language.code(), &sentence);
                        if let Some(entry) = self.sentence_cache.entries.get_mut(&ck) {
                            entry.pending += 1;
                            cache_dirty = true;
                        }
                    }
                }
            }
        }
        for (word, variants, sentence, paragraph_id, doc_offset) in known_variant_checks_to_send {
            self.send_consonant_bert(&word, variants, &sentence, &paragraph_id, doc_offset);
        }
        // Variant checks are queued above, so held grammar for those sentences
        // stays waiting until BERT answers. Sentences with no pending check
        // can show their grammar errors now.
        self.release_held_grammar();
        if painted_unknown_word {
            self.sync_error_underlines();
        }
        if cache_dirty {
            save_sentence_cache(&self.sentence_cache);
        }

        if t_poll_start.elapsed().as_millis() > 5 {
            log!("poll_grammar_responses took {:?}", t_poll_start.elapsed());
        }
    }

    /// Sync red wavy underlines in Word with current writing errors.
    /// - Computes word positions for new errors (word_doc_start/end == 0)
    /// - Applies underline for errors not yet marked
    /// - Clears underline for ignored/removed errors
    fn sync_error_underlines(&mut self) {
        // Compute positions for errors that don't have them yet
        for e in &mut self.writing_errors {
            if e.word_doc_start == 0 && e.word_doc_end == 0 && !e.ignored {
                // For spelling errors, word = the misspelled word
                // For grammar errors, word = whole sentence — extract error word from explanation
                if matches!(e.category, ErrorCategory::SentenceBoundary) {
                    // Underline the whole sentence for boundary errors
                    e.word_doc_start = e.doc_offset;
                    e.word_doc_end = e.doc_offset + e.word.chars().count();
                    log!("Underline: sentence boundary {}..{} for '{}'",
                        e.word_doc_start, e.word_doc_end, trunc(&e.word, 50));
                } else if matches!(e.category, ErrorCategory::Spelling) {
                    // Spelling: underline just the misspelled word
                    let (s, end) = find_word_doc_range_at_position(
                        &e.word,
                        &e.sentence_context,
                        e.doc_offset,
                        Some(e.position),
                    );
                    e.word_doc_start = s;
                    e.word_doc_end = end;
                    log!("Underline: spelling range {}..{} for '{}' in '{}'",
                        s, end, e.word, trunc(&e.sentence_context, 50));
                } else {
                    // Grammar/consonant: underline the whole sentence
                    e.word_doc_start = e.doc_offset;
                    e.word_doc_end = e.doc_offset + e.sentence_context.chars().count();
                    log!("Underline: grammar range {}..{} for '{}'",
                        e.word_doc_start, e.word_doc_end, trunc(&e.sentence_context, 50));
                }
            }
        }

        // Apply underlines for new errors, clear for ignored ones
        for e in &mut self.writing_errors {
            if e.ignored && e.underlined {
                // Error was ignored — remove underline
                if !e.paragraph_id.is_empty() {
                    self.manager.clear_underline_word(&e.word, &e.paragraph_id);
                } else if e.word_doc_start < e.word_doc_end {
                    self.manager.clear_error_underline(e.word_doc_start, e.word_doc_end);
                }
                e.underlined = false;
            } else if !e.ignored && !e.underlined && !e.word.is_empty() {
                let mut marked = false;
                if !e.paragraph_id.is_empty() {
                    // Try Mac Add-in path first: underline using word + paragraph ID
                    let color = match e.category {
                        ErrorCategory::Spelling => "#FF0000",
                        ErrorCategory::Grammar => "#0000FF",
                        ErrorCategory::SentenceBoundary => "#0000FF",
                    };
                    marked = self.manager.underline_word(&e.word, &e.paragraph_id, color);
                    if marked {
                        log!("Underline: word='{}' para={} rule={} color={} ok={}",
                            e.word, trunc(&e.paragraph_id, 10), e.rule_name, color, marked);
                    }
                }
                // Fallback: Windows COM path using character range
                if !marked && e.word_doc_start < e.word_doc_end {
                    let ul_color = match e.category {
                        ErrorCategory::Spelling => bridge::ErrorUnderlineColor::Red,
                        _ => bridge::ErrorUnderlineColor::Blue,
                    };
                    marked = self.manager.mark_error_underline(e.word_doc_start, e.word_doc_end, ul_color);
                    // Apps without underline support (Notepad, browsers) fail
                    // here on every frame; only log the successes.
                    if marked {
                        log!("Underline: range {}..{} for '{}' rule={} color={:?}",
                            e.word_doc_start, e.word_doc_end, trunc(&e.word, 30), e.rule_name,
                            match ul_color { bridge::ErrorUnderlineColor::Red => "red", _ => "blue" });
                    }
                }
                e.underlined = marked;
            }
        }
    }

    fn sync_embeddings(&mut self) {
        if self.last_embedding_sync.elapsed() < self.embedding_sync_interval {
            return;
        }
        self.last_embedding_sync = Instant::now();

        if let Some(store) = self.embedding_store.as_mut().and_then(|s| Arc::get_mut(s)) {
            if let Some(doc_text) = self.manager.read_document_context() {
                // split_sentences only returns complete sentences (ending .!?)
                // so partial/in-progress sentences are never embedded.
                let sentences = split_sentences(&doc_text);
                match store.sync_sentences(&sentences) {
                    Ok(n) if n > 0 => {
                        eprintln!("Embedded {} new sentences ({} total):", n, sentences.len());
                        for s in &sentences {
                            eprintln!("  '{}'", s);
                        }
                        // New embeddings available — force re-completion so topic boost applies
                        self.last_completed_prefix.clear();
                        self.last_dispatched_sentence.clear();
                        self.cached_forward = None;
                        self.cached_right_column = None;
                        self.cached_mtag_supplement = None;
                    }
                    Err(e) => eprintln!("Embedding sync error: {}", e),
                    _ => {}
                }
            }
        }
    }

    fn run_completion(&mut self) {
        let prefix = extract_prefix(&self.context.word);

        // No prefix and no masked context → nothing to do
        if prefix.is_empty() && self.context.masked_sentence.is_none() {
            self.completions.clear();
            self.open_completions.clear();
            return;
        }

        // Build a cache key from prefix + masked sentence
        let cache_key = if prefix.is_empty() {
            format!("__noprefix__{}", self.context.masked_sentence.as_deref().unwrap_or(""))
        } else {
            prefix.to_string()
        };
        if cache_key == self.last_completed_prefix {
            return;
        }
        self.last_completed_prefix = cache_key;
        let t_total = Instant::now();

        // Fill-in-the-blank completions are handled by the background completion thread.
        // This function only handles the legacy complete_word path (no masked sentence).
        if self.context.masked_sentence.is_some() {
            return;
        }

        // Legacy complete_word path (no masked sentence)

        // Build context and run completion (borrows checker immutably for has_word)
        let raw_results = {
            let fallback_fn: Option<Box<dyn Fn(&str) -> bool + '_>> = self.analyzer.as_ref().map(|a| {
                let a = Arc::clone(a);
                Box::new(move |w: &str| a.has_word(w)) as Box<dyn Fn(&str) -> bool>
            });
            let fallback_ref: Option<&dyn Fn(&str) -> bool> = fallback_fn.as_ref().map(|b| b.as_ref());
            let prefix_fn: Option<Box<dyn Fn(&str, usize) -> Vec<String> + '_>> = self.analyzer.as_ref().map(|a| {
                let a = Arc::clone(a);
                Box::new(move |p: &str, limit: usize| a.prefix_lookup(p, limit)) as Box<dyn Fn(&str, usize) -> Vec<String>>
            });
            let prefix_ref: Option<&dyn Fn(&str, usize) -> Vec<String>> = prefix_fn.as_ref().map(|b| b.as_ref());

            #[allow(unreachable_code)]
            if false {
                // Legacy complete_word path disabled — BERT model owned by worker thread
                let model: &mut Model = unreachable!();
                let pi = self.prefix_index.as_ref().unwrap();
                let ctx = {
                    let sentence = &self.context.sentence;
                    let sentence_ctx = sentence.strip_suffix(prefix).unwrap_or(sentence).trim_end();
                    if let Some(doc_text) = self.manager.read_document_context() {
                        let doc_trimmed = doc_text.trim_end();
                        doc_trimmed
                            .strip_suffix(prefix)
                            .unwrap_or(doc_trimmed)
                            .trim_end()
                            .to_string()
                    } else {
                        sentence_ctx.to_string()
                    }
                };

                // Quality controls BPE extension depth and candidate count
                // 0: single-token only (~200ms), 1: 1 step (~800ms), 2: full (~2s)
                let (top_n, max_steps) = completion_search_budget(self.quality);

                let t_bert = Instant::now();
                match complete_word(
                    &mut *model,
                    ctx.as_str(),
                    prefix,
                    pi,
                    self.baselines.as_deref(),
                    self.wordfreq.as_deref(),
                    fallback_ref,
                    prefix_ref,
                    self.embedding_store.as_deref(),
                    1.0,   // pmi_weight
                    10.0,  // topic_boost
                    top_n,
                    max_steps,
                ) {
                    Ok(results) => {
                        let bert_ms = t_bert.elapsed().as_millis();
                        Some((results, ctx, bert_ms))
                    }
                    Err(e) => {
                        eprintln!("Completion error: {}", e);
                        self.completions.clear();
            self.open_completions.clear();
                        None
                    }
                }
            } else {
                None
            }
        };

        if let Some((results, ctx, bert_ms)) = raw_results {
            if self.grammar_completion {
                // Filter BERT candidates through the grammar actor's
                // `check_sentences_batch` (a single round-trip). When the actor
                // existed but this call was missing, candidates like "teksta"
                // (definite feminine noun after "en") slipped past — the rule
                // `ubestemt_artikkel_bestemt_substantiv` fires in standalone
                // tests but never got a chance to filter completions.
                if let Some(actor) = &self.grammar_actor {
                    let last_sent_start = ctx
                        .rfind(|c: char| ".!?".contains(c))
                        .map(|i| i + 1)
                        .unwrap_or(0);
                    let last_fragment = ctx[last_sent_start..].trim().to_string();

                    let test_sentences: Vec<String> = results
                        .iter()
                        .map(|c| format!("{} {}.", last_fragment, c.word))
                        .collect();
                    let errors_per = actor.check_sentences_batch(&test_sentences);

                    // Use the existing grammar_filter helper for its
                    // suggestion-injection logic ("trener" → "trene" after
                    // "å"). We back its FnMut with the precomputed batch
                    // results, falling back to fresh sync calls for the
                    // small number of suggestion rechecks.
                    let mut batch_idx = 0;
                    let actor_ref = actor;
                    let last_fragment_for_check = last_fragment.clone();
                    let mut check_fn = move |sentence: &str| -> GrammarCheckResult {
                        let errs = if batch_idx < test_sentences.len()
                            && test_sentences[batch_idx] == sentence
                        {
                            let e = errors_per[batch_idx].clone();
                            batch_idx += 1;
                            e
                        } else {
                            actor_ref.check_sentence_sync(sentence)
                        };
                        let _ = &last_fragment_for_check;
                        GrammarCheckResult {
                            ok: errs.is_empty(),
                            suggestions: errs.into_iter().map(|e| e.suggestion).collect(),
                        }
                    };
                    self.completions = grammar_filter(&results, &ctx, prefix, &mut check_fn, 5);
                } else {
                    self.completions = results.into_iter().take(5).collect();
                }
            } else {
                let total_ms = t_total.elapsed().as_millis();
                eprintln!("complete '...{}' bert={}ms total={}ms -> {}",
                    prefix, bert_ms, total_ms,
                    results.iter().map(|c| format!("{}({:.1})", c.word, c.score)).collect::<Vec<_>>().join(", "));
                self.completions = results.into_iter().take(5).collect();
            }
        }
    }

    fn return_focus_to_app(&self) {
        if let Some(handle) = self.app_handle {
            self.platform.set_foreground(handle);
        }
    }
}

/// Try splitting an unknown word into a function word + remainder.
/// Returns "til butikken" for "tilbutikken", "i morgen" for "imorgen", etc.
/// Only splits after known prepositions/adverbs/conjunctions — these never
/// form legitimate compounds, so if the remainder is a dictionary word,
/// the split is correct.
/// Find the first word that differs between two sentences.
fn find_diff_word(original: &str, corrected: &str) -> String {
    let orig_words: Vec<&str> = original.split_whitespace().collect();
    let corr_words: Vec<&str> = corrected.split_whitespace().collect();
    for (o, c) in orig_words.iter().zip(corr_words.iter()) {
        if o.to_lowercase() != c.to_lowercase() {
            return o.trim_matches(|c: char| c.is_ascii_punctuation()).to_string();
        }
    }
    // Length differs — last word of shorter
    if orig_words.len() != corr_words.len() {
        if let Some(w) = orig_words.last().or(corr_words.last()) {
            return w.trim_matches(|c: char| c.is_ascii_punctuation()).to_string();
        }
    }
    original.split_whitespace().next().unwrap_or(original).to_string()
}

/// Generate single↔double consonant variants of a word.
/// "spile" → ["spille"], "balle" → ["bale"], "skinn" → ["skin"], etc.
fn consonant_variants(word: &str) -> Vec<String> {
    let chars: Vec<char> = word.chars().collect();
    let mut variants = Vec::new();
    let consonants = "bcdfghjklmnpqrstvwxz";

    // Try doubling each single consonant
    for i in 0..chars.len() {
        if consonants.contains(chars[i]) {
            // Only double if not already doubled
            if i + 1 >= chars.len() || chars[i + 1] != chars[i] {
                let mut v: Vec<char> = chars.clone();
                v.insert(i + 1, chars[i]);
                variants.push(v.into_iter().collect());
            }
        }
    }

    // Try removing one from each double consonant
    for i in 0..chars.len().saturating_sub(1) {
        if chars[i] == chars[i + 1] && consonants.contains(chars[i]) {
            let mut v: Vec<char> = chars.clone();
            v.remove(i + 1);
            variants.push(v.into_iter().collect());
        }
    }

    variants
}

/// Split text into sentences for embedding.
/// Replace first occurrence of a word (whole word match) in a sentence.
pub(crate) fn replace_word_at_position(sentence: &str, word: &str, replacement: &str) -> String {
    let words: Vec<&str> = sentence.split_whitespace().collect();
    let mut result = Vec::new();
    let mut replaced = false;
    for w in &words {
        let clean = w.trim_matches(|c: char| c.is_ascii_punctuation() || c == '«' || c == '»');
        if !replaced && clean.eq_ignore_ascii_case(word) {
            // Preserve trailing punctuation
            let suffix: String = w.chars().rev().take_while(|c| c.is_ascii_punctuation()).collect::<String>().chars().rev().collect();
            result.push(format!("{}{}", replacement, suffix));
            replaced = true;
        } else {
            result.push(w.to_string());
        }
    }
    result.join(" ")
}

fn addin_change_matches_expected_replacement(
    previous: &str,
    current: &str,
    find: &str,
    replacement: &str,
) -> bool {
    replace_word_at_position(previous, find, replacement).trim_end() == current.trim_end()
}

/// Remove first occurrence of a word from a sentence.
fn remove_word_from_sentence(sentence: &str, word: &str) -> String {
    let words: Vec<&str> = sentence.split_whitespace().collect();
    let mut result = Vec::new();
    let mut removed = false;
    for w in &words {
        let clean = w.trim_matches(|c: char| c.is_ascii_punctuation() || c == '«' || c == '»');
        if !removed && clean.eq_ignore_ascii_case(word) {
            removed = true;
        } else {
            result.push(w.to_string());
        }
    }
    result.join(" ")
}


pub(crate) fn hash_str(s: &str) -> u64 {
    let mut hasher = std::collections::hash_map::DefaultHasher::new();
    s.hash(&mut hasher);
    hasher.finish()
}

fn addin_sentence_hash(paragraph_id: &str, sentence: &str, doc_offset: usize) -> u64 {
    hash_str(&format!("{}|{}|{}", paragraph_id, doc_offset, sentence))
}

fn addin_cursor_just_finished_word(text: &str, cursor_start: Option<usize>) -> bool {
    cursor_start
        .and_then(|cursor| cursor.checked_sub(1))
        .and_then(|index| text.chars().nth(index))
        .is_some_and(|character| character == ' ' || character == '\t')
}

fn addin_sentence_is_current(
    current_hashes: &[u64],
    paragraph_id: &str,
    sentence: &str,
    doc_offset: usize,
) -> bool {
    current_hashes.contains(&addin_sentence_hash(paragraph_id, sentence, doc_offset))
}

fn grammar_response_sentence_hash(
    paragraph_id: &str,
    sentence: &str,
    doc_offset: usize,
) -> u64 {
    addin_sentence_hash(paragraph_id, sentence, doc_offset)
}

fn split_sentences(text: &str) -> Vec<String> {
    split_sentences_with_offsets(text).into_iter().map(|(s, _)| s).collect()
}

/// Split text into sentences, returning each sentence with its character offset in the text.
fn split_sentences_with_offsets(text: &str) -> Vec<(String, usize)> {
    let mut sentences = Vec::new();
    let mut current = String::new();
    let mut start_byte = 0usize; // byte offset of current sentence start
    let mut pos = 0usize; // current byte position
    for c in text.chars() {
        if current.is_empty() || current.chars().all(|ch| ch.is_whitespace()) {
            // Haven't started real content yet — track the start
            if current.is_empty() {
                start_byte = pos;
            }
        }
        current.push(c);
        pos += c.len_utf8();
        if c == '.' || c == '!' || c == '?' {
            let trimmed = current.trim().to_string();
            if !trimmed.is_empty() && trimmed.len() > 5 {
                // Find actual start: skip leading whitespace
                let leading_ws = current.len() - current.trim_start().len();
                let char_offset = text[..start_byte + leading_ws].chars().count();
                sentences.push((trimmed, char_offset));
            }
            current.clear();
            start_byte = pos;
        }
    }
    // Include trailing text without punctuation (e.g. user still typing)
    let trimmed = current.trim().to_string();
    if !trimmed.is_empty() && trimmed.split_whitespace().count() >= 2 {
        let leading_ws = current.len() - current.trim_start().len();
        let char_offset = text[..start_byte + leading_ws].chars().count();
        sentences.push((trimmed, char_offset));
    }
    sentences
}

fn get_screen_size(platform: &dyn platform::PlatformServices) -> (f32, f32) {
    platform.screen_size()
}

fn is_windows_capture_tool(app: &platform::ForegroundApp) -> bool {
    cfg!(target_os = "windows")
        && (app.exe_name.contains("snippingtool")
            || app.exe_name.contains("screenclipping")
            || app.title.to_ascii_lowercase().contains("snipping tool")
            || app.title.to_ascii_lowercase().contains("snip & sketch"))
}

/// Insert thin-space (U+2009) between every pair of letters so the word
/// renders with extra letter spacing — per Zorzi et al. (PNAS 2012), this
/// improves reading speed and reduces errors for dyslexic readers by ~20%.
/// Used only in hover previews; body UI uses default spacing.
/// Color palette shared by the main window, grammar cards, hover tooltips, and
/// the rule-info popup. Four themes are offered because dyslexic readers
/// differ (Irlen Institute guidance: yellow overlay for some, blue for others).
#[derive(Clone, Copy)]
struct Theme {
    /// Panel / window background.
    bg: egui::Color32,
    /// Primary body text (dark gray).
    text: egui::Color32,
    /// Error / wrong / strikethrough color.
    err: egui::Color32,
    /// Correct / accepted / suggestion color.
    ok: egui::Color32,
    /// Info / heading / accent color.
    info: egui::Color32,
    /// Muted / secondary text, icons, separators.
    muted: egui::Color32,
}

fn theme_for(id: u8) -> Theme {
    match id {
        1 => Theme {
            // Havblå — Irlen-inspired blue pastel. Low-contrast calming bg, all
            // accents live on the cool axis except the terracotta error marker.
            bg: egui::Color32::from_rgb(232, 238, 244),
            text: egui::Color32::from_rgb(27, 43, 63),
            err: egui::Color32::from_rgb(177, 69, 72),
            ok: egui::Color32::from_rgb(31, 122, 58),
            info: egui::Color32::from_rgb(31, 75, 143),
            muted: egui::Color32::from_rgb(100, 115, 135),
        },
        2 => Theme {
            // Sval grå — neutral minimal. Office-document feel for users who
            // find cream too warm. Desaturated accents for long sessions.
            bg: egui::Color32::from_rgb(242, 242, 242),
            text: egui::Color32::from_rgb(35, 35, 35),
            err: egui::Color32::from_rgb(165, 64, 64),
            ok: egui::Color32::from_rgb(46, 125, 50),
            info: egui::Color32::from_rgb(63, 81, 181),
            muted: egui::Color32::from_rgb(110, 110, 110),
        },
        3 => Theme {
            // Mørk — dark mode for late sessions. Lighter, saturated accents
            // because dark colors disappear on dark bg; off-white body text to
            // avoid retinal afterglow from pure white.
            bg: egui::Color32::from_rgb(31, 32, 48),
            text: egui::Color32::from_rgb(228, 225, 212),
            err: egui::Color32::from_rgb(240, 138, 134),
            ok: egui::Color32::from_rgb(158, 207, 160),
            info: egui::Color32::from_rgb(143, 180, 249),
            muted: egui::Color32::from_rgb(165, 170, 190),
        },
        _ => Theme {
            // Krem — default; British Dyslexia Association baseline. Tinted
            // cream kills the glare of pure white; brick red + forest green
            // evoke the printed-book / teacher-pen intuition.
            bg: egui::Color32::from_rgb(255, 252, 232),
            text: egui::Color32::from_rgb(34, 34, 34),
            err: egui::Color32::from_rgb(200, 50, 46),
            ok: egui::Color32::from_rgb(0, 130, 60),
            info: egui::Color32::from_rgb(30, 70, 150),
            muted: egui::Color32::from_rgb(120, 120, 120),
        },
    }
}

fn letter_spaced(word: &str) -> String {
    let mut out = String::with_capacity(word.len() * 2);
    let mut first = true;
    for c in word.chars() {
        if !first { out.push('\u{2009}'); }
        out.push(c);
        first = false;
    }
    out
}

fn icon_button(ui: &mut egui::Ui, icon: &str, hover: &str) -> bool {
    // Theme-aware: dark theme gets a dark chip + light glyph; light theme
    // keeps the original white chip + dark stroke. Emoji glyphs (color
    // fonts like 👍) ignore the text color and render natively either way.
    let dark = ui.visuals().dark_mode;
    let (fill, stroke_col, text_col) = if dark {
        (
            egui::Color32::from_rgb(50, 52, 70),
            egui::Color32::from_rgb(120, 125, 145),
            egui::Color32::from_rgb(230, 228, 218),
        )
    } else {
        (
            egui::Color32::WHITE,
            egui::Color32::from_rgb(160, 160, 160),
            egui::Color32::BLACK,
        )
    };
    let btn = egui::Button::new(egui::RichText::new(icon).size(14.0).color(text_col))
        .fill(fill)
        .stroke(egui::Stroke::new(1.0, stroke_col))
        .min_size(egui::vec2(22.0, 20.0));
    let resp = ui.add(btn);
    resp.widget_info(|| egui::WidgetInfo::labeled(egui::WidgetType::Button, true, hover));
    if resp.hovered() {
        ui.ctx().set_cursor_icon(egui::CursorIcon::PointingHand);
    }
    let clicked = response_clicked(ui, &resp, true);
    resp.on_hover_text(hover);
    clicked
}

/// Returns (category, description, examples_wrong, examples_right) for a grammar rule.
fn rule_info(rule_name: &str) -> (&'static str, &'static str, &'static [&'static str], &'static [&'static str]) {
    match rule_name {
        r if r.starts_with("modalverb") => (
            "Modalverb + verbform",
            "Etter modalverb (kan, vil, skal, må, bør) skal verbet stå i infinitiv, ikke i presens eller preteritum.",
            &["Jeg kan spiser.", "Hun vil gikk.", "Vi skal kommer."],
            &["Jeg kan spise.", "Hun vil gå.", "Vi skal komme."],
        ),
        r if r.starts_with("har_") || r == "har_substantiv_som_verb" => (
            "Har/hadde + verbform",
            "Etter «har» eller «hadde» skal verbet stå i perfektum partisipp (har spist, har gått), ikke i presens, preteritum eller infinitiv.",
            &["Jeg har spiser.", "Vi har gikk.", "De har kom.", "Jeg hadde spilet."],
            &["Jeg har spist.", "Vi har gått.", "De har kommet.", "Jeg hadde spilt."],
        ),
        r if r.starts_with("infinitivsmerke") || r == "aa_ikke_verb" => (
            "Infinitivsmerke + verbform",
            "Etter «å» skal verbet stå i infinitiv. Presens eller preteritum etter «å» er feil.",
            &["Jeg liker å spiser.", "Hun prøvde å gikk."],
            &["Jeg liker å spise.", "Hun prøvde å gå."],
        ),
        "og_skal_vaere_aa" => (
            "«og» skal være «å»",
            "Infinitivsmerket «å» forveksles ofte med konjunksjonen «og». Foran et verb i infinitiv skal det stå «å».",
            &["Jeg prøver og spise.", "Hun liker og lese."],
            &["Jeg prøver å spise.", "Hun liker å lese."],
        ),
        "aa_skal_vaere_og" => (
            "«å» skal være «og»",
            "Konjunksjonen «og» forveksles ofte med infinitivsmerket «å». Mellom to sideordnede ledd skal det stå «og».",
            &["Jeg å du.", "Brød å smør."],
            &["Jeg og du.", "Brød og smør."],
        ),
        r if r.starts_with("ubestemt_artikkel") => (
            "Ubestemt artikkel + bestemt substantiv",
            "Etter ubestemt artikkel (en, ei, et) skal substantivet stå i ubestemt form.",
            &["en bilen", "et huset"],
            &["en bil", "et hus"],
        ),
        r if r.starts_with("artikkel_kjoenn") => (
            "Feil kjønn på artikkel",
            "Artikkelen må ha samme kjønn som substantivet. Hankjønn: en, hunkjønn: ei/en, intetkjønn: et.",
            &["en hus", "et bil"],
            &["et hus", "en bil"],
        ),
        r if r.starts_with("dem_som_subjekt") => (
            "«dem» brukt som subjekt",
            "«Dem» er objektsform. Som subjekt skal man bruke «de».",
            &["Dem spiser.", "Dem er fine."],
            &["De spiser.", "De er fine."],
        ),
        r if r.starts_with("dobbel_bestemthet") => (
            "Dobbel bestemthet",
            "I bokmål bruker man vanligvis dobbel bestemthet: bestemt artikkel + bestemt substantiv. Men noen dialekter dropper den ene.",
            &["den bil", "det hus"],
            &["den bilen", "det huset"],
        ),
        r if r.contains("samsvar") => (
            "Samsvarsbøyning",
            "Adjektivet må bøyes i samsvar med substantivet i kjønn og tall.",
            &["en stor hus", "et rød bil"],
            &["et stort hus", "en rød bil"],
        ),
        r if r.starts_with("eiendomsord") => (
            "Feil kjønn på eiendomsord",
            "Eiendomsordet (min, din, sin, etc.) må bøyes i samsvar med substantivets kjønn.",
            &["min hus", "mitt bil"],
            &["mitt hus", "min bil"],
        ),
        _ => (
            "Grammatikkregel",
            "Setningen har en grammatisk feil som ble oppdaget av grammatikksjekken.",
            &[],
            &[],
        ),
    }
}

fn rule_color(rule_name: &str) -> egui::Color32 {
    match rule_name {
        "saerskrivingsfeil" => egui::Color32::from_rgb(220, 50, 50),
        name if name.starts_with("modalverb") => egui::Color32::from_rgb(200, 120, 0),
        name if name.starts_with("dobbelbestemmelse") => egui::Color32::from_rgb(0, 140, 180),
        name if name.contains("samsvar") => egui::Color32::from_rgb(140, 80, 200),
        _ => egui::Color32::from_rgb(180, 130, 0),
    }
}

impl eframe::App for ContextApp {
    #[cfg(target_os = "macos")]
    fn logic(&mut self, ctx: &egui::Context, _frame: &mut eframe::Frame) {
        // eframe skips update when Settings completely covers the toolbar.
        // Submit only the independent native child pass here. An embedded
        // window would paint into the hidden parent and must wait for update.
        if !ctx.embed_viewports() && ctx.input(|i| i.viewport().visible() == Some(false)) {
            self.render_settings_window(ctx);
        }
    }

    // eframe 0.34 requires `ui` but still calls the deprecated `update`
    // right before it — all rendering stays in `update` (Context-based
    // panels). Migrating to the root-Ui API is 0.35 work.
    fn ui(&mut self, _ui: &mut egui::Ui, _frame: &mut eframe::Frame) {}

    fn update(&mut self, ctx: &egui::Context, _frame: &mut eframe::Frame) {
        // App-switch detection runs unconditionally at the very top of every frame,
        // before any processing or drawing, so stale errors are cleared immediately.
        {
            let fg = self.platform.foreground_app();
            let kind = self.platform.classify_app(&fg);
            let now_browser = kind == platform::AppKind::Browser;
            let now_word = kind == platform::AppKind::Word;
            let now_our_app = kind == platform::AppKind::OurApp;
            let now_known_external = !now_our_app && fg.pid != 0;
            let now_writing_surface =
                now_known_external && (now_browser || self.platform.is_writing_app(&fg));

            if now_writing_surface {
                self.last_external_layout_app = fg.clone();
            }

            if unsupported_foreground_suspends_writing_context(
                now_our_app,
                now_writing_surface,
                now_known_external,
            ) {
                self.suspend_writing_context_for_unsupported_app();
            }

            // Cross-app switch: clear the visible document state immediately.
            // Errors and suggestions belong to the app/document that produced
            // them; keeping them while Slack/Notes/Word focus changes makes
            // stale syntax cards appear over the new writing surface.
            //
            // Skip when transitioning TO our own window so brief clicks on
            // Spell don't blow away the active state.
            if now_known_external
                && self.prev_fg_pid != 0
                && fg.pid != self.prev_fg_pid
            {
                // Drop volatile per-app cache (next-word completions, cursor
                // context cache) so the new app's bulb panel starts fresh.
                log!(
                    "App switch: pid {} → {} (kind={:?})",
                    self.prev_fg_pid, fg.pid, kind
                );
                self.context = Default::default();
                self.completions.clear();
                self.open_completions.clear();
                self.last_completed_prefix.clear();
                self.last_dispatched_sentence.clear();
                self.dispatched_key.clear();
                self.cached_forward = None;
                self.cached_right_column = None;
                self.cached_mtag_supplement = None;
                self.selected_completion = None;
                self.last_caret_pos = None;
                // Non-writing hops (Slack, taskbar, Explorer) keep the last
                // writing route so the same editor can be restored. Visible
                // errors are suspended separately. A real writing-surface
                // switch still drops the route.
                if pid_switch_clears_writing_route(now_writing_surface) {
                    self.manager.clear_context();
                }
                self.manager.last_user_was_browser = now_browser;

                // Per-app error isolation: each writing app's errors are
                // scoped to that app, so a switch to a *different* writing
                // surface drops the previous app's errors and paragraph
                // cache. Without this, paragraph_texts entries from Slack
                // (paragraph_id "ax:N") collide with Notes' "ax:N" or
                // accumulate alongside Word's uniqueLocalId entries, so
                // /errors keeps growing across apps and the Tips badge
                // shows stale counts from a previous app.
                // Browser is intentionally exempt: the existing
                // suppress_errors mechanism hides Word state during a
                // Safari/Chrome detour so the user can tab back without
                // losing it. Going FROM Browser TO a writing app still
                // clears (we don't know if user was bouncing or moving on).
                // Treat browser as a writing surface too. Previously this
                // was `entering_writing_app && !leaving_browser` — i.e.
                // skip the clear on browser↔writing-app transitions to
                // preserve Word state during a Safari detour. In practice
                // that exemption leaked stale state across apps both ways:
                //
                //   - Word → Browser: Word's writing_errors + last_doc_text
                //     persisted into Browser, so the pencil panel showed
                //     Word's errors while the user typed in Gmail.
                //   - Browser → Word: Browser's last_doc_text (e.g. a
                //     Reddit comment) kept being re-processed under Word's
                //     bridge until the user cleared all text in Word.
                //
                // Reported 2026-05-15: "If word is opened and you have
                // written some text and its has errors then you switch and
                // go to browser and write something there, it then keeps
                // showing the errors from the word app." Petter has
                // "fixed this several times" — this is the structural
                // root cause.
                //
                // New rule: clear on cross-pid transitions between two
                // writing surfaces (browser OR a writing-app exe). Word
                // state is re-derivable via request_word_rescan() below;
                // Browser state re-derives from /tmp/spell-browser.json
                // on the next extension write.
                let switching_between_writing_surfaces =
                    now_writing_surface
                        && self.prev_writing_fg_pid != 0
                        && fg.pid != self.prev_writing_fg_pid;
                if switching_between_writing_surfaces {
                    let before = self.writing_errors.len() + self.parked_writing_errors.len();
                    self.manager.clear_all_error_underlines();
                    self.clear_route_analysis_state();
                    self.drop_parked_writing_context();
                    log!("Cross-app writing switch ({}→{}) — cleared {} route-owned errors",
                        self.prev_writing_fg_pid, fg.pid,
                        before);
                }

                if now_word {
                    self.manager.request_word_rescan();
                    ctx.request_repaint_after(Duration::from_millis(250));
                }
                ctx.request_repaint();
            }

            if now_writing_surface {
                // Title/HWND changes catch Teams chat and Notepad tab switches.
                // Notepad captions track the first line, so identity uses a
                // stable "notepad" title plus the focused editor. Peek UIA
                // only for Notepad; Teams can stall GetFocusedElement.
                let notepad = fg.exe_name == "notepad.exe";
                if notepad {
                    for bridge in &self.manager.bridges {
                        if bridge.name() == "Accessibility" {
                            bridge.set_fg_hwnd(fg.handle);
                            bridge.set_fg_exe(&fg.exe_name);
                            bridge.set_fg_title(&fg.title);
                        }
                    }
                }
                let focused = if notepad {
                    self.manager
                        .bridges
                        .iter()
                        .find(|bridge| bridge.name() == "Accessibility")
                        .and_then(|bridge| bridge.peek_editor_identity())
                        .unwrap_or_default()
                } else {
                    String::new()
                };
                let identity_title =
                    platform::writing_editor_identity_title(&fg.exe_name, &fg.title);
                let notepad_tab_switch = notepad
                    && fg.pid == self.prev_writing_fg_pid
                    && notepad_same_pid_tab_switched(&self.prev_writing_title, &fg.title);
                let mut editor_key =
                    editor_identity_key(fg.pid, fg.handle, &identity_title, &focused);
                // A missed Notepad peek must not look like a tab switch.
                if notepad
                    && focused.is_empty()
                    && fg.pid == self.prev_writing_fg_pid
                    && !self.prev_editor_key.is_empty()
                    && !notepad_tab_switch
                {
                    editor_key = self.prev_editor_key.clone();
                }
                if fg.pid == self.prev_writing_fg_pid
                    && ((writing_editor_changed(&self.prev_editor_key, &editor_key)
                        && !writing_editor_identity_refined(&self.prev_editor_key, &editor_key))
                        || notepad_tab_switch)
                {
                    log!(
                        "Editor switch: '{}' → '{}' — clearing stale errors",
                        trunc(&self.prev_editor_key, 60),
                        trunc(&editor_key, 60)
                    );
                    self.manager.clear_all_error_underlines();
                    self.clear_route_analysis_state();
                    // Keep last_context until the next successful read. Clearing it
                    // here left Spell's overlay focused with no cached document.
                    self.manager.active_route_key.clear();
                    if now_word {
                        self.manager.request_word_rescan();
                    }
                    ctx.request_repaint();
                }
                self.prev_editor_key = editor_key.clone();
                self.prev_writing_title = fg.title.clone();
                self.resume_or_drop_parked_writing_context(fg.pid, &editor_key);
            }

            if now_word {
                let title = fg.title.clone();
                if !self.prev_word_title.is_empty() && title != self.prev_word_title {
                    log!("Word doc switch: '{}' → '{}' — clearing", self.prev_word_title, title);
                    self.clear_for_app_switch();
                    self.manager.request_word_rescan();
                    ctx.request_repaint_after(Duration::from_millis(250));
                    ctx.request_repaint();
                }
                self.prev_word_title = title;
            } else if !now_our_app {
                self.prev_word_title.clear();
            }

            // Only track known external apps; clicking on Spell itself or an
            // unknown pid=0 foreground shouldn't
            // mark Spell as the "previous" app — otherwise the next external
            // switch wouldn't be detected (Spell.pid would equal Spell.pid).
            if now_known_external {
                self.prev_fg_pid = fg.pid;
                if now_writing_surface {
                    self.prev_writing_fg_pid = fg.pid;
                    self.prev_writing_fg_was_word = now_word;
                }
            }

            self.suppress_errors = now_browser;

            // Optional legacy auto-minimise when the foreground is a code
            // editor / terminal / system utility. Keep this opt-in only:
            // Spell's primary contract is to remain a floating, visible helper
            // unless the user manually minimises it.
            //
            // SPELL_AUTO_MINIMISE=1 restores the old behaviour for debugging
            // or demos where hiding over non-writing apps is preferable.
            let auto_minimise = std::env::var("SPELL_AUTO_MINIMISE").is_ok();
            if !now_our_app && auto_minimise {
                let is_writing = self.platform.is_writing_app(&fg);
                if self.prev_was_writing_app != Some(is_writing) {
                    if !is_writing {
                        log!(
                            "Foreground '{}' is non-writing — minimising Spell",
                            fg.exe_name
                        );
                        // Same fix as the X-button path: clear AlwaysOnTop
                        // before iconising so Windows leaves a taskbar entry.
                        ctx.send_viewport_cmd(egui::ViewportCommand::WindowLevel(egui::WindowLevel::Normal));
                        self.last_window_always_on_top = Some(false);
                        ctx.send_viewport_cmd(egui::ViewportCommand::Minimized(true));
                    } else if self.prev_was_writing_app == Some(false) {
                        log!(
                            "Foreground '{}' is a writing app — restoring Spell",
                            fg.exe_name
                        );
                        ctx.send_viewport_cmd(egui::ViewportCommand::Minimized(false));
                        ctx.send_viewport_cmd(egui::ViewportCommand::WindowLevel(egui::WindowLevel::AlwaysOnTop));
                        self.last_window_always_on_top = Some(true);
                    }
                    self.prev_was_writing_app = Some(is_writing);
                }
            }
        }

        // In selection mode: handle keys at the top, set skip_processing flag
        let mut skip_processing = false;
        if self.selection_mode {
            skip_processing = true;
            let down = ctx.input(|i| i.key_pressed(egui::Key::ArrowDown) || i.key_pressed(egui::Key::Tab));
            let up = ctx.input(|i| i.key_pressed(egui::Key::ArrowUp));
            let left = ctx.input(|i| i.key_pressed(egui::Key::ArrowLeft));
            let right = ctx.input(|i| i.key_pressed(egui::Key::ArrowRight));
            let select = ctx.input(|i| i.key_pressed(egui::Key::Enter) || i.key_pressed(egui::Key::Space));
            let cancel = ctx.input(|i| i.key_pressed(egui::Key::Escape));

            if down {
                let max = if self.selected_column == 0 { self.completions.len() } else { self.open_completions.len() };
                if max > 0 { self.selected_completion = Some(self.selected_completion.map_or(0, |s| (s+1) % max)); }
            } else if up {
                self.selected_completion = Some(self.selected_completion.unwrap_or(0).saturating_sub(1));
            } else if left && !self.completions.is_empty() { self.selected_column = 0;
            } else if right && !self.open_completions.is_empty() { self.selected_column = 1;
            } else if select {
                if let Some(idx) = self.selected_completion {
                    let comp = if self.selected_column == 0 { self.completions.get(idx) } else { self.open_completions.get(idx) };
                    if let Some(c) = comp {
                        let prefix = self.context.word.clone();
                        let word = c.word.clone();
                        let col = self.selected_column;
                        log!("TAB SELECT: '{}' col={} for prefix '{}'", word, col, prefix);
                        // JS paragraph rewrite via bridge
                        self.manager.replace_word(&format!("{}|{}", prefix, word));
                        // Return focus to the writing app — see the mouse-click
                        // path further down for the matching osascript branch.
                        #[cfg(target_os = "windows")]
                        if let Some(handle) = self.app_handle {
                            std::thread::spawn(move || unsafe {
                                use windows::Win32::Foundation::HWND;
                                use windows::Win32::UI::WindowsAndMessaging::SetForegroundWindow;
                                let _ = SetForegroundWindow(HWND(handle as *mut _));
                            });
                        }
                        self.selection_mode = false;
                        self.platform.set_tab_intercept(false);
                        self.selected_completion = None;
                        self.completions.clear();
                        self.open_completions.clear();
                    }
                }
            } else if cancel {
                self.selection_mode = false;
                self.platform.set_tab_intercept(false);
                self.selected_completion = None;
            }
        }

        // Allow copying text from labels
        ctx.style_mut(|s| s.interaction.selectable_labels = true);

        // Speak-on-space should run before the heavier context/grammar poll.
        // On Windows this also polls the global space key edge.
        self.handle_space_tts();

      if !skip_processing {
        // Spawn grammar actor on first update — loads SWI-Prolog on its own thread.
        if self.grammar_actor.is_none() && self.analyzer.is_some() {
            let compound_data_path = self.resolved_paths.prolog_dir.join("compound_data.pl");
            self.grammar_actor = Some(grammar_actor::spawn_grammar_actor_with_loader(
                self.platform.swipl_path().to_string(),
                self.resolved_paths.mtag_fst.to_str().unwrap().to_string(),
                self.resolved_paths.prolog_rules.to_str().unwrap().to_string(),
                self.resolved_paths.prolog_dir.to_str().unwrap().to_string(),
                std::fs::read_to_string(&compound_data_path).unwrap_or_default(),
                ctx.clone(),
                self.compound_fst.clone(),
                self.language.clone(),
                self.wordfreq.clone(),
            ));
            log!("Grammar actor spawning (SWI-Prolog loads on actor thread)");
        }

        // Spawn LLM actor on first update
        if self.llm_actor.is_none() {
            self.llm_actor = Some(llm_actor::spawn_llm_actor(ctx.clone()));
        }

        
        // suppress_errors and app-switch detection are handled at the very top
        // of update() (above the skip_processing gate) — nothing to do here.

        if !self.writing_context_suspended {
            self.poll_grammar_responses();
        }

        // Background bulk-change probe: a select-all-delete in Word often
        // produces NO context change (the cursor lands where the context
        // reads the same as cached), so the count check inside the context
        // poll never fires and deleted paragraphs' errors sit in the list
        // forever. Probe Paragraphs.Count once a second while Word COM is
        // the active bridge — a single COM property read, with the sweep
        // only running when the count actually jumped.
        let word_foreground = self.platform.classify_app(&self.platform.foreground_app())
            == platform::AppKind::Word;
        if word_bulk_probe_allowed(word_foreground, self.manager.active_bridge_name())
            && self.last_para_probe.elapsed().as_millis() >= 1000
        {
            self.last_para_probe = Instant::now();
            self.check_word_bulk_change(None);
        }

        
        if !self.writing_context_suspended {
            self.process_addin_changed_paragraphs();
            self.process_pending_com_midword_check();
        }


        
        if !self.writing_context_suspended {
            self.poll_llm_responses();
        }
       

        let active_error_bridge = self.manager.active_bridge_name().to_string();
        let macos_word_foreground = self.macos_word_error_scope_active();

        // Update errors JSON for /errors endpoint
        self.publish_writing_errors_json();

        // Push current completions/open_completions to the /completions endpoint
        // (used by scripts/test-focus-errors.sh).
        {
            let mut buf = String::from(r#"{"completions":["#);
            for (i, c) in self.completions.iter().enumerate() {
                if i > 0 { buf.push(','); }
                buf.push_str(&format!(
                    r#"{{"word":"{}","score":{:.4}}}"#,
                    escape_json_str(&c.word), c.score
                ));
            }
            buf.push_str(r#"],"open_completions":["#);
            for (i, c) in self.open_completions.iter().enumerate() {
                if i > 0 { buf.push(','); }
                buf.push_str(&format!(
                    r#"{{"word":"{}","score":{:.4}}}"#,
                    escape_json_str(&c.word), c.score
                ));
            }
            buf.push_str("]}");
            for bridge in &self.manager.bridges {
                bridge.update_completions_json(&buf);
            }
        }

        // Push UI-state snapshot to /ui-state endpoint. Used by the
        // regression test to verify the badge, pencil, and bulb panels
        // match the foreground app. This is the data the user actually
        // sees, not the underlying writing_errors / completions vectors.
        {
            let fg = self.platform.foreground_app();
            let fg_kind = self.platform.classify_app(&fg);
            // Mirror the actual UI gates at the bottom of update():
            // pencil_visible just needs has_active_errors, not an
            // AppKind::Word check, so /ui-state must follow suit.
            // Previously these were gated to AppKind::Word to mask the
            // "Tips: 65 in Slack" leak — that was a symptom of cross-app
            // error retention, not of the gate. Real fix is per-app
            // namespacing of writing_errors; until then, report what the
            // user actually sees in the UI.
            let in_writing_app = self.platform.is_writing_app(&fg)
                && !matches!(fg_kind, platform::AppKind::OurApp);
            let tips_count = if self.show_grammar && in_writing_app {
                self.writing_errors.iter()
                    .filter(|e| {
                        !e.ignored
                            && error_paragraph_matches_surface(
                                &e.paragraph_id,
                                &active_error_bridge,
                                macos_word_foreground,
                            )
                            && e.rule_name != "llm_correction"
                            && writing_error_has_visible_panel_text(e)
                    })
                    .count()
            } else {
                0
            };
            let has_active_errors = self.writing_errors.iter()
                .any(|e| {
                    !e.ignored
                        && error_paragraph_matches_surface(
                            &e.paragraph_id,
                            &active_error_bridge,
                            macos_word_foreground,
                        )
                        && writing_error_has_visible_panel_text(e)
                });
            let pencil_visible = in_writing_app && self.show_grammar
                && (has_active_errors
                    || (self.grammar_scanning && self.grammar_queue_total > 0)
                    || self.llm_waiting);
            let bulb_has_data = !self.completions.is_empty() || !self.open_completions.is_empty();
            let bulb_visible = self.show_completions && bulb_has_data && !pencil_visible;
            let ui_json = format!(
                r#"{{"fg_app":"{}","fg_kind":"{:?}","pencil_visible":{},"bulb_visible":{},"tips_count":{},"selected_tab":{}}}"#,
                escape_json_str(&fg.exe_name),
                fg_kind,
                pencil_visible,
                bulb_visible,
                tips_count,
                self.selected_tab,
            );
            for bridge in &self.manager.bridges {
                bridge.update_ui_state_json(&ui_json);
            }
        }

        // Send pending incomplete sentence to grammar actor after 1s idle (user stopped typing)
        if let Some((ref sentence, ref para_id, doc_offset, timestamp)) = self.pending_incomplete_sentence.clone() {
            if timestamp.elapsed() >= Duration::from_millis(1000) {
                let sent_h = addin_sentence_hash(para_id, sentence, doc_offset);
                if !self.processed_sentence_hashes.contains(&sent_h)
                    && !self.grammar_inflight.contains(&sent_h)
                {
                    if let Some(actor) = &self.grammar_actor {
                        let uw = self.user_dict.as_ref().map_or(vec![], |ud| ud.list_words());
                        actor.check_sentence_with_doc(
                            sentence,
                            doc_offset,
                            para_id,
                            0,
                            &self.last_doc_text,
                            &uw,
                            &self.manager.active_route_key,
                        );
                        self.grammar_inflight.insert(sent_h);
                    }
                }
                self.pending_incomplete_sentence = None;
            }
        }

        // Drain the bulk fix-all queue into pending_fix one item per
        // frame so each replacement goes through the standard single-
        // fix flow below (offset adjustment, underline cleanup, focus
        // restore). Only pulls when pending_fix is empty so we don't
        // overwrite an in-flight fix from a manual click.
        if self.pending_fix.is_none() {
            if let Some(item) = self.fix_queue.pop_front() {
                self.pending_fix = Some(item);
            }
        }

        // Execute deferred find-and-replace
        if let Some((find, replace, context, doc_offset, paragraph_id)) = self.pending_fix.take() {
            log!("pending_fix: bridge='{}' find='{}' replace='{}' offset={} para='{}'",
                self.manager.active_bridge_name(),
                trunc(&find, 60), trunc(&replace, 60), doc_offset, trunc(&paragraph_id, 10));
            // Freeze window position briefly: Word's find/select/replace sequence
            // moves the caret through intermediate positions, causing the window
            // to jump left then back. Skip caret-follow until the dust settles.
            self.goto_freeze_until = Some(Instant::now() + Duration::from_millis(600));
            // Clear underline BEFORE replacement. Use word-level clear (search by word
            // text) — adding clearParagraphUnderlines here caused the subsequent replace
            // to race/fail silently on the add-in queue.
            let find_lower_pre = find.to_lowercase();
            for e in &mut self.writing_errors {
                if (e.word.to_lowercase() == find_lower_pre || e.sentence_context.to_lowercase() == find_lower_pre)
                    && e.doc_offset == doc_offset
                {
                    self.manager.clear_underline_word(&e.word, &e.paragraph_id);
                    e.underlined = false;
                    log!("  Pre-cleared underline word='{}' para='{}'", e.word, trunc(&e.paragraph_id, 10));
                    break;
                }
            }
            let ok = if !paragraph_id.is_empty() {
                // Scope the search to the specific paragraph — avoids slow
                // document.body.search on the add-in side.
                let r = self.manager.find_and_replace_in_paragraph(&find, &replace, &paragraph_id, &context, doc_offset);
                log!("  find_and_replace_in_paragraph result: {}", r);
                r
            } else if context.is_empty() {
                let r = self.manager.find_and_replace(&find, &replace);
                log!("  find_and_replace result: {}", r);
                r
            } else {
                let r = self.manager.find_and_replace_in_context_at(&find, &replace, &context, doc_offset);
                log!("  find_and_replace_in_context result: {}", r);
                r
            };
            if ok {
                self.last_replace_time = Instant::now();
                self.remember_spell_replacement(
                    &replace,
                    &paragraph_id,
                    doc_offset,
                );
                if self.manager.active_bridge_name() == "Word Add-in" && !paragraph_id.is_empty() {
                    self.pending_addin_replacement = Some((
                        paragraph_id.clone(),
                        find.clone(),
                        replace.clone(),
                        self.last_replace_time,
                    ));
                }
                self.completions.clear();
                self.open_completions.clear();
                self.selected_completion = None;
                self.pending_completion = false;
                self.last_completed_prefix.clear();
                self.last_dispatched_sentence.clear();
                self.dispatched_key.clear();
                // On macOS Word add-in corrections need a follow-up cursorEnd
                // command after Word is foreground again. Windows Word COM moves
                // the caret directly inside find_and_replace_in_paragraph, so
                // queuing this delayed command there can move the caret again.
                let word_pid = self.manager.last_user_pid;
                log!("CURSOR: fix ok, target pid={} (replacement='{}' para='{}')",
                    word_pid, replace, trunc(&paragraph_id, 10));
                #[cfg(target_os = "macos")]
                {
                    if word_pid > 0 && is_word_scoped_paragraph_id(&paragraph_id) {
                        let pid_copy = word_pid;
                        std::thread::spawn(move || {
                            let _ = std::process::Command::new("osascript").arg("-e")
                                .arg(format!(r#"tell application "System Events"
                                    set frontProcess to first application process whose unix id is {}
                                    set frontmost of frontProcess to true
                                end tell"#, pid_copy)).output();
                        });
                        self.pending_cursor_place = Some((
                            replace.clone(),
                            paragraph_id.clone(),
                            word_pid,
                            Instant::now(),
                        ));
                    }
                }
                // Update cached text by applying replacement locally
                // (don't re-read COM — Word returns stale text immediately after replace)
                if let Some(pos) = self.last_doc_text.to_lowercase().find(&find.to_lowercase()) {
                    let end = pos + find.len();
                    let mut new_text = String::with_capacity(self.last_doc_text.len());
                    new_text.push_str(&self.last_doc_text[..pos]);
                    new_text.push_str(&replace);
                    new_text.push_str(&self.last_doc_text[end..]);
                    log!("ACTION replace: '{}' → '{}' | updated cached text", find, replace);
                    self.last_doc_text = new_text;
                    self.last_replaced_word = Some(find.to_lowercase());
                }
                // Remove the fixed error from the error list
                let find_lower = find.to_lowercase();
                self.writing_errors.retain(|e| {
                    !(e.word.to_lowercase() == find_lower && e.doc_offset == doc_offset)
                });
                log!("  Removed error '{}' from list", find);
                // Document changed — reset doc hash so next poll re-scans
                self.last_doc_hash = 0;
                // Clear clean hashes so ALL sentences get re-checked after fix
                // processed_sentence_hashes NOT cleared — only invalidate changed sentence
                // Clear grammar queue — document changed, stale sentences
                self.grammar_queue.clear();
                self.grammar_scanning = false;
                // Mark replacement as prolog-checked (skip sentence splitting)
                // but NOT as clean — allow grammar/spelling rescan to catch new errors
                let mark_prolog = |text: &str, prolog: &mut std::collections::HashSet<u64>| {
                    let h = hash_str(text);
                    prolog.insert(h);
                    let stripped = text.trim_end_matches(|c: char| c == '.' || c == '!' || c == '?').trim();
                    if !stripped.is_empty() && stripped != text {
                        prolog.insert(hash_str(stripped));
                    }
                };
                mark_prolog(&replace, &mut self.prolog_checked_hashes);
                for sent in replace.split_inclusive(|c: char| c == '.' || c == '!' || c == '?') {
                    let trimmed = sent.trim();
                    if !trimmed.is_empty() {
                        mark_prolog(trimmed, &mut self.prolog_checked_hashes);
                    }
                }
                // Remove the fixed error and adjust offsets of remaining errors
                let find_lower = find.to_lowercase();
                let len_delta = replace.chars().count() as isize - find.chars().count() as isize;
                self.writing_errors.retain(|e| {
                    !(e.word.to_lowercase() == find_lower && e.doc_offset == doc_offset)
                });
                // Shift doc_offset of errors after the fix point
                for e in &mut self.writing_errors {
                    if e.doc_offset > doc_offset {
                        e.doc_offset = (e.doc_offset as isize + len_delta).max(0) as usize;
                    }
                }
                // Force rescan so Step 0 re-maps remaining errors to new offsets
                self.last_doc_hash = 0;
                self.processed_sentence_hashes.remove(&hash_str(&context));
                let stripped_ctx = context.trim_end_matches(|c: char| c == '.' || c == '!' || c == '?').trim();
                if !stripped_ctx.is_empty() && stripped_ctx != context {
                    self.processed_sentence_hashes.remove(&hash_str(stripped_ctx));
                }
                self.grammar_queue.clear();
                self.grammar_scanning = false;
                log!("Fix applied: '{}' removed, {} remaining errors offset-adjusted by {}", find, self.writing_errors.len(), len_delta);
            }
        }

        // If a fix just happened, we activated Word and stored its PID. Poll the
        // OS foreground PID each frame; once it matches the target, send the
        // cursorEnd command to the add-in so it moves the caret after the
        // replacement. Times out after 3 seconds.
        if let Some((word, para_id, target_pid, started_at)) = self.pending_cursor_place.clone() {
            if started_at.elapsed() > Duration::from_millis(3000) {
                log!("CURSOR: timeout waiting for Word pid={} to focus; giving up", target_pid);
                self.pending_cursor_place = None;
            } else {
                let fg = self.platform.foreground_app();
                if fg.pid == target_pid {
                    log!("CURSOR: Word pid={} is now frontmost after {:?}; sending cursorEnd '{}'",
                        target_pid, started_at.elapsed(), trunc(&word, 30));
                    self.manager.place_cursor_at_end_of_word(&word, &para_id);
                    self.pending_cursor_place = None;
                }
            }
        }

        // OCR: poll clipboard for new screenshots.
        //
        // We DON'T send a Focus viewport command to the main window when a
        // new screenshot is detected. The OCR-prompt popup that renders
        // below uses show_viewport_immediate with with_always_on_top(),
        // which is enough to bring the prompt to the user's attention.
        // The previous code also issued `ctx.send_viewport_cmd(Focus)` on
        // the MAIN viewport right before the inner OCR viewport was
        // built — that forced the main window into a relayout while the
        // immediate viewport was initializing, and on macOS the
        // resulting state interleaving corrupted the main popup's text
        // layout (labels wrapped at single-character widths until the
        // OCR prompt was closed). Just polling is enough.
        let fg_for_ocr = self.platform.foreground_app();
        let capture_tool_active = is_windows_capture_tool(&fg_for_ocr);
        let fg_for_ocr_kind = self.platform.classify_app(&fg_for_ocr);
        if let Some(ocr) = &mut self.ocr {
            if !capture_tool_active && fg_for_ocr_kind != platform::AppKind::OurApp {
                ocr.clear_image_suppression();
            }
            ocr.poll();
        }

        // OCR: check if background OCR finished
        if let Some(rx) = &self.ocr_receiver {
            if let Ok(result) = rx.try_recv() {
                match result {
                    Ok(text) => {
                        eprintln!("OCR complete: {} chars", text.len());
                        if !text.is_empty() {
                            if self.ocr_copy_mode {
                                self.platform.copy_to_clipboard(&text);
                            } else {
                                tts::speak_word(&text);
                            }
                        }
                        self.ocr_text = Some(text);
                    }
                    Err(e) => {
                        eprintln!("OCR error: {}", e);
                        self.ocr_text = None;
                    }
                }
                self.ocr_receiver = None;
            }
        }

        // Math OCR: check if background recognition finished
        if let Some(rx) = &self.math_receiver {
            if let Ok(result) = rx.try_recv() {
                match result {
                    Ok(text) => {
                        log!("Math OCR: '{}'", &text);
                        if !text.is_empty() {
                            tts::speak_word(&text);
                        }
                        self.ocr_text = Some(text);
                    }
                    Err(e) => {
                        log!("Math OCR error: {}", e);
                    }
                }
                self.math_receiver = None;
                // Dismiss the pending image
                if let Some(ocr) = &mut self.ocr {
                    ocr.dismiss();
                }
            }
        }

        // Startup: poll background loading threads
        if let Some(rx) = &self.startup_rx {
            while let Ok(item) = rx.try_recv() {
                match item {
                    StartupItem::Completer { model_label, model, prefix_index, baselines, wordfreq, embedding_store, errors } => {
                        // Store data FIRST so worker gets the right values
                        self.prefix_index = prefix_index;
                        self.baselines = baselines;
                        self.wordfreq = wordfreq;
                        self.embedding_store = embedding_store;
                        if let Some(m) = model {
                            let gs = self.grammar_actor.as_ref().map(|a| a.sender_clone());
                            self.bert_worker = Some(bert_worker::spawn_bert_worker(
                                m,
                                ctx.clone(),
                                build_bpe_completions,
                                build_mtag_completions,
                                build_right_completions,
                                Arc::new(self.prefix_index.clone().unwrap_or_default()),
                                self.baselines.clone(),
                                self.wordfreq.as_ref().cloned(),
                                self.embedding_store.clone(),
                                self.analyzer.clone(),
                                gs,
                                self.compound_fst.clone(),
                                self.language.clone().into(),
                            ));
                            self.bert_ready = true;
                        }
                        self.load_errors.extend(errors);
                        self.startup_done.push(model_label.clone());
                        // Force rescan: spelling seen while BERT was loading is
                        // marked cache-pending, so it must be rechecked once the
                        // final ranker exists. Paragraph text is cached even when
                        // ranking was deferred, so drop that cache or the next
                        // identical UIA read skips the sentence entirely.
                        self.last_doc_hash = 0;
                        self.processed_sentence_hashes.clear();
                        self.paragraph_texts.clear();
                        self.paragraph_sentence_hashes.clear();
                        log!("Startup: {} completer ready (bert_worker spawned)", model_label);
                    }
                }
            }
            if self.startup_done.len() >= self.startup_total {
                self.startup_rx = None;
            }
        }

        #[cfg(target_os = "windows")]
        self.poll_windows_whisper_download(ctx);

        // Whisper lazy-load: check if models finished loading
        if let Some(rx) = &self.whisper_load_rx {
            while let Ok(item) = rx.try_recv() {
                match item {
                    WhisperLoadItem::Final(Ok(engine)) => {
                        log!("Whisper: final model loaded");
                        self.whisper_engine = Some(Arc::new(Mutex::new(engine)));
                        if self.whisper_mode == 1 {
                            self.whisper_load_status = self.ui_language.ui_whisper_large_loaded().into();
                        }
                    }
                    WhisperLoadItem::Final(Err(e)) => {
                        log!("Whisper final model failed: {}", e);
                        let error = format!("Whisper: {}", e);
                        self.whisper_error_text = Some(ui_copy_for(self.ui_language.code()).speech_load_failed(&e));
                        self.load_errors.push(error);
                    }
                    WhisperLoadItem::Streaming(Ok(engine)) => {
                        log!("Whisper: streaming model loaded");
                        self.whisper_streaming = Some(Arc::new(Mutex::new(engine)));
                        self.whisper_load_status = self.ui_language.ui_whisper_fast_loaded().into();
                    }
                    WhisperLoadItem::Streaming(Err(e)) => {
                        log!("Whisper streaming model failed: {}", e);
                        let error = format!("Whisper-streaming: {}", e);
                        self.whisper_error_text.get_or_insert_with(|| {
                            ui_copy_for(self.ui_language.code()).speech_streaming_failed(&e)
                        });
                        self.load_errors.push(error);
                    }
                }
            }
            let final_done = self.whisper_engine.is_some()
                || self.load_errors.iter().any(|e| e.starts_with("Whisper: "));
            let streaming_done = self.whisper_mode == 0
                || self.whisper_streaming.is_some()
                || self.load_errors.iter().any(|e| e.starts_with("Whisper-streaming: "));
            let load_finished = final_done && streaming_done;
            let can_record = self.whisper_engine.is_some();
            if load_finished {
                self.whisper_load_rx = None;
                self.whisper_loading = false;
                if can_record {
                    if self.whisper_mode == 1 && self.whisper_streaming.is_none() {
                        log!("Whisper: final model ready; streaming model unavailable, using final model fallback");
                    } else {
                        log!("Whisper: all models ready");
                    }
                    // Auto-start recording if user pressed mic while loading
                    if self.whisper_pending_record {
                        self.whisper_pending_record = false;
                        self.start_recording_with_loaded_whisper();
                    }
                } else {
                    log!("Whisper: model load failed");
                    self.whisper_pending_record = false;
                    self.whisper_error_text.get_or_insert_with(|| {
                        ui_copy_for(self.ui_language.code()).speech_not_ready().to_string()
                    });
                }
            }
        }

        // Microphone: check for whisper transcription results (partial or final)
        let mut mic_rx_disconnected = false;
        if let Some(handle) = &self.mic_handle {
            // Drain all available results, keep the latest
            loop {
                match handle.result_rx.try_recv() {
                    Ok(result) => {
                        if result.partial {
                            log!("Whisper partial: '{}'", trunc(&result.text, 60));
                            self.mic_result_text = Some(result.text);
                        } else {
                            log!("Whisper final: '{}'", trunc(&result.text, 60));
                            self.accept_mic_transcript(result.text);
                            self.mic_handle = None;
                            self.mic_transcribing = false;
                            self.mic_waiting_final_since = None;
                            ctx.request_repaint(); // repaint immediately to show final result
                            break;
                        }
                    }
                    Err(std::sync::mpsc::TryRecvError::Empty) => break,
                    Err(std::sync::mpsc::TryRecvError::Disconnected) => {
                        mic_rx_disconnected = true;
                        break;
                    }
                }
            }
        }
        if mic_rx_disconnected {
            log!("Microphone: result channel disconnected before final transcript");
            self.mic_handle = None;
            self.mic_transcribing = false;
            self.mic_waiting_final_since = None;
            stt::force_stop();
            if self.mic_result_text.is_none() {
                self.whisper_error_text = Some(
                    ui_copy_for(self.ui_language.code()).speech_stopped_unexpectedly().to_string()
                );
            }
            ctx.request_repaint();
        } else if self.mic_handle.is_some() && !stt::is_recording() && !self.mic_transcribing {
            log!("Microphone: recording ended; waiting for final transcript");
            self.mic_transcribing = true;
            self.mic_waiting_final_since = Some(Instant::now());
        }
        if self.mic_transcribing {
            let wait_started = self.mic_waiting_final_since.get_or_insert_with(Instant::now);
            if wait_started.elapsed() > Duration::from_secs(120) {
                log!("Microphone: final transcription timed out");
                if let Some(handle) = self.mic_handle.take() {
                    handle.stop();
                }
                stt::force_stop();
                self.mic_transcribing = false;
                self.mic_waiting_final_since = None;
                self.whisper_error_text = Some(
                    ui_copy_for(self.ui_language.code()).speech_timed_out().to_string()
                );
                ctx.request_repaint();
            }
        }
        // Poll for "Forbedre" result
        if let Some(ref rx) = self.improve_rx {
            if let Ok(text) = rx.try_recv() {
                log!("Improve result: '{}'", trunc(&text, 60));
                self.accept_mic_transcript(text);
                self.improve_rx = None;
                self.improve_running = false;
                ctx.request_repaint();
            }
        }
        // Keep repainting while waiting for whisper results
        if self.mic_handle.is_some() || self.mic_transcribing || self.improve_running {
            ctx.request_repaint_after(Duration::from_millis(100));
        }

        // Poll for new context
        if !self.writing_context_suspended && self.last_poll.elapsed() >= self.poll_interval {
            self.last_poll = Instant::now();

            // Track prev_fg_was_browser for legacy code paths.
            // The actual clear_for_app_switch() now runs in the pre-poll block
            // every frame so it's not gated by poll_interval.
            self.prev_fg_was_browser = self.suppress_errors;

            let ctx_result = self.manager.read_context();
           
            if ctx_result.is_none() {
                // Only log once per second to avoid spam
                static NONE_LOG_THROTTLE: crate::logging::LogThrottle =
                    crate::logging::LogThrottle::new();
                if crate::logging::debug_logging_enabled()
                    && NONE_LOG_THROTTLE.should_emit(Duration::from_secs(1))
                {
                    debug_log!("read_context() returned None (bridge='{}')", self.manager.active_bridge_name());
                }
            }
            // Update caret position — source selection and coordinate
            // normalization are platform policy.
            {
                let fg = self.platform.foreground_app();
                let kind = self.platform.classify_app(&fg);
                if self.platform.should_poll_caret_position(kind) {
                    let plat_caret = self.platform.caret_screen_position();
                    let bridge_caret_raw = ctx_result.as_ref().and_then(|c| c.caret_pos);
                    if let Some(decision) = self.platform.choose_caret_position(
                        kind,
                        plat_caret,
                        bridge_caret_raw,
                        ctx.pixels_per_point(),
                    ) {
                        let new_pos = decision.position;
                        if self.last_caret_pos != Some(new_pos) {
                            log!(
                                "caret from {}: ({}, {}) [fg_kind={:?}]",
                                decision.source, new_pos.0, new_pos.1, kind
                            );
                            self.last_caret_pos = Some(new_pos);
                        }
                    } else {
                        static MISS_LOG_THROTTLE: crate::logging::LogThrottle =
                            crate::logging::LogThrottle::new();
                        if crate::logging::debug_logging_enabled()
                            && MISS_LOG_THROTTLE.should_emit(Duration::from_secs(2))
                        {
                            debug_log!("caret: no platform position, no bridge position (kind={:?})", kind);
                        }
                    }
                }
            }

            if let Some(mut new_ctx) = ctx_result {
                // Update caret position from bridge context (Windows fallback).
                #[cfg(target_os = "windows")]
                if let Some((x, y)) = new_ctx.caret_pos {
                    if x != 0 || y != 0 {
                        self.last_caret_pos = self
                            .platform
                            .normalize_bridge_caret_position(Some((x, y)), ctx.pixels_per_point());
                    }
                }
                let active_name = self.manager.active_bridge_name().to_string();
                let fg = self.platform.foreground_app();
                let fg_kind = self.platform.classify_app(&fg);
                let grammar_feed = self.platform.grammar_feed_policy(&active_name, &fg, fg_kind);
                let full_document_bridge = matches!(
                    active_name.as_str(),
                    "Browser" | "Accessibility" | "Accessibility (macOS)"
                );
                let previous_doc_hash = hash_str(&self.last_doc_text);
                if full_document_bridge {
                    if let Some(doc) = self.manager.read_full_document() {
                        self.try_update_doc_text(doc);
                    }
                }
                let full_doc_changed = full_document_bridge
                    && hash_str(&self.last_doc_text) != previous_doc_hash;
                if full_doc_changed {
                    debug_log!("Full document changed without requiring a caret-context change (bridge='{}')", active_name);
                    if self.last_doc_text.trim().is_empty() {
                        let removed_ids: Vec<String> = self.paragraph_texts.keys()
                            .filter(|id| paragraph_id_matches_bridge(id, &active_name))
                            .cloned()
                            .collect();
                        for id in &removed_ids {
                            if let Some(hashes) = self.paragraph_sentence_hashes.remove(id) {
                                for hash in hashes {
                                    self.processed_sentence_hashes.remove(&hash);
                                    self.grammar_inflight.remove(&hash);
                                }
                            }
                            self.paragraph_texts.remove(id);
                            self.paragraph_doc_starts.remove(id);
                        }
                        self.pending_spelling_bert.retain(|pending| {
                            pending.deferred_push.as_ref().map_or(true, |deferred| {
                                !paragraph_id_matches_bridge(&deferred.paragraph_id, &active_name)
                            })
                        });
                        self.pending_spelling_grammar.retain(|pending| {
                            !paragraph_id_matches_bridge(&pending.paragraph_id, &active_name)
                        });
                        log!("Empty document removed {} cached paragraphs for bridge '{}'", removed_ids.len(), active_name);
                    }
                }
                let ctx_changed = new_ctx.word != self.context.word
                    || new_ctx.sentence != self.context.sentence
                    || new_ctx.masked_sentence != self.context.masked_sentence
                    || full_doc_changed
                    // Route ownership changes even when the visible text is
                    // identical (for example Word Add-in to macOS AX).
                    || self.manager.bridge_switched;
                // Track cursor offset for paragraph scanning when our window has focus
                if let Some(off) = new_ctx.cursor_doc_offset {
                    self.last_known_cursor_offset = Some(off);
                }
                if ctx_changed {
                debug_log!("Context: word='{}' sentence='{}' masked={} offset={:?} para='{}'",
                    trunc(&new_ctx.word, 20), trunc(&new_ctx.sentence, 40),
                    new_ctx.masked_sentence.is_some(), new_ctx.cursor_doc_offset,
                    trunc(&new_ctx.paragraph_id, 10));
                // Clear ALL stale state when switching between bridges
                if self.manager.bridge_switched {
                    self.manager.bridge_switched = false;
                    let from = std::mem::take(&mut self.manager.bridge_switch_from);
                    let to = std::mem::take(&mut self.manager.bridge_switch_to);
                    log!("Bridge switched {} → {} — {} errors, {} spelling queue, {} pending BERT, {} grammar queue",
                        from, to, self.writing_errors.len(), self.spelling_queue.len(),
                        self.pending_spelling_bert.len(), self.grammar_queue.len());
                    // The queue, cache, and replacement state all belong to
                    // the previous verified route. Never retain it merely
                    // because both route labels happen to contain "Word".
                    self.clear_route_analysis_state();
                    // Do NOT reset last_sentence_count to 0 — that causes a
                    // false "major doc change" on the very next read, which
                    // clears the BERT queue before results arrive.
                }
                // Incremental paragraph scan: platform policy decides which
                // bridges feed paragraph-shaped events and which bridges take
                // the full-document fallback.
                if grammar_feed.use_paragraph_feed {
                    let offset = new_ctx.cursor_doc_offset.or(self.last_known_cursor_offset);
                    let paragraph = if grammar_feed.force_cursor_offset {
                        self.manager.read_paragraph_at(offset.unwrap_or(0))
                    } else if let Some(off) = offset {
                        self.manager.read_paragraph_at(off)
                    } else {
                        None
                    };
                    if let Some((para_id, text, start)) = paragraph {
                        if let Some(refined) =
                            Self::context_from_paragraph_window(&new_ctx, &para_id, &text, start)
                        {
                            if refined.sentence != new_ctx.sentence
                                || refined.paragraph_id != new_ctx.paragraph_id
                            {
                                debug_log!(
                                    "Context refined from paragraph: word='{}' sentence='{}' para={} start={}",
                                    trunc(&refined.word, 20),
                                    trunc(&refined.sentence, 40),
                                    trunc(&refined.paragraph_id, 10),
                                    start
                                );
                            }
                            new_ctx = refined;
                        }
                        // Paste/cut/move/delete detection — see
                        // check_word_bulk_change. Passing the cursor paragraph
                        // lets a single Enter skip the sweep.
                        self.check_word_bulk_change(Some(&para_id));
                        self.process_com_changed_paragraph(para_id, text, start, offset, false);
                    }
                }
                let fg = self.platform.foreground_app();
                // Only update context if we got something useful — don't overwrite
                // good context with empty when our own window is focused
                if !new_ctx.word.is_empty() || !new_ctx.sentence.is_empty() || new_ctx.masked_sentence.is_some() {
                    // Save the foreground HWND only when we got useful context
                    // (prevents saving Slack/terminal HWND when just switching windows)
                    if fg.handle != 0 && fg.pid != 0 && fg.pid != std::process::id() {
                        self.app_handle = Some(fg.handle);
                        self.manager.set_target_hwnd(fg.handle);
                    }
                    // Cursor moved or word changed — clear stale suggestions and queues
                    if new_ctx.masked_sentence != self.context.masked_sentence
                        || new_ctx.word != self.context.word
                    {
                        self.completions.clear();
                        self.open_completions.clear();
                        if !self.grammar_queue.is_empty() {
                            eprintln!("Cursor moved — clearing {} stale grammar queue items", self.grammar_queue.len());
                            self.grammar_queue.clear();
                            self.grammar_scanning = false;
                        }
                    }
                    // Detect paste/cut/move: large jump in text length triggers full doc scan
                    if let Some(ref masked) = new_ctx.masked_sentence {
                        let approx_len = masked.len() - self.mask_token.len() + new_ctx.word.len();
                        let big_change = self.last_doc_approx_len == 0
                            || (approx_len as isize - self.last_doc_approx_len as isize).unsigned_abs() > 20;
                        self.last_doc_approx_len = approx_len;
                        // For browser: read clean text from extension file
                        // (masked_sentence glues <mask> to prefix — not valid doc text)
                        if self.manager.last_user_was_browser && !grammar_feed.suppress_full_doc_scan {
                            if let Some(doc) = self.manager.read_full_document() {
                                if doc.len() > self.last_doc_text.len() / 2 {
                                    self.try_update_doc_text(doc);
                                }
                            }
                        }
                        if big_change && !grammar_feed.suppress_full_doc_scan {
                            // Paste/cut/move detected — trigger grammar rescan.
                            self.update_grammar_errors();
                            self.sync_error_underlines();
                        }
                    }
                    // Check if cursor is on an error word → activate in Grammatikk tab
                    let cursor_word = new_ctx.word.to_lowercase();
                    let cursor_para = new_ctx.paragraph_id.clone();
                    {
                        let hit = if !cursor_word.is_empty() {
                            self.writing_errors.iter().enumerate().find(|(_, e)| {
                                if e.ignored { return false; }
                                // Spelling errors: word field is the misspelled word
                                if matches!(e.category, ErrorCategory::Spelling) {
                                    return e.word.to_lowercase() == cursor_word;
                                }
                                // Grammar errors: match cursor word against the specific error_word
                                if matches!(e.category, ErrorCategory::Grammar) {
                                    if !cursor_para.is_empty() && e.paragraph_id != cursor_para {
                                        return false;
                                    }
                                    if !e.error_word.is_empty() {
                                        return e.error_word.to_lowercase() == cursor_word;
                                    }
                                }
                                false
                            })
                        } else {
                            None
                        };
                        if let Some((idx, e)) = hit {
                            if self.focused_error_idx != Some(idx) {
                                log!("Click hit: word='{}' → error idx={} '{}' rule={}",
                                    cursor_word, idx, trunc(&e.explanation, 40), e.rule_name);
                            }
                            // Make sure the grammar panel is visible so the
                            // user can see the error they clicked on.
                            if matches!(e.category, ErrorCategory::Grammar) && !self.show_grammar {
                                self.show_grammar = true;
                                let mut s = load_settings();
                                s.show_grammar = true;
                                save_settings(&s);
                            }
                            if matches!(e.category, ErrorCategory::Grammar) && self.selected_tab != 0 {
                                self.selected_tab = 1;
                            }
                            if self.focused_error_idx != Some(idx) {
                                self.focused_error_scroll_done = false;
                            }
                            self.focused_error_idx = Some(idx);
                            // Clear old pins, pin the clicked error
                            for e in &mut self.writing_errors { e.pinned = false; }
                            self.writing_errors[idx].pinned = true;
                            self.focused_error_set_time = Instant::now();
                        } else {
                            if self.focused_error_idx.is_some() {
                                if self.focused_error_set_time.elapsed() > Duration::from_millis(500) {
                                    self.focused_error_idx = None;
                                }
                            }
                        }
                    }

                    self.context = new_ctx;
                }
            }

            // Scan for errors. Bridges that own incremental/external grammar
            // updates suppress the full-document fallback.
            let active_name_for_grammar = self.manager.active_bridge_name();
            let fg_for_grammar = self.platform.foreground_app();
            let fg_kind_for_grammar = self.platform.classify_app(&fg_for_grammar);
            let grammar_scan_policy = self.platform.grammar_feed_policy(
                active_name_for_grammar,
                &fg_for_grammar,
                fg_kind_for_grammar,
            );
            let suppress_full_doc_scan = grammar_scan_policy.suppress_full_doc_scan;
            let errors_before = self.writing_errors.len();
            if !suppress_full_doc_scan {
                self.update_grammar_errors();
            }
            self.prune_resolved_errors();
            // Upgrade spelling suggestions when BERT becomes available
            self.upgrade_spelling_suggestions();
            if self.writing_errors.len() != errors_before {
                self.sync_error_underlines();
            }

            // Sync document sentences for topic-aware completion
            self.sync_embeddings();

            let mid = is_mid_word(&self.context.word);
            if mid {
                // Mid-word: mark prefix change for debouncing
                // Only trigger run_completion for legacy path (no masked sentence)
                // Fill-in-the-blank is handled by background completion thread
                let prefix = extract_prefix(&self.context.word);
                if self.context.masked_sentence.is_none() && prefix != self.last_completed_prefix {
                    self.last_prefix_change = Instant::now();
                    self.pending_completion = true;
                }
                if !self.selection_mode {
                    self.selected_completion = None;
                }
                // Drain pending spelling work even while mid-word so errors
                // for ALREADY-COMPLETED words (the ones before the user's
                // current word) reappear as the user keeps typing. Without
                // this, every keystroke runs update_grammar_errors which
                // marks the existing errors "stale" (sentence changed) and
                // re-queues them — but the drain only used to happen at the
                // next word-boundary branch below, so the pencil panel
                // emptied for every mid-word keystroke and only refilled
                // when the user hit space. Reported 2026-05-19 on Reddit:
                // "when I am typing something (a word), if I typed it wrong
                // it does not show me errors until I press spacebar or I
                // switch to another app and come back."
                //
                // check_spelling pushes BERT work onto pending_spelling_bert
                // (no inline BERT calls), so this drain is cheap — it just
                // does dictionary lookups + queues async work. Word/COM
                // bridges have their own event-driven path so we gate on
                // suppress_full_doc_scan to avoid double-scanning their sentences.
                if !suppress_full_doc_scan {
                    if !self.spelling_queue.is_empty() {
                        self.process_spelling_queue();
                    }
                    if !self.grammar_queue.is_empty() {
                        self.process_grammar_queue();
                    }
                    if self.writing_errors.len() != errors_before {
                        self.sync_error_underlines();
                    }
                }
            } else if self.context.masked_sentence.is_some() {
                // No prefix but have context (e.g. after space): next-word handled by background thread
                if !self.selection_mode {
                    self.selected_completion = None;
                }
                // Word boundary: check spelling of the word just typed (before cursor)
                let sentence = self.context.sentence.clone();
                let cursor_off = self.context.cursor_doc_offset.unwrap_or(0);
                // Get the word just before the cursor (last word in sentence before cursor position)
                let spell_word = sentence.split_whitespace().rev()
                    .find(|w| {
                        let clean = w.trim_matches(|c: char| c.is_ascii_punctuation() || c == '«' || c == '»');
                        !clean.is_empty() && clean.len() >= 2
                    })
                    .map(|w| w.trim_matches(|c: char| c.is_ascii_punctuation() || c == '«' || c == '»').to_string());
                if let Some(ref w) = spell_word {
                    if *w != self.last_spell_checked_word {
                        let errors_before = self.writing_errors.len();
                        // DISABLED: check_spelling runs find_spelling_suggestions on main thread = freeze
                        // Grammar actor already handles spelling via unknown words.
                        // log!("Word boundary spell check: '{}' in '{}' (cursor_off={})", w, trunc(&sentence, 50), cursor_off);
                        // {
                        //     let para_id = self.context.paragraph_id.clone();
                        //     self.check_spelling(w, &sentence, &para_id, 0);
                        // }
                        self.last_spell_checked_word = w.clone();
                        // If a new error was found, highlight it (don't auto-switch tab)
                        if self.writing_errors.len() > errors_before {
                            let new_idx = self.writing_errors.len() - 1;
                            self.focused_error_scroll_done = false;
                            self.focused_error_idx = Some(new_idx);
                            for e in &mut self.writing_errors { e.pinned = false; }
                            self.writing_errors[new_idx].pinned = true;
                            self.focused_error_set_time = Instant::now();
                        }
                    }
                }
                self.validate_consonant_checks();
                // Sentence boundary: run grammar check
                self.run_grammar_check();
                // Bridges without incremental/external grammar feed: trigger full doc scan.
                if !suppress_full_doc_scan && self.grammar_queue.is_empty() {
                    self.update_grammar_errors();
                }
                // Word boundary work: prune, upgrade, drain grammar queue
                self.prune_resolved_errors();
                self.upgrade_spelling_suggestions();
                if !self.spelling_queue.is_empty() {
                    self.process_spelling_queue();
                }
                if !self.grammar_queue.is_empty() && true /* no contention — bert worker owns model */ {
                    self.process_grammar_queue();
                }
                self.sync_error_underlines();
            } else {
                // No word, no context: clear and run grammar
                self.completions.clear();
                self.open_completions.clear();
                self.last_completed_prefix.clear();
                self.last_dispatched_sentence.clear();
                // Check spelling + grammar on the last word/sentence
                let sentence = self.context.sentence.clone();
                let cursor_off = self.context.cursor_doc_offset.unwrap_or(0);
                let spell_word = sentence.split_whitespace().last()
                    .map(|w| w.trim_matches(|c: char| c.is_ascii_punctuation() || c == '«' || c == '»').to_string());
                if let Some(ref w) = spell_word {
                    if !w.is_empty() {
                        // DISABLED: check_spelling freezes main thread
                        // {
                        //     let para_id = self.context.paragraph_id.clone();
                        //     self.check_spelling(w, &sentence, &para_id, 0);
                        // }
                    }
                }
                self.validate_consonant_checks();
                self.run_grammar_check();
                if !suppress_full_doc_scan && self.grammar_queue.is_empty() {
                    self.update_grammar_errors();
                }
                // Word boundary work: prune, upgrade, drain grammar queue
                self.prune_resolved_errors();
                self.upgrade_spelling_suggestions();
                if !self.spelling_queue.is_empty() {
                    self.process_spelling_queue();
                }
                if !self.grammar_queue.is_empty() && true /* no contention — bert worker owns model */ {
                    self.process_grammar_queue();
                }
                self.sync_error_underlines();
            } // end if ctx_changed
            } // end if let Some(new_ctx)

            // Background completion: skip in selection mode
            if !self.selection_mode {
            if let Some(masked) = &self.context.masked_sentence.clone() {
                let prefix = extract_prefix(&self.context.word);
                let prefix_lower = prefix.to_lowercase();
                let cache_key = format!("{}|{}", masked, prefix);
                // Dedup: use sentence (masked text) as the stable key — prefix bounces don't re-trigger
                let sentence_key = masked.clone();
                let needs_completion = cache_key != self.last_completed_prefix;
                static COMP_LOG: std::sync::atomic::AtomicU64 = std::sync::atomic::AtomicU64::new(0);
                let tick = COMP_LOG.fetch_add(1, std::sync::atomic::Ordering::Relaxed);
                if tick < 5 || (needs_completion && tick % 100 == 0) {
                    log!("COMPLETION prefix='{}' needs={} bert={} masked_len={} elapsed={}ms",
                        prefix, needs_completion, self.bert_worker.is_some(),
                        masked.len(), self.last_context_change.elapsed().as_millis());
                }

                if needs_completion && cache_key != self.dispatched_key {
                    // Context or prefix changed — reset debounce timer, cancel in-flight
                    self.last_context_change = Instant::now();
                    self.dispatched_key = cache_key.clone();
                    self.completion_cancel.store(true, std::sync::atomic::Ordering::Release);
                    // Immediately filter existing completions by new prefix
                    if !prefix_lower.is_empty() {
                        self.completions.retain(|c| c.word.to_lowercase().starts_with(&prefix_lower));
                    }
                }

                let analysis_pending = background_completion_yields_to_analysis([
                    !self.spelling_queue.is_empty(),
                    !self.pending_spelling_bert.is_empty(),
                    !self.pending_spelling_grammar.is_empty(),
                    !self.pending_grammar_bert.is_empty(),
                    !self.pending_consonant_bert.is_empty(),
                    !self.pending_consonant_checks.is_empty(),
                    !self.grammar_queue.is_empty(),
                    !self.grammar_inflight.is_empty(),
                ]);

                // Dispatch after 150ms idle, but never add background work
                // ahead of spelling or grammar analysis on the single worker.
                if needs_completion
                    && self.last_context_change.elapsed() >= Duration::from_millis(150)
                    && !analysis_pending
                {
                    if let Some(worker) = &mut self.bert_worker {
                        // Pre-fetch on main thread (fast, uses analyzer)
                        let matches: Vec<(u32, String)> = self.prefix_index.as_ref()
                            .and_then(|pi| pi.get(&prefix_lower))
                            .cloned()
                            .unwrap_or_default();
                        let mtag_candidates: Vec<String> = if matches.is_empty() && !prefix.is_empty() {
                            self.analyzer.as_ref().map_or(vec![], |a| a.prefix_lookup(&prefix_lower, 50))
                        } else {
                            vec![]
                        };
                        let nearby_words: std::collections::HashSet<String> = {
                            let before_mask = masked.split(&*self.mask_token).next().unwrap_or("");
                            let sent_start = before_mask.rfind(|c: char| ".!?".contains(c))
                                .map(|i| i + 1).unwrap_or(0);
                            let current_sent = &before_mask[sent_start..];
                            current_sent.split_whitespace()
                                .map(|w| w.trim_matches(|c: char| !c.is_alphanumeric()).to_lowercase())
                                .filter(|w| w.len() > 1)
                                .collect()
                        };
                        // Trim masked text to ~3 sentences around <mask>
                        let masked_trimmed = {
                            let parts: Vec<&str> = masked.splitn(2, &*self.mask_token).collect();
                            let before = parts[0];
                            let after = parts.get(1).map(|s| *s).unwrap_or("");
                            let trimmed_before = {
                                let bytes = before.as_bytes();
                                let mut cuts = 0;
                                let mut start = 0;
                                for i in (0..bytes.len()).rev() {
                                    if bytes[i] == b'.' || bytes[i] == b'!' || bytes[i] == b'?' {
                                        cuts += 1;
                                        if cuts >= 3 { start = i + 1; break; }
                                    }
                                }
                                before[start..].trim_start()
                            };
                            let trimmed_after = {
                                if let Some(pos) = after.find(|c: char| ".!?".contains(c)) {
                                    &after[..=pos]
                                } else {
                                    after
                                }
                            };
                            format!("{}{}{}", trimmed_before, self.mask_token, trimmed_after)
                        };
                        let capitalize = prefix.chars().next().map_or(false, |c| c.is_uppercase());
                        let cancel = self.completion_cancel.clone();
                        cancel.store(false, std::sync::atomic::Ordering::Release);

                        let wf = self.wordfreq.clone();
                        let key_clone = cache_key.clone();
                        // Pre-fetch mtag valid words for this prefix (fast lookup on main thread)
                        let mtag_valid: std::collections::HashSet<String> = self.analyzer.as_ref()
                            .map(|a| a.prefix_lookup(&prefix_lower, 100)
                                .into_iter().map(|w| w.to_lowercase()).collect())
                            .unwrap_or_default();
                        let context_for_cw = if self.quality >= 2 {
                            // Høyest kvalitet: use full paragraph text for better context
                            let para_text = self.paragraph_texts.get(&self.context.paragraph_id)
                                .cloned()
                                .unwrap_or_else(|| self.context.sentence.clone());
                            para_text.strip_suffix(prefix).unwrap_or(&para_text).trim_end().to_string()
                        } else {
                            let sentence = &self.context.sentence;
                            sentence.strip_suffix(prefix).unwrap_or(sentence).trim_end().to_string()
                        };
                        let (top_n, max_steps) = completion_search_budget(self.quality);
                        let ctx_tail: String = context_for_cw.chars().rev().take(30).collect::<Vec<_>>().into_iter().rev().collect();
                        debug_log!("Sending CompleteWord: ctx='{}' prefix='{}' [queues: spell={} pend_bert={} gram_inflight={} gram_q={}]",
                            ctx_tail, prefix,
                            self.spelling_queue.len(),
                            self.pending_spelling_bert.len() + self.pending_grammar_bert.len() + self.pending_consonant_bert.len(),
                            self.grammar_inflight.len(),
                            self.grammar_queue.len());
                        self.last_completion_dispatch = Instant::now();
                        let cancel_clone = cancel.clone();
                        let sentence_clone = self.context.sentence.clone();
                        worker.send(|id| bert_worker::BertRequest::CompleteWord {
                            id,
                            context: context_for_cw,
                            prefix: prefix.to_string(),
                            capitalize,
                            top_n,
                            max_steps,
                            cache_key: key_clone,
                            masked_text: masked_trimmed,
                            cancel: cancel_clone,
                            sentence: sentence_clone,
                        });
                        // Mark as dispatched so we don't re-send
                        self.last_completed_prefix = cache_key.clone();
                        self.last_dispatched_sentence = sentence_key.clone();
                    }
                } else if needs_completion {
                }
            }
        }
        } // end if !selection_mode (completion dispatch)

        // Poll ALL BERT worker responses (completions + sentence scoring + MLM)
        if !self.selection_mode && !self.writing_context_suspended {
            self.poll_bert_responses(&ctx);
            self.validate_consonant_checks();
            if !self.spelling_queue.is_empty() {
                self.process_spelling_queue();
            }
            if !self.grammar_queue.is_empty() {
                self.process_grammar_queue();
            }
        }

        // Phase 1: Ctrl+Space while Word has focus → enter selection mode
        {
            let (ctrl_down, space_down) = self.platform.check_hotkey_state();
            let both_held = ctrl_down && space_down;

            if both_held && !self.ctrl_space_held && !self.selection_mode
                && (!self.completions.is_empty() || !self.open_completions.is_empty())
            {
                self.ctrl_space_held = true;
                // Save app's window handle before stealing focus
                let fg = self.platform.foreground_app();
                self.app_handle = Some(fg.handle);
                self.selected_completion = Some(0);
                self.selection_mode = true;
                self.selected_column = 0;
                // Steal focus to our window
                if let Some(viewport_id) = ctx.input(|i| i.viewport().native_pixels_per_point.map(|_| ())) {
                    let _ = viewport_id;
                }
                ctx.send_viewport_cmd(egui::ViewportCommand::Focus);
            }
            if !both_held {
                self.ctrl_space_held = false;
            }
        }

        // Phase 2: Our window has focus → egui key events for navigation
        if self.selection_mode {
            let mut accept = false;
            let mut cancel = false;
            ctx.input(|i| {
                for event in &i.events {
                    match event {
                        egui::Event::Key { key: egui::Key::ArrowDown, pressed: true, .. } => {
                            let active = if self.selected_column == 1 && !self.open_completions.is_empty() {
                                &self.open_completions
                            } else if self.completions.is_empty() { &self.open_completions } else { &self.completions };
                            let max = active.len();
                            self.selected_completion = Some(match self.selected_completion {
                                None => 0,
                                Some(idx) => (idx + 1).min(max.saturating_sub(1)),
                            });
                        }
                        egui::Event::Key { key: egui::Key::ArrowUp, pressed: true, .. } => {
                            self.selected_completion = Some(match self.selected_completion {
                                None | Some(0) => 0,
                                Some(idx) => idx - 1,
                            });
                        }
                        egui::Event::Key { key: egui::Key::ArrowRight, pressed: true, .. } => {
                            if !self.open_completions.is_empty() && self.selected_column == 0 {
                                self.selected_column = 1;
                                let max = self.open_completions.len();
                                if let Some(idx) = self.selected_completion {
                                    if idx >= max { self.selected_completion = Some(max.saturating_sub(1)); }
                                }
                            }
                        }
                        egui::Event::Key { key: egui::Key::ArrowLeft, pressed: true, .. } => {
                            if !self.completions.is_empty() && self.selected_column == 1 {
                                self.selected_column = 0;
                                let max = self.completions.len();
                                if let Some(idx) = self.selected_completion {
                                    if idx >= max { self.selected_completion = Some(max.saturating_sub(1)); }
                                }
                            }
                        }
                        egui::Event::Key { key: egui::Key::Enter, pressed: true, .. }
                        | egui::Event::Key { key: egui::Key::Space, pressed: true, .. } => {
                            accept = true;
                        }
                        egui::Event::Key { key: egui::Key::Escape, pressed: true, .. } => {
                            cancel = true;
                        }
                        egui::Event::Key { key: egui::Key::P, pressed: true, .. } => {
                            if let Some(idx) = self.selected_completion {
                                let active = if self.selected_column == 1 && !self.open_completions.is_empty() {
                                    &self.open_completions
                                } else if self.completions.is_empty() { &self.open_completions } else { &self.completions };
                                if let Some(comp) = active.get(idx) {
                                    tts::speak_word(&comp.word);
                                }
                            }
                        }
                        egui::Event::Key { key: egui::Key::S, pressed: true, .. } => {
                            let before_cursor = self.manager.read_document_context().unwrap_or_default();
                            let before_text = before_cursor.replace('\r', " ").replace('\n', " ");
                            let sentence_start = before_text.rfind(|c: char| c == '.' || c == '!' || c == '?')
                                .map(|i| i + 1)
                                .unwrap_or(0);
                            let mut sentence = before_text[sentence_start..].trim().to_string();
                            if let Some(idx) = self.selected_completion {
                                let active = if self.selected_column == 1 && !self.open_completions.is_empty() {
                                    &self.open_completions
                                } else if self.completions.is_empty() { &self.open_completions } else { &self.completions };
                                if let Some(comp) = active.get(idx) {
                                    if !sentence.is_empty() {
                                        sentence.push(' ');
                                    }
                                    sentence.push_str(&comp.word);
                                }
                            }
                            if !sentence.is_empty() {
                                tts::speak_word(&sentence);
                            }
                        }
                        _ => {}
                    }
                }
            });

            if accept && !self.completions.is_empty() {
                // Handled by selection mode code at top of update()
                self.selection_mode = false;
                self.selected_completion = None;
            }
            if cancel {
                self.selection_mode = false;
                self.selected_completion = None;
            }
        }

        // Reset selection when both completion lists are empty
        if self.completions.is_empty() && self.open_completions.is_empty() {
            self.selected_completion = None;
            self.selection_mode = false;
        }

        // Debounce: run completion after user stops typing
        if self.pending_completion {
            if self.last_prefix_change.elapsed() >= Duration::from_millis(self.debounce_ms) {
                self.pending_completion = false;
                self.run_completion();
            } else {
                ctx.request_repaint_after(Duration::from_millis(self.debounce_ms));
            }
        }

      } // end if !skip_processing

        // Ctrl/Cmd + scroll wheel changes ui_scale.
        // Process scroll FIRST so `s` has the updated value for everything below.
        let scroll_delta = ctx.input(|i| {
            if i.modifiers.ctrl || i.modifiers.command {
                i.smooth_scroll_delta.y
            } else {
                0.0
            }
        });
        if scroll_delta != 0.0 {
            let step = if scroll_delta > 0.0 { 0.1 } else { -0.1 };
            self.ui_scale = (self.ui_scale + step).clamp(0.5, 2.5);
        }
        let s = self.ui_scale;

        // Window sizing. Content-driven: panels only consume space when they
        // have something to render. Earlier the math reserved a fixed chunk
        // for each enabled panel whether or not it had content — so a freshly
        // launched Spell with `show_completions=true` and `show_grammar=true`
        // showed a tall empty window with no suggestions and no errors.
        // Petter's feedback: "by default it should show toolbar with no
        // extra windows; show suggestions only while writing; show errors
        // only when there are mistakes." So:
        //   - bulb panel renders only when there are completions
        //   - pencil panel renders only when there are non-ignored errors
        //   - window shrinks to ~toolbar height when neither has content
        // The bulb/pencil icons in the toolbar remain manual mute toggles
        // for users who want to suppress a panel even when it has content.
        let has_completions = !self.completions.is_empty() || !self.open_completions.is_empty();
        let current_fg_for_layout = self.platform.foreground_app();
        let current_fg_kind_for_layout = self.platform.classify_app(&current_fg_for_layout);
        // A press delivered to this viewport can arrive one frame before
        // Windows reports Spell as foreground. Hold the current screen
        // position through that activation frame; otherwise a transient UIA
        // caret from the previous app can move the popup before the action
        // (fix, completion, or toolbar toggle) is handled.
        let overlay_pointer_pressed =
            ctx.input(|i| i.pointer.button_pressed(egui::PointerButton::Primary));
        let fg_for_layout = if current_fg_kind_for_layout == platform::AppKind::OurApp
            && self.last_external_layout_app.pid != 0
        {
            self.last_external_layout_app.clone()
        } else {
            current_fg_for_layout.clone()
        };
        let fg_for_layout_kind = self.platform.classify_app(&fg_for_layout);
        let slack_layout = fg_for_layout.exe_name.contains("slack");
        let suppress_panels_for_viewer = windows_notepad_non_prose_viewer(&fg_for_layout);
        let active_error_bridge = self.manager.active_bridge_name().to_string();
        let macos_word_foreground = self.macos_word_error_scope_active();
        // Windows/macOS often spend the first click on activating our topmost
        // borderless popup. Count mouse-down as the action trigger there so
        // completion rows, quick-fix labels, and toolbar icons work with a
        // single click even while Word/Chrome/etc. has focus.
        let toolbar_mouse_down_click =
            cfg!(any(target_os = "windows", target_os = "macos"))
                || current_fg_kind_for_layout == platform::AppKind::OurApp
                || slack_layout;
        let has_active_errors =
            !self.writing_context_suspended
                && !suppress_panels_for_viewer && self.writing_errors.iter()
                .any(|e| {
                    !e.ignored
                        && error_paragraph_matches_surface(
                            &e.paragraph_id,
                            &active_error_bridge,
                            macos_word_foreground,
                        )
                        && writing_error_has_visible_panel_text(e)
                });

        // No tab auto-switch. The pencil icon's red dot already serves as
        // the "you have errors" global indicator regardless of which tab
        // is selected (see pen_color at line ~7180+: red when has_grammar,
        // green when clean), so the user always knows there's work to do
        // without us hijacking their tab choice.
        //
        // Bulb is the default; the user explicitly clicks the pencil icon
        // to inspect errors, then clicks bulb again when they're done.
        // The previous auto-switch from e4a1557 + 35c8bf7 (flip empty tab
        // → tab-with-content, with a 3 s manual-click grace) was
        // confusing: it fought manual clicks, snapped the panel between
        // tabs as errors appeared/cleared mid-typing, and made the user
        // feel like the app was "deciding for them."  Reported
        // 2026-05-19: "if I switch to pencil mode and start typing
        // something it switches back to bulb mode" — even with the
        // grace window in place. Removed both rules; manual_tab_click_at
        // is kept as a struct field for future use but no longer drives
        // tab routing.

        let bulb_visible = !suppress_panels_for_viewer
            && self.selected_tab == 0
            && self.show_completions
            && has_completions;
        let pencil_visible = self.selected_tab == 1 && self.show_grammar && has_active_errors;
        let suggestion_status_visible = self.selected_tab == 0
            && !suppress_panels_for_viewer
            && self.show_completions
            && !has_completions
            && (self.startup_rx.is_some() || (!self.bert_ready && !self.load_errors.is_empty()));

        // Width: wider when the pencil panel is showing (its rows have an
        // action-button cluster that needs the room). Otherwise compact.
        let win_w = s * if pencil_visible && !slack_layout { 420.0 } else { 380.0 };

        let mut content_rows = 0.0_f32;
        if bulb_visible {
            let left = self.completions.len();
            let right = self.open_completions.len();
            content_rows += left.max(right) as f32;
        }
        if pencil_visible {
            // Each error card ≈ 6 rows now that the alternatives column is
            // gone (was 7 with the right-column stack).
            let errors = self.writing_errors.iter()
                .filter(|e| {
                    !e.ignored
                        && error_paragraph_matches_surface(
                            &e.paragraph_id,
                            &active_error_bridge,
                            macos_word_foreground,
                        )
                        && writing_error_has_visible_panel_text(e)
                })
                .count();
            content_rows += (errors as f32 * 6.0).max(3.0);
        }
        if suggestion_status_visible {
            content_rows += 1.5;
        }
        // Inter-panel separator only if BOTH panels are actually showing.
        if bulb_visible && pencil_visible {
            content_rows += 1.0;
        }
        // Base overhead: compact toolbar + modest content padding. Keep the
        // toolbar-only state small; the old 90 px floor made the popup look
        // like an empty panel was still open.
        let base_h = if bulb_visible {
            // +18 for the "Fullfør ordet / Neste ord" heading row.
            76.0
        } else if pencil_visible {
            60.0
        } else if suggestion_status_visible {
            48.0
        } else {
            34.0
        };
        // Keep pencil cards roomy, but let suggestion-only and toolbar-only
        // states shrink so Windows doesn't show excessive top/left whitespace.
        let min_h = if slack_layout && (bulb_visible || pencil_visible) {
            130.0
        } else if pencil_visible {
            240.0
        } else if bulb_visible {
            155.0
        } else if suggestion_status_visible {
            74.0
        } else {
            42.0
        };
        let update_toast_reserved_h = if self
            .update_toast
            .as_ref()
            .is_some_and(|(_, deadline)| Instant::now() < *deadline)
        {
            update_toast_height(s)
        } else {
            0.0
        };
        let max_h = if slack_layout { 190.0 } else { 335.0 };
        let desired_win_h = (s * (base_h + content_rows * 20.0) + update_toast_reserved_h)
            .clamp(min_h * s + update_toast_reserved_h, max_h * s + update_toast_reserved_h);
        let mut win_h = desired_win_h;

        ctx.send_viewport_cmd(egui::ViewportCommand::Decorations(false));

        // Scale all default text styles proportionally
        ctx.style_mut(|style| {
            use egui::TextStyle::*;
            let f = |sz: f32| egui::FontId::proportional(sz * s);
            style.text_styles = [
                (Small, f(9.0)),
                (Body, f(12.5)),
                (Monospace, egui::FontId::monospace(12.0 * s)),
                (Button, f(12.5)),
                (Heading, f(18.0)),
            ].into();
            // Scale widget spacing so buttons/padding grow too
            style.spacing.item_spacing = egui::vec2(6.0 * s, 3.0 * s);
            style.spacing.button_padding = egui::vec2(4.0 * s, 1.0 * s);
        });

        // Check if goto freeze has expired
        if let Some(until) = self.goto_freeze_until {
            if Instant::now() >= until {
                self.goto_freeze_until = None;
            }
        }

        // While the popup is minimised, we must NOT push any
        // WindowLevel/InnerSize/OuterPosition commands. On Windows our
        // borderless WS_POPUP window relies on the OS minimise animation to
        // create the taskbar entry, and the slightest SetWindowPos() before
        // that finishes silently restores the window off-screen with no
        // taskbar icon.
        #[cfg(target_os = "macos")]
        let is_minimised = {
            let viewport_focused = ctx.input(|i| i.viewport().focused).unwrap_or(false);
            let was_manually_minimized = self.mac_manual_minimized;
            self.mac_manual_minimized = mac_manual_minimize_after_focus(
                self.mac_manual_minimized,
                self.mac_viewport_was_focused,
                viewport_focused,
            );
            self.mac_viewport_was_focused = viewport_focused;
            if was_manually_minimized && !self.mac_manual_minimized {
                log!("macOS viewport restored — resuming floating window updates");
            }
            self.mac_manual_minimized
        };
        #[cfg(not(target_os = "macos"))]
        let is_minimised = ctx.input(|i| i.viewport().minimized).unwrap_or(false);

        // Re-assert AlwaysOnTop every frame so the popup stays above Word
        // and recovers from any topmost theft (Word dialog, UAC prompt,
        // foreign topmost app). Cheap on Windows. We don't gate on
        // show_settings_window because the Settings viewport itself is
        // created with .with_always_on_top() — both windows live in the
        // same WS_EX_TOPMOST tier and focus determines z-order, so the
        // freshly-clicked Settings window naturally lands above the popup
        // without us having to flip the popup to Normal (which had the
        // perverse side effect of SetWindowPos(HWND_NOTOPMOST) raising
        // the popup above other non-topmost windows including Settings).
        if !is_minimised {
            ctx.send_viewport_cmd(egui::ViewportCommand::WindowLevel(egui::WindowLevel::AlwaysOnTop));
            self.last_window_always_on_top = Some(true);
            let ocr_prompt_active = self.ocr.as_ref().map_or(false, |o| o.has_pending_image())
                || self.ocr_receiver.is_some()
                || self.math_receiver.is_some();
            let spell_dialog_open = self.show_settings_window
                || self.show_userdict_window
                || self.suggestion_window.is_some()
                || self.rule_info_window.is_some()
                || self.show_voice_window;
            #[cfg(target_os = "windows")]
            if !spell_dialog_open && !ocr_prompt_active {
                platform::windows::keep_main_overlay_topmost();
            }
        }

        let mut next_outer_pos = None;
        if self.follow_cursor
            && self.goto_freeze_until.is_none()
            && current_fg_kind_for_layout != platform::AppKind::OurApp
            && !overlay_pointer_pressed
        {
            if let Some((x, y)) = self.last_caret_pos {
                let (screen_w, screen_h) = get_screen_size(&*self.platform);
                let slack_positioning = slack_layout;
                let (lx, ly) = self
                    .platform
                    .caret_position_to_logical((x, y), ctx.pixels_per_point());
                let caret_offset = self.platform.caret_offset_below();
                let above_gap = if slack_positioning {
                    120.0 * s
                } else {
                    // The stored macOS/Windows caret is intentionally nudged
                    // downward for below-caret placement. When flipping above,
                    // reserve a larger band so the popup clears the actual text
                    // line instead of touching the adjusted caret point.
                    (caret_offset + 70.0 * s).max(95.0 * s)
                };
                let below_top = ly + caret_offset;
                let available_below = (screen_h - below_top).max(0.0);
                let available_above = (ly - above_gap).max(0.0);
                let place_above = if slack_positioning {
                    true
                } else {
                    desired_win_h > available_below && available_above >= available_below
                };
                let side_available = if place_above { available_above } else { available_below };
                if side_available > 0.0 && desired_win_h > side_available {
                    // If the caret is near the bottom of the screen/document,
                    // shrink the panel to the space on the chosen side instead
                    // of clamping it back over the typing line.
                    win_h = side_available.min(screen_h).max(60.0 * s);
                    if win_h > side_available {
                        win_h = side_available;
                    }
                }
                let pos_y = if place_above {
                    (ly - above_gap - win_h).max(0.0)
                } else {
                    let max_y = (screen_h - win_h).max(0.0);
                    below_top.min(max_y)
                };
                let pos_x = if slack_positioning && place_above {
                    // macOS Slack exposes unreliable caret bounds, so we use the
                    // AX text-field estimate and center the popup over that point.
                    // The old side offset pushed the panel far to the right of
                    // the compose box on narrower Slack windows.
                    lx - (win_w * 0.5)
                } else {
                    lx + self.platform.caret_offset_right()
                }.min((screen_w - win_w).max(0.0)).max(0.0);

                next_outer_pos = Some(egui::pos2(pos_x, pos_y));
            }
        }

        // Always update window size (even when unpinned, so Cmd+scroll works)
        // — but never while minimised, see is_minimised note above.
        if !is_minimised {
            ctx.send_viewport_cmd(egui::ViewportCommand::InnerSize(egui::vec2(win_w, win_h)));
            if let Some(pos) = next_outer_pos {
                ctx.send_viewport_cmd(egui::ViewportCommand::OuterPosition(pos));
            }
        }

        // Repaint at 200ms interval — fast enough for responsive UI, avoids burning CPU.
        // NEVER use request_repaint() (no delay) — causes tight loop with COM calls.
        ctx.request_repaint_after(Duration::from_millis(200));

        // Trigger the one-time update toast when a NEW version (one we
        // haven't toasted for yet) becomes Available. Show it for 8s,
        // then auto-dismiss and persist the version so it stays quiet
        // on subsequent launches. The user always has the gear-icon
        // dot + the Settings banner as fallback discovery paths.
        if let crate::updates::Status::Available { version } = self.update_service.status() {
            if version != self.last_notified_update_version && self.update_toast.is_none() {
                self.update_toast = Some((
                    version.clone(),
                    Instant::now() + Duration::from_secs(8),
                ));
                // Persist immediately so a crash or quick close still
                // advances past this version. Cheap (single small JSON file).
                self.last_notified_update_version = version.clone();
                let mut s = load_settings();
                s.last_notified_update_version = version;
                save_settings(&s);
            }
        }

        // Style
        // Clear the default background so transparency works
        // Determine tab indicators
        let has_grammar = !self.grammar_errors.is_empty()
            || self.writing_errors.iter()
                .any(|e| {
                    !e.ignored
                        && error_paragraph_matches_surface(
                            &e.paragraph_id,
                            &active_error_bridge,
                            macos_word_foreground,
                        )
                        && writing_error_has_visible_panel_text(e)
                });

        let theme = theme_for(self.theme);
        // Flip egui's light/dark visuals so widget chrome (scrollbars, button
        // backgrounds, checkboxes) doesn't clash with the theme bg.
        let theme_is_dark = self.theme == 3;
        ctx.set_visuals(if theme_is_dark { egui::Visuals::dark() } else { egui::Visuals::light() });
        ctx.style_mut(|style| {
            // Tint default text to theme.text WITHOUT overriding explicit
            // RichText::color() — icons with semantic red/green/blue stay
            // distinguishable in dark mode. `override_text_color` would
            // wash them all out.
            style.visuals.widgets.noninteractive.fg_stroke.color = theme.text;
        });
        // Stroke: a subtle darker (light theme) / lighter (dark theme) shade of
        // bg for the frame border.
        let stroke_col = {
            let [r, g, b, _] = theme.bg.to_array();
            if theme_is_dark {
                egui::Color32::from_rgb(
                    r.saturating_add(25),
                    g.saturating_add(25),
                    b.saturating_add(25),
                )
            } else {
                egui::Color32::from_rgb(
                    r.saturating_sub(40),
                    g.saturating_sub(40),
                    b.saturating_sub(40),
                )
            }
        };
        let border_rect = ctx.content_rect().shrink(0.5);
        ctx.layer_painter(egui::LayerId::new(
            egui::Order::Foreground,
            egui::Id::new("spell_window_border"),
        ))
        .rect_stroke(
            border_rect,
            0.0,
            egui::Stroke::new(1.0, stroke_col),
            egui::StrokeKind::Inside,
        );
        let toolbar_frame = egui::Frame::new()
            .fill(theme.bg)
            .stroke(egui::Stroke::new(1.0, stroke_col))
            .inner_margin(egui::Margin::symmetric(5, 3));
        let content_frame = egui::Frame::new()
            .fill(theme.bg)
            .stroke(egui::Stroke::new(1.0, stroke_col))
            .inner_margin(egui::Margin { left: 5, right: 5, top: 2, bottom: 5 });

        // Startup loading status bar
        if self.startup_rx.is_some() {
            egui::TopBottomPanel::bottom("startup_status").frame(
                egui::Frame::new()
                    .fill(egui::Color32::from_rgb(245, 245, 225))
                    .inner_margin(egui::Margin::symmetric(8, 3))
            ).show(ctx, |ui| {
                ui.horizontal(|ui| {
                    ui.spinner();
                    let progress = self.startup_done.len() as f32 / self.startup_total as f32;
                    let model_label = language_model_label_for_ui(ui_copy_for(self.ui_language.code()));
                    let loading: Vec<&str> = [model_label]
                        .iter()
                        .filter(|s| !self.startup_done.iter().any(|d| d.starts_with(*s)))
                        .copied()
                        .collect();
                    let label = if loading.is_empty() {
                        self.ui_language.ui_ready().to_string()
                    } else {
                        self.ui_language.ui_loading(&loading.join(", "))
                    };
                    ui.add(egui::ProgressBar::new(progress)
                        .text(label)
                        .desired_width(ui.available_width())
                        .desired_height(14.0));
                });
            });
            ctx.request_repaint_after(Duration::from_millis(100));
        }

        // Toolbar at bottom
        let tts_speaking = tts::is_speaking();
        let ocr_is_busy = self.ocr_receiver.is_some();
        let icon_size = 20.0 * s;
        egui::TopBottomPanel::top("toolbar").frame(toolbar_frame).show(ctx, |ui| {
            let header_resp = ui.horizontal(|ui| {
                // Same gap between every toolbar icon.
                ui.spacing_mut().item_spacing.x = 6.0 * s;
                let sep = egui::Color32::from_rgb(180, 170, 140);
                let active = egui::Color32::from_rgb(0, 70, 160);
                let inactive = egui::Color32::from_rgb(100, 100, 100);

                // --- Left side: 💡 ✏ | 🎤 ▶ ---
                // Bulb and pencil are mutually exclusive content tabs.
                // Clicking the active tab toggles that panel; clicking the
                // inactive tab selects it and turns it on.

                // 💡 Forslag — toggle word/next-word suggestions panel
                let bulb_color = if self.show_completions && self.selected_tab == 0 { active } else { inactive };
                let bulb_resp = ax_icon(ui,
                    "\u{1F4A1}", icon_size, bulb_color,
                    self.ui_language.ui_suggestions(),
                );
                if toolbar_clicked(ui, &bulb_resp, toolbar_mouse_down_click) {
                    if self.selected_tab == 0 {
                        self.show_completions = !self.show_completions;
                    } else {
                        self.selected_tab = 0;
                        self.show_completions = true;
                    }
                    // Stamp the click time so the per-frame auto-switch at
                    // line ~6925 doesn't immediately flip the tab back when
                    // the user clicked into an empty-content tab on purpose.
                    self.manual_tab_click_at = Some(Instant::now());
                    let mut s = load_settings();
                    s.show_completions = self.show_completions;
                    save_settings(&s);
                }

                // ✏ Grammatikk — toggle grammar/spelling errors panel.
                // Color: red when errors+enabled, green when clean+enabled,
                // grey when disabled.
                // Pen is a global status indicator: red when there are
                // active errors, green when clean. Independent of which tab
                // is selected — the user needs to see "you have errors"
                // even when they're looking at the suggestions tab.
                let pen_color = if !self.show_grammar {
                    inactive
                } else if has_grammar {
                    egui::Color32::from_rgb(220, 50, 50)
                } else {
                    // Clean: same blue as the other active icons; red stays
                    // reserved for "you have errors".
                    active
                };
                let pen_resp = ax_icon(ui,
                    "\u{270F}", icon_size, pen_color,
                    self.ui_language.ui_grammar(),
                );
                if toolbar_clicked(ui, &pen_resp, toolbar_mouse_down_click) {
                    if self.selected_tab == 1 {
                        self.show_grammar = !self.show_grammar;
                    } else {
                        self.selected_tab = 1;
                        self.show_grammar = true;
                    }
                    // Match the bulb-click stamp so a manual pencil click
                    // also survives the next auto-switch evaluation.
                    self.manual_tab_click_at = Some(Instant::now());
                    let mut s = load_settings();
                    s.show_grammar = self.show_grammar;
                    save_settings(&s);
                }

                ui.add_space(8.0 * s);

                // 🎤 Microphone slot: 🎤 idle, ■ recording, ⏳ transcribing
                let mic_recording = stt::is_recording() || self.mic_transcribing;
                if mic_recording {
                    if self.mic_transcribing {
                        ui.add(egui::Label::new(
                            egui::RichText::new("⏳").size(13.0 * s)
                        )).on_hover_text(self.ui_language.ui_transcribing());
                    } else {
                        let stop_resp = ui.add(egui::Button::new(
                            egui::RichText::new("■").size(12.0 * s).color(egui::Color32::WHITE)
                        ).fill(egui::Color32::from_rgb(200, 40, 40))
                         .min_size(egui::vec2(28.0 * s, 28.0 * s))
                        ).on_hover_text(self.ui_language.ui_stop_recording());
                        if response_clicked(ui, &stop_resp, toolbar_mouse_down_click) {
                            if let Some(handle) = &self.mic_handle {
                                handle.stop();
                                self.mic_transcribing = true;
                                self.mic_waiting_final_since = Some(Instant::now());
                            }
                        }
                    }
                } else if self.whisper_loading {
                    ui.add(egui::Label::new(
                        egui::RichText::new("⏳").size(13.0 * s)
                    )).on_hover_text(self.ui_language.ui_loading_speech_model());
                    ctx.request_repaint_after(Duration::from_millis(100));
                } else {
                    let mic_color = inactive;
                    let whisper_ready = self.whisper_engine.is_some();
                    let mic_resp = ax_icon(ui,
                        "\u{1F3A4}", icon_size, mic_color,
                        self.ui_language.ui_speech_recognition(),
                    );
                    if toolbar_clicked(ui, &mic_resp, toolbar_mouse_down_click) {
                        if whisper_ready {
                            // Models already loaded — start recording immediately
                            self.start_recording_with_loaded_whisper();
                        } else {
                            #[cfg(target_os = "macos")]
                            {
                                // macOS: live streaming with Apple SFSpeechRecognizer
                                let stt_code = self.language.stt_language_code();
                                match stt::start_recording_live(stt_code) {
                                    Ok(handle) => {
                                        log!("Microphone recording started (Apple STT, language={})", stt_code);
                                        self.mic_handle = Some(handle);
                                        self.mic_result_text = None;
                                    }
                                    Err(e) => log!("Microphone error: {}", e),
                                }
                            }
                            #[cfg(target_os = "windows")]
                            {
                                self.start_windows_whisper_download_or_load();
                            }
                        }
                    }
                }

                // ▶ Speak selection (same group as 🎤)
                if tts_speaking || ocr_is_busy {
                    let stop_resp = ui.add(egui::Button::new(
                        egui::RichText::new("■").size(12.0 * s).color(egui::Color32::WHITE)
                    ).fill(egui::Color32::from_rgb(200, 40, 40))
                     .min_size(egui::vec2(28.0 * s, 28.0 * s))
                    ).on_hover_text(self.ui_language.ui_stop_reading());
                    if response_clicked(ui, &stop_resp, toolbar_mouse_down_click) {
                        tts::stop_speaking();
                        self.ocr_text = None;
                    }
                } else {
                    let speak_resp = ax_icon(ui,
                        "▶", icon_size, inactive,
                        self.ui_language.ui_read_selected_text(),
                    );
                    if toolbar_clicked(ui, &speak_resp, toolbar_mouse_down_click) {
                        log!("Speak button clicked!");
                        match self.manager.read_selected_text().or_else(|| self.platform.read_selected_text()) {
                            Some(text) => {
                                let trimmed = text.trim();
                                log!("Selected text: '{}'", trimmed);
                                if !trimmed.is_empty() {
                                    tts::speak_selected_text(trimmed, self.language.code());
                                }
                            }
                            None => {
                                log!("No selected text found");
                            }
                        }
                    }
                }


                self.dedup_writing_errors();

                // --- Error count + AI fix button (only when grammar panel visible) ---
                // Show the badge in the same writing-app contexts where the
                // pencil panel can render, not just Word.
                let badge_in_writing_app = self.platform.is_writing_app(&fg_for_layout)
                    && !matches!(fg_for_layout_kind, platform::AppKind::OurApp)
                    && !suppress_panels_for_viewer;
                if self.show_grammar && badge_in_writing_app {
                    let err_count = self.writing_errors.iter()
                        .filter(|e| {
                            !e.ignored
                                && error_paragraph_matches_surface(
                                    &e.paragraph_id,
                                    &active_error_bridge,
                                    macos_word_foreground,
                                )
                                && e.rule_name != "llm_correction"
                                && writing_error_has_visible_panel_text(e)
                        })
                        .count();
                    if err_count > 0 {
                        ui.add_space(8.0);
                        ui.label(egui::RichText::new(self.ui_language.ui_tip()).size(11.0 * s).color(egui::Color32::from_rgb(120, 120, 120)));
                        ui.label(egui::RichText::new(format!("{}", err_count)).size(12.0 * s).strong().color(egui::Color32::from_rgb(180, 60, 60)));
                        if !self.llm_waiting {
                            let fix_all_resp = ax_icon(ui,
                                "✨", 18.0 * s, egui::Color32::from_rgb(0, 120, 220),
                                self.ui_language.ui_ai_fix_all(),
                            );
                            if toolbar_clicked(ui, &fix_all_resp, toolbar_mouse_down_click) {
                                // Apply local suggestions for every active
                                // error via the find-and-replace queue. No
                                // LLM dependency — works even when no AI
                                // backend is configured (the previous
                                // dispatch_llm_fix_all() returned silently
                                // when llm_actor was None, so the click
                                // looked broken to users testing without
                                // an AI endpoint).
                                self.dispatch_local_fix_all();
                            }
                        }
                    }
                }

                // --- Right side: drag area, 📌 ⚙ – ✕ ---
                let remaining = ui.available_rect_before_wrap();
                // Reserve the four trailing controls and their gaps before allocating the drag area.
                let right_w = 4.0 * (toolbar_button_side(icon_size) + ui.spacing().item_spacing.x) + 5.0 * s;
                let drag_rect = egui::Rect::from_min_max(
                    remaining.min,
                    egui::pos2((remaining.max.x - right_w).max(remaining.min.x), remaining.max.y),
                );
                let drag_resp = ui.allocate_rect(drag_rect, egui::Sense::drag());
                if drag_resp.drag_started() && !self.follow_cursor {
                    ctx.send_viewport_cmd(egui::ViewportCommand::StartDrag);
                }

                // 📌 Follow cursor toggle
                let pin_color = if self.follow_cursor { active } else { inactive };
                // Phase 14: UI strings come from the runtime-selected
                // language stored on ContextApp.
                let pin_tooltip = if self.follow_cursor {
                    self.ui_language.ui_pin_cursor_on()
                } else {
                    self.ui_language.ui_pin_cursor_off()
                };
                let pin_resp = ax_icon(ui,
                    "\u{1F4CC}", icon_size, pin_color,
                    pin_tooltip,
                );
                if toolbar_clicked(ui, &pin_resp, toolbar_mouse_down_click) {
                    self.follow_cursor = !self.follow_cursor;
                }

                // ⚙ Settings — with a red badge dot on the top-right corner
                // when an update is available. Click takes the user into the
                // Settings window where the existing "Last ned og start på
                // nytt" banner sits. Slack-style — no modal, no startup
                // popup, just a persistent visual cue.
                let settings_color = if self.show_settings_window { active } else { inactive };
                let update_available = matches!(
                    self.update_service.status(),
                    crate::updates::Status::Available { .. }
                );
                let gear_resp = ax_icon(
                    ui,
                    "\u{2699}", icon_size, settings_color,
                    self.ui_language.ui_settings(),
                );
                if update_available {
                    // Paint a small filled circle in the gear icon's
                    // top-right quadrant. Radius scales with the icon font
                    // (4 px at 1× scale), and we place it just inside the
                    // icon's bounding rect so it visually attaches.
                    let r = gear_resp.rect;
                    let dot_radius = 4.0 * s;
                    let dot_center = egui::pos2(
                        r.right() - dot_radius * 0.5,
                        r.top() + dot_radius * 0.5,
                    );
                    ui.painter().circle_filled(
                        dot_center,
                        dot_radius,
                        egui::Color32::from_rgb(220, 50, 50),
                    );
                }
                if toolbar_clicked(ui, &gear_resp, toolbar_mouse_down_click) {
                    self.show_settings_window = !self.show_settings_window;
                }

                // ▁ Minimize
                let minimize_resp = ax_icon(ui,
                    "–", icon_size, inactive,
                    self.ui_language.ui_minimize(),
                );
                // OS window state must use a completed click. The mouse-down
                // fallback used by ordinary toolbar actions can be replayed
                // while a minimized viewport is being restored.
                if minimize_resp.clicked() {
                    // Drop AlwaysOnTop FIRST, otherwise Windows iconises a
                    // borderless WS_EX_TOPMOST popup without leaving a taskbar
                    // entry. The next update() frame will see is_minimised=true
                    // and skip the WindowLevel re-assert, so AlwaysOnTop stays
                    // off until the window is restored.
                    ctx.send_viewport_cmd(egui::ViewportCommand::WindowLevel(egui::WindowLevel::Normal));
                    self.last_window_always_on_top = Some(false);
                    #[cfg(target_os = "macos")]
                    {
                        self.mac_manual_minimized = true;
                    }
                    ctx.send_viewport_cmd(egui::ViewportCommand::Minimized(true));
                }

                // ✕ Close
                let close_resp = ax_close_icon(ui,
                    icon_size, egui::Color32::from_rgb(120, 120, 120),
                    self.ui_language.ui_close(),
                );
                if toolbar_clicked(ui, &close_resp, toolbar_mouse_down_click) {
                    ctx.send_viewport_cmd(egui::ViewportCommand::Close);
                }
                ui.add_space(5.0 * s);
            }).response;
            // Drag is handled by the left-side drag_rect above, which
            // intentionally stops before the icon strip (right_w). Adding a
            // second Sense::drag() to the full header_resp overlapped the
            // pin/gear/min/X hit-rects and ate clicks once the popup was
            // unpinned, breaking the close/minimise/pin buttons.
            let _ = header_resp;
        });

        // Update toast — anchored at the bottom of the main popup. Renders
        // ABOVE the central panel so it visually sits at the bottom edge
        // of the popup. Auto-dismisses at the deadline; click clears it
        // immediately and opens Settings where the full update banner
        // (with the "Last ned og start på nytt" button) lives.
        if let Some((toast_version, deadline)) = self.update_toast.clone() {
            if Instant::now() >= deadline {
                self.update_toast = None;
            } else {
                let toast_copy = ui_copy_for(self.ui_language.code());
                egui::TopBottomPanel::bottom("update_toast")
                    .exact_height(update_toast_height(s))
                    .frame(
                        egui::Frame::new()
                            .fill(egui::Color32::from_rgb(0, 100, 180))
                            .inner_margin(egui::Margin::symmetric(10, 4)),
                    )
                    .show(ctx, |ui| {
                        let mut close_clicked = false;
                        let resp = ui.horizontal(|ui| {
                            let close_side = 14.0 * s;
                            let text_width = (ui.available_width() - close_side - 10.0 * s).max(80.0);
                            ui.add_sized(
                                [text_width, 18.0 * s],
                                egui::Label::new(
                                    egui::RichText::new(toast_copy.update_toast(&toast_version))
                                        .size(11.0 * s)
                                        .color(egui::Color32::WHITE),
                                )
                                .truncate(),
                            );
                            ui.with_layout(
                                egui::Layout::right_to_left(egui::Align::Center),
                                |ui| {
                                    let side = close_side;
                                    let (rect, close) = ui.allocate_exact_size(
                                        egui::vec2(side, side),
                                        egui::Sense::click() | egui::Sense::hover(),
                                    );
                                    let close = close.on_hover_text(toast_copy.close());
                                    if close.hovered() {
                                        ui.ctx().set_cursor_icon(egui::CursorIcon::PointingHand);
                                    }
                                    let color = egui::Color32::from_rgb(220, 220, 230);
                                    let stroke = egui::Stroke::new((1.5 * s).max(1.0), color);
                                    let pad = 4.0 * s;
                                    ui.painter().line_segment(
                                        [
                                            rect.left_top() + egui::vec2(pad, pad),
                                            rect.right_bottom() - egui::vec2(pad, pad),
                                        ],
                                        stroke,
                                    );
                                    ui.painter().line_segment(
                                        [
                                            rect.right_top() + egui::vec2(-pad, pad),
                                            rect.left_bottom() + egui::vec2(pad, -pad),
                                        ],
                                        stroke,
                                    );
                                    if response_clicked(ui, &close, true) {
                                        close_clicked = true;
                                    }
                                },
                            );
                        });
                        if close_clicked {
                            self.update_toast = None;
                        } else {
                            let toast_resp = resp.response.interact(egui::Sense::click());
                            if response_clicked(ui, &toast_resp, true) {
                                self.update_toast = None;
                                self.show_settings_window = true;
                            }
                        }
                    });
                // Force a quick repaint so the deadline-based dismiss
                // happens promptly rather than waiting for the next
                // 200 ms tick.
                ctx.request_repaint_after(Duration::from_millis(200));
            }
        }

        egui::CentralPanel::default().frame(content_frame).show(ctx, |ui| {
            // === Whisper transcription result — shown in separate centered window ===
            // (rendering happens below via show_viewport_immediate)

            // === Panel: Grammar (rendered first when both shown so errors —
            // the more critical signal — appear at the top of the popup) ===
            // Original tab-1 block lives below; we just early-flag it via a
            // local. Both panels are independent now: bulb toggles
            // show_completions, pencil toggles show_grammar.

            // === Panel: Suggestions (was Tab 0 — 💡 bulb) ===
            // Renders only when there are completions to show, so an idle
            // popup is just the toolbar (no empty space below). Tab-intercept
            // wiring still needs the surrounding `if self.show_completions`
            // so we keep claiming/releasing Tab when the user manually
            // disabled the bulb panel via the toolbar toggle.
            if self.selected_tab != 0 || !self.show_completions {
                self.platform.set_tab_intercept(false);
                self.selection_mode = false;
            }
            if !suppress_panels_for_viewer && self.selected_tab == 0 && self.show_completions {
                let has_sugg = !self.completions.is_empty() || !self.open_completions.is_empty();
                if has_sugg && !self.selection_mode { self.platform.set_tab_intercept(true); }
                else if !has_sugg { self.platform.set_tab_intercept(false); self.selection_mode = false; }

                if !has_sugg {
                    let model_label = language_model_label_for_ui(ui_copy_for(self.ui_language.code()));
                    if self.startup_rx.is_some() {
                        ui.horizontal(|ui| {
                            ui.spinner();
                            ui.label(
                                egui::RichText::new(self.ui_language.ui_loading(model_label))
                                    .size(11.0 * s)
                                    .color(theme.muted),
                            );
                        });
                    } else if !self.bert_ready && !self.load_errors.is_empty() {
                        let detail = self.load_errors.first().map(String::as_str).unwrap_or("");
                        let status = if self.language.code() == "en" {
                            format!("{} not ready", model_label)
                        } else {
                            format!("{} ikke klar", model_label)
                        };
                        let resp = ui.label(
                            egui::RichText::new(status)
                                .size(11.0 * s)
                                .color(theme.err),
                        );
                        if !detail.is_empty() {
                            resp.on_hover_text(detail);
                        }
                    }
                }

                if self.platform.take_tab_press() && has_sugg {
                    self.selection_mode = true;
                    self.selected_completion = Some(0);
                    ctx.send_viewport_cmd(egui::ViewportCommand::Focus);
                    self.selected_column = if !self.completions.is_empty() { 0 } else { 1 };
                    ctx.send_viewport_cmd(egui::ViewportCommand::Focus);
                }

                // Selection mode keyboard handling is at the top of update()
                if !self.completions.is_empty() || !self.open_completions.is_empty() {

                    let sel = self.selected_completion;
                    let mut clicked_word: Option<(String, usize)> = None; // (word, column: 0=left, 1=right)
                    let has_dual = !self.open_completions.is_empty() && !self.completions.is_empty();
                    let has_right_only = !self.open_completions.is_empty() && self.completions.is_empty();

                    let has_tts = tts::tts_available();
                    let icon_w: f32 = if has_tts { 22.0 * s } else { 0.0 };
                    // Column headings, so pupils can tell "finish this word"
                    // from "next word".
                    let (head_complete, head_next) = match self.ui_language.code() {
                        "en" => ("Complete word", "Next word"),
                        _ => ("Fullfør ordet", "Neste ord"),
                    };
                    let heading = |ui: &mut egui::Ui, text: &str, w: f32| {
                        let (rect, _) = ui.allocate_exact_size(egui::vec2(w, 16.0 * s), egui::Sense::hover());
                        ui.painter().text(
                            egui::pos2(rect.min.x + icon_w, rect.center().y),
                            egui::Align2::LEFT_CENTER,
                            text.to_uppercase(),
                            egui::FontId::proportional(9.5 * s),
                            theme.muted,
                        );
                    };
                    let completions_hover_zoom = self.hover_zoom;
                    let render_row = |ui: &mut egui::Ui, comp: &Completion, _idx: usize, is_selected: bool, is_top: bool, col_width: f32| -> (bool, bool) {
                        let marker = if is_selected { "▸ " } else { "  " };
                        let text = format!("{}{}", marker, comp.word);
                        let row_h = (if is_top || is_selected { 22.0 } else { 20.0 }) * s;

                        // Single allocation for the whole row
                        let (rect, resp) = ui.allocate_exact_size(
                            egui::vec2(col_width, row_h),
                            egui::Sense::click() | egui::Sense::hover(),
                        );
                        let hovered = resp.hovered();
                        let resp = if completions_hover_zoom {
                            let word_for_hover = comp.word.clone();
                            resp.on_hover_ui(|ui| {
                                ui.set_max_width(600.0);
                                ui.label(egui::RichText::new(letter_spaced(&word_for_hover))
                                    .size(28.0)
                                    .strong()
                                    .color(theme.info));
                            })
                        } else { resp };
                        if is_selected {
                            ui.painter().rect_filled(rect, 4.0, theme.info);
                        } else if hovered {
                            ui.painter().rect_filled(rect, 4.0, tint_bg(theme.bg, theme.info, 0.15));
                        } else if is_top {
                            // Best suggestion: soft green chip, not just green text.
                            ui.painter().rect_filled(rect, 4.0, tint_bg(theme.bg, theme.ok, 0.12));
                        }

                        // Speaker icon at the left edge, vertically centered
                        let mut spoke = false;
                        if has_tts {
                            let icon_fg = if is_selected { egui::Color32::from_rgba_premultiplied(230, 230, 230, 255) }
                                else { theme.muted };
                            let icon_center = egui::pos2(rect.min.x + icon_w * 0.5, rect.center().y);
                            ui.painter().text(icon_center, egui::Align2::CENTER_CENTER, "🔊", egui::FontId::proportional(12.0 * s), icon_fg);

                            // Check if click was in the icon area
                            if response_clicked(ui, &resp, toolbar_mouse_down_click) {
                                if let Some(pos) = resp.interact_pointer_pos() {
                                    if pos.x < rect.min.x + icon_w {
                                        tts::speak_word(&comp.word);
                                        spoke = true;
                                    }
                                }
                            }
                        }

                        let fg = if is_selected { egui::Color32::WHITE }
                            else if hovered { theme.info }
                            else if is_top { theme.ok }
                            else { theme.text };
                        let font_size = (if is_top || is_selected || hovered { 13.0 } else { 12.0 }) * s;
                        let text_x = rect.min.x + icon_w;
                        // Vertically center the text in the row
                        let text_y = rect.center().y;
                        ui.painter().text(egui::pos2(text_x, text_y), egui::Align2::LEFT_CENTER, text, egui::FontId::proportional(font_size), fg);
                        if hovered { ui.ctx().set_cursor_icon(egui::CursorIcon::PointingHand); }
                        (response_clicked(ui, &resp, toolbar_mouse_down_click) && !spoke, spoke)
                    };

                    if has_dual {
                        let avail_w = ui.available_width();
                        let col_w = (avail_w - 2.0) / 2.0;
                        let max_rows = self.completions.len().max(self.open_completions.len());
                        ui.horizontal(|ui| {
                            heading(ui, head_complete, col_w);
                            ui.add_space(2.0);
                            heading(ui, head_next, col_w);
                        });
                        for row in 0..max_rows {
                            ui.horizontal(|ui| {
                                if row < self.completions.len() {
                                    let comp = &self.completions[row];
                                    let is_sel = self.selected_column == 0 && sel == Some(row);
                                    let is_top = row == 0 && sel.is_none();
                                    let (clicked, _) = render_row(ui, comp, row, is_sel, is_top, col_w);
                                    if clicked { clicked_word = Some((comp.word.clone(), 0)); }
                                } else {
                                    ui.allocate_exact_size(egui::vec2(col_w, 20.0 * s), egui::Sense::hover());
                                }
                                ui.add_space(2.0);
                                if row < self.open_completions.len() {
                                    let comp = &self.open_completions[row];
                                    let is_sel = self.selected_column == 1 && sel == Some(row);
                                    let (clicked, _) = render_row(ui, comp, row + 100, is_sel, false, col_w);
                                    if clicked { clicked_word = Some((comp.word.clone(), 1)); }
                                }
                            });
                        }
                    } else if has_right_only {
                        // No prefix typed — show right column (next-word predictions) as single list
                        let avail_w = ui.available_width();
                        heading(ui, head_next, avail_w);
                        for (i, comp) in self.open_completions.iter().enumerate() {
                            let is_sel = sel == Some(i);
                            let is_top = i == 0 && sel.is_none();
                            let (clicked, _) = render_row(ui, comp, i, is_sel, is_top, avail_w);
                            if clicked { clicked_word = Some((comp.word.clone(), 1)); }
                        }
                    } else {
                        let avail_w = ui.available_width();
                        for (i, comp) in self.completions.iter().enumerate() {
                            let is_sel = sel == Some(i);
                            let is_top = i == 0 && sel.is_none();
                            let (clicked, _) = render_row(ui, comp, i, is_sel, is_top, avail_w);
                            if clicked { clicked_word = Some((comp.word.clone(), 0)); }
                        }
                    }


                    if let Some((word, col)) = clicked_word {
                        let prefix = self.context.word.clone();
                        log!("CLICKED word: '{}' col={} replacing '{}'", word, col, prefix);
                        // JS paragraph rewrite via bridge
                        self.manager.replace_word(&format!("{}|{}", prefix, word));
                        // Return focus to the writing app so the caret keeps
                        // blinking in Word/Slack/Notes. macOS uses the PID via
                        // System Events; Windows uses HWND via SetForegroundWindow.
                        // Both dispatched off-thread so the main loop never blocks.
                        let word_pid = self.manager.last_user_pid;
                        if word_pid > 0 {
                            std::thread::spawn(move || {
                                let _ = std::process::Command::new("osascript").arg("-e")
                                    .arg(format!(r#"tell application "System Events"
                                        set frontProcess to first application process whose unix id is {}
                                        set frontmost of frontProcess to true
                                    end tell"#, word_pid)).output();
                            });
                        }
                        #[cfg(target_os = "windows")]
                        if let Some(handle) = self.app_handle {
                            std::thread::spawn(move || unsafe {
                                use windows::Win32::Foundation::HWND;
                                use windows::Win32::UI::WindowsAndMessaging::SetForegroundWindow;
                                let _ = SetForegroundWindow(HWND(handle as *mut _));
                            });
                        }
                        self.completions.clear();
                        self.open_completions.clear();
                        self.selected_completion = None;
                        self.selection_mode = false;
                    }
                }
            }

            // === Panel: Grammar (was Tab 1 — ✏ pencil) ===
            // Renders when show_grammar is on AND there's actually
            // something to display: an active error, the scanning
            // spinner, or the AI-correction spinner. The "Ingen feil
            // funnet" green placeholder used to render whenever the
            // panel was enabled-but-empty; Petter's feedback was that
            // the popup should collapse to the toolbar in that state
            // (the toolbar's pencil icon stays green to signal clean,
            // which is enough).
            let has_active_errors_render =
                !suppress_panels_for_viewer && self.writing_errors.iter()
                    .any(|e| {
                        !e.ignored
                            && error_paragraph_matches_surface(
                                &e.paragraph_id,
                                &active_error_bridge,
                                macos_word_foreground,
                            )
                            && writing_error_has_visible_panel_text(e)
                    });
            let show_scanning = self.grammar_scanning && self.grammar_queue_total > 0;
            if !suppress_panels_for_viewer
                && self.selected_tab == 1
                && self.show_grammar
                && (has_active_errors_render || show_scanning || self.llm_waiting)
            {
                // Visual separator when the bulb panel is rendering above.
                let bulb_rendering = self.selected_tab == 0
                    && self.show_completions
                    && (!self.completions.is_empty() || !self.open_completions.is_empty());
                if bulb_rendering {
                    ui.add_space(4.0 * s);
                    ui.separator();
                    ui.add_space(2.0 * s);
                }
                // Show scanning indicator while grammar queue is draining
                if self.grammar_scanning && self.grammar_queue_total > 0 {
                    let done = self.grammar_queue_total - self.grammar_queue.len();
                    let progress = done as f32 / self.grammar_queue_total as f32;
                    ui.horizontal(|ui| {
                        ui.spinner();
                        ui.add(egui::ProgressBar::new(progress)
                            .text(format!("{}/{}", done, self.grammar_queue_total))
                            .desired_width(ui.available_width() - 30.0)
                            .desired_height(14.0));
                    });
                    ui.add_space(2.0);
                }

                let mut active_errors: Vec<usize> = self.writing_errors.iter()
                    .enumerate()
                    .filter(|(_, e)| {
                        !e.ignored
                            && error_paragraph_matches_surface(
                                &e.paragraph_id,
                                &active_error_bridge,
                                macos_word_foreground,
                            )
                            && writing_error_has_visible_panel_text(e)
                    })
                    .map(|(i, _)| i)
                    .collect();
                // Sort: focused error first, then SentenceBoundary, Grammar, Spelling
                let focused = self.focused_error_idx;
                active_errors.sort_by_key(|&i| {
                    let is_focused = focused == Some(i);
                    let is_pinned = self.writing_errors[i].pinned;
                    // Focused/pinned → 0, rest sorted by category
                    if is_focused || is_pinned { (0, 0) }
                    else {
                        let cat = match self.writing_errors[i].category {
                            ErrorCategory::SentenceBoundary => 0,
                            ErrorCategory::Grammar => 1,
                            ErrorCategory::Spelling => 2,
                        };
                        (1, cat)
                    }
                });

                if active_errors.is_empty() {
                    // No-op when there are no errors. The outer gate already
                    // ensures we only enter this block when there's an error,
                    // scan-in-progress, or AI-correction-in-progress, so we
                    // don't render the green "Ingen feil funnet" placeholder
                    // anymore. Scanning / AI-spinner cases above have already
                    // rendered their own indicator.
                } else {
                    // AI spinner shown inline when waiting
                    if self.llm_waiting {
                        ui.horizontal(|ui| {
                            let elapsed = self.llm_waiting_since.elapsed().as_secs();
                            let phases = ["🔄", "🔃"];
                            let phase = phases[(elapsed as usize) % phases.len()];
                            let pulse = if (self.llm_waiting_since.elapsed().as_millis() / 500) % 2 == 0 {
                                egui::Color32::from_rgb(0, 120, 220)
                            } else {
                                egui::Color32::from_rgb(60, 160, 240)
                            };
                            ui.label(egui::RichText::new(phase).size(16.0 * s));
                            ui.label(egui::RichText::new(self.ui_language.ui_ai_correcting_seconds(elapsed))
                                .size(12.0 * s).strong().color(pulse));
                            ctx.request_repaint_after(Duration::from_millis(500));
                        });
                    }

                    let mut action: Option<(usize, &str)> = None;
                    let mut clicked_candidate: Option<(usize, String)> = None;

                    // Group grammar errors by (sentence_context, doc_offset)
                    let mut shown_contexts: std::collections::HashSet<(String, usize)> = std::collections::HashSet::new();

                    let hover_zoom = self.hover_zoom;
                    egui::ScrollArea::vertical().max_height(ui.available_height() - 4.0).show(ui, |ui| {
                    let mut first_rendered = true;
                    for &idx in &active_errors {
                        let error = &self.writing_errors[idx];

                        // For grammar errors with position > 0, skip — they're shown as alternatives
                        // (but never skip the focused error — it must render for yellow highlight)
                        if matches!(error.category, ErrorCategory::Grammar) && error.position > 0
                            && self.focused_error_idx != Some(idx) && !error.pinned
                        {
                            if shown_contexts.contains(&(error.sentence_context.clone(), error.doc_offset)) {
                                continue;
                            }
                        }

                        // Extra breathing room between error cards (0.4 cm ≈ 15 px @ 96 DPI).
                        // Skip for the first rendered error — no need for a divider at the top.
                        if !first_rendered {
                            ui.add_space(15.0 * s);
                            ui.separator();
                        }
                        first_rendered = false;
                        let is_focused = self.focused_error_idx == Some(idx) || error.pinned;
                        let frame_resp = egui::Frame::NONE.show(ui, |ui| {
                            if matches!(error.category, ErrorCategory::SentenceBoundary) {
                                // --- Sentence boundary suggestion ---
                                let err_suggestion = error.suggestion.clone();
                                ui.horizontal(|ui| {
                                    if icon_button(ui, "👍", self.ui_language.ui_insert_period()) {
                                        action = Some((idx, "fix"));
                                    }
                                    if icon_button(ui, "👎", self.ui_language.ui_ignore()) {
                                        action = Some((idx, "ignore"));
                                    }
                                    if icon_button(ui, "🔊", self.ui_language.ui_read_aloud()) {
                                        tts::speak_word(&err_suggestion);
                                    }
                                    if self.manager.can_navigate_to_error(&error.paragraph_id) {
                                        if icon_button(ui, "⌖", self.ui_language.ui_show_in_document()) {
                                            action = Some((idx, "goto"));
                                        }
                                    }
                                });
                                ui.label(
                                    egui::RichText::new(self.ui_language.ui_missing_period())
                                        .size(11.0 * s)
                                        .strong()
                                        .color(theme.info),
                                );
                                // Show the suggested punctuated version
                                ui.label(
                                    egui::RichText::new(&error.suggestion)
                                        .size(11.0 * s)
                                        .color(theme.ok),
                                );
                                ui.label(
                                    egui::RichText::new(&error.explanation)
                                        .size(10.0 * s)
                                        .color(theme.muted),
                                );
                            } else if matches!(error.category, ErrorCategory::Grammar) {
                                shown_contexts.insert((error.sentence_context.clone(), error.doc_offset));
                                // Show all alternatives for this sentence occurrence
                                let ctx = error.sentence_context.clone();
                                let ctx_offset = error.doc_offset;
                                let alternatives: Vec<usize> = active_errors.iter()
                                    .filter(|&&i| {
                                        let e = &self.writing_errors[i];
                                        matches!(e.category, ErrorCategory::Grammar)
                                            && e.sentence_context == ctx
                                            && e.doc_offset == ctx_offset
                                            && !e.suggestion.is_empty()
                                    })
                                    .copied()
                                    .collect();

                                // Buttons on top line
                                let first_alt = alternatives.first().copied();
                                let first_suggestion = first_alt.map(|i| self.writing_errors[i].suggestion.clone()).unwrap_or_default();
                                let no_suggestion_text = if !error.error_word.is_empty() {
                                    error.error_word.clone()
                                } else {
                                    error.word.clone()
                                };
                                let read_text = if first_suggestion.is_empty() {
                                    no_suggestion_text.clone()
                                } else {
                                    first_suggestion.clone()
                                };
                                let err_rule = error.rule_name.clone();
                                let err_expl = error.explanation.clone();
                                let err_ctx = error.sentence_context.clone();
                                ui.horizontal(|ui| {
                                    if icon_button(ui, "👎", self.ui_language.ui_ignore()) {
                                        action = Some((idx, "ignore_group"));
                                    }
                                    if icon_button(ui, "🔊", self.ui_language.ui_read_aloud()) {
                                        tts::speak_word(&read_text);
                                    }
                                    if icon_button(ui, "💡", self.ui_language.ui_show_rule_info()) {
                                        let fix_idx = first_alt.unwrap_or(idx);
                                        // Extract LLM changes if present
                                        self.rule_info_llm_changes = if err_expl.starts_with("LLM_CHANGES:") {
                                            let json_end = err_expl.find('\n').unwrap_or(err_expl.len());
                                            let json_str = &err_expl[12..json_end];
                                            serde_json::from_str::<Vec<serde_json::Value>>(json_str)
                                                .unwrap_or_default()
                                                .iter()
                                                .filter_map(|v| {
                                                    let from = v["from"].as_str()?.to_string();
                                                    let to = v["to"].as_str()?.to_string();
                                                    let why = v["why"].as_str().unwrap_or("").to_string();
                                                    Some((from, to, why))
                                                })
                                                .collect()
                                        } else {
                                            Vec::new()
                                        };
                                        self.rule_info_window = Some((err_rule.clone(), err_expl.clone(), err_ctx.clone(), fix_idx, first_suggestion.clone()));
                                        self.rule_info_show_more = false;
                                    }
                                    if self.manager.can_navigate_to_error(&error.paragraph_id) {
                                        if icon_button(ui, "⌖", self.ui_language.ui_show_in_document()) {
                                            action = Some((idx, "goto"));
                                        }
                                    }
                                });
                                // Only the green suggestion — clickable to apply the fix.
                                // Original (red strikethrough) and explanation moved to
                                // the details popup to keep the card minimal.
                                if alternatives.is_empty() {
                                    ui.horizontal(|ui| {
                                        let speak_resp = ui.add(egui::Label::new(
                                            egui::RichText::new("\u{1F50A}").size(9.0 * s)
                                                .color(theme.muted)
                                        ).sense(egui::Sense::click()));
                                        if speak_resp.hovered() {
                                            ui.ctx().set_cursor_icon(egui::CursorIcon::PointingHand);
                                        }
                                        if response_clicked(ui, &speak_resp, toolbar_mouse_down_click) {
                                            tts::speak_word(&no_suggestion_text);
                                        }
                                        ui.label(
                                            egui::RichText::new(&no_suggestion_text)
                                                .size(12.0 * s)
                                                .strong()
                                                .color(theme.err),
                                        );
                                    });
                                    if !error.explanation.is_empty() {
                                        ui.label(
                                            egui::RichText::new(&error.explanation)
                                                .size(10.0 * s)
                                                .color(theme.muted),
                                        );
                                    }
                                } else {
                                    for &alt_idx in &alternatives {
                                        let alt = &self.writing_errors[alt_idx];
                                        let alt_resp = ui.add(egui::Label::new(
                                            egui::RichText::new(&alt.suggestion)
                                                .size(11.0 * s)
                                                .strong()
                                                .color(theme.ok),
                                        ).sense(egui::Sense::click()));
                                        if alt_resp.hovered() {
                                            ui.ctx().set_cursor_icon(egui::CursorIcon::PointingHand);
                                        }
                                        if response_clicked(ui, &alt_resp, toolbar_mouse_down_click) {
                                            action = Some((alt_idx, "fix"));
                                        }
                                    }
                                }
                                // Explanation intentionally omitted from the card — see
                                // the 💡 details popup.
                                if false && error.rule_name != "llm_correction" {
                                    if let Some(alt_idx) = first_alt {
                                        ui.label(
                                            egui::RichText::new(&self.writing_errors[alt_idx].explanation)
                                                .size(10.0 * s)
                                                .color(egui::Color32::from_rgb(100, 100, 100)),
                                        );
                                    }
                                }
                            } else {
                                // Spelling error layout:
                                // Row 1: 🔊 misspelled word (red) | buttons right-aligned
                                // Row 2+: 🔊 best pick (green) | 🔊 alternatives stacked
                                let err_word = error.word.clone();
                                ui.horizontal(|ui| {
                                    // Left: 🔊 + red misspelled word
                                    let err_speak_resp = ui.add(egui::Label::new(
                                        egui::RichText::new("🔊").size(9.0 * s)
                                            .color(theme.muted)
                                    ).sense(egui::Sense::click()));
                                    if err_speak_resp.hovered() {
                                        ui.ctx().set_cursor_icon(egui::CursorIcon::PointingHand);
                                    }
                                    if response_clicked(ui, &err_speak_resp, toolbar_mouse_down_click) {
                                        tts::speak_word(&err_word);
                                    }
                                    ui.label(
                                        egui::RichText::new(&error.word)
                                            .size(12.0 * s)
                                            .strong()
                                            .color(theme.err),
                                    );
                                    // Right: buttons right-aligned (rendered in reverse order
                                    // because right_to_left layout adds items from right to left).
                                    // 0.5 cm right padding so buttons don't hug the edge.
                                    ui.with_layout(egui::Layout::right_to_left(egui::Align::Center), |ui| {
                                        ui.add_space(19.0 * s);
                                        if self.manager.can_navigate_to_error(&error.paragraph_id) {
                                            if icon_button(ui, "⌖", self.ui_language.ui_show_in_document()) {
                                                action = Some((idx, "goto"));
                                            }
                                        }
                                        if icon_button(ui, "?", self.ui_language.ui_more_suggestions()) {
                                            action = Some((idx, "suggest"));
                                        }
                                        if icon_button(ui, "+", self.ui_language.ui_add_to_dictionary()) {
                                            action = Some((idx, "add_to_dict"));
                                        }
                                        if icon_button(ui, "👎", self.ui_language.ui_ignore()) {
                                            action = Some((idx, "ignore"));
                                        }
                                    });
                                });
                                // Best suggestion only — no alternatives column.
                                //
                                // The right-column "top_candidates" alternatives used to render
                                // here (e.g. "spoler, poler, søpler, eller" alongside the
                                // primary correction "epler"). Petter pointed out this looked
                                // like a duplicated next-word-suggestions panel inside every
                                // error row — visually competing with the bulb panel above and
                                // adding noise to what should be a focused "you wrote X, did
                                // you mean Y?" prompt. The "Vis mer" rule-info window still
                                // surfaces extra candidates when the user explicitly asks for
                                // them via the ? button.
                                if !error.suggestion.is_empty() {
                                    let best = error.suggestion.clone();
                                    ui.horizontal(|ui| {
                                        let speak_resp = ui.add(egui::Label::new(
                                            egui::RichText::new("🔊").size(9.0 * s)
                                                .color(theme.ok)
                                        ).sense(egui::Sense::click()));
                                        if speak_resp.hovered() {
                                            ui.ctx().set_cursor_icon(egui::CursorIcon::PointingHand);
                                        }
                                        if response_clicked(ui, &speak_resp, toolbar_mouse_down_click) {
                                            tts::speak_word(&best);
                                        }
                                        let best_for_hover = best.clone();
                                        let best_resp = ui.add(egui::Label::new(
                                            egui::RichText::new(&best)
                                                .size(13.0 * s)
                                                .strong()
                                                .color(theme.ok)
                                        ).sense(egui::Sense::click()));
                                        if best_resp.hovered() {
                                            ui.ctx().set_cursor_icon(egui::CursorIcon::PointingHand);
                                        }
                                        let best_resp = if hover_zoom {
                                            best_resp.on_hover_ui(|ui| {
                                                ui.set_max_width(600.0);
                                                ui.label(egui::RichText::new(letter_spaced(&best_for_hover))
                                                    .size(28.0)
                                                    .strong()
                                                    .color(theme.ok));
                                            })
                                        } else { best_resp };
                                        if response_clicked(ui, &best_resp, toolbar_mouse_down_click) {
                                            clicked_candidate = Some((idx, best.clone()));
                                        }
                                    });
                                }
                            }
                        });
                        if is_focused && !self.focused_error_scroll_done {
                            frame_resp.response.scroll_to_me(Some(egui::Align::Center));
                            self.focused_error_scroll_done = true;
                        }
                    }
                    }); // end ScrollArea

                    // Apply clicked candidate (deferred to avoid borrow conflict)
                    if let Some((idx, cand)) = clicked_candidate {
                        self.writing_errors[idx].suggestion = cand;
                        action = Some((idx, "fix"));
                        // Freeze window position as soon as we know a fix is coming
                        // — Word's subsequent select/replace would move the caret and
                        // jerk the window around otherwise.
                        self.goto_freeze_until = Some(Instant::now() + Duration::from_millis(800));
                    }

                    // Handle actions after rendering
                    if let Some((idx, act)) = action {
                        log!("ACTION received: act='{}' idx={}", act, idx);
                        // Clear pin when user acts on any error
                        if matches!(act, "fix" | "fix_candidate" | "ignore" | "ignore_group") {
                            self.writing_errors[idx].pinned = false;
                        }
                        match act {
                            "fix" | "fix_candidate" => {
                                let error = &self.writing_errors[idx];
                                let suggestion = error.suggestion.clone();
                                let word = error.word.clone();
                                let context = error.sentence_context.clone();
                                let off = error.doc_offset;
                                let para_id = error.paragraph_id.clone();
                                self.pending_fix = Some((word.clone(), suggestion.clone(), context, off, para_id));
                                // Freeze window position immediately on click. Word's
                                // find/select/replace moves the caret through intermediate
                                // positions, and polling also runs after this frame — so the
                                // window would jump if we waited until pending_fix processes.
                                self.goto_freeze_until = Some(Instant::now() + Duration::from_millis(800));
                                log!("FIX action: idx={} bridge='{}' word='{}' suggestion='{}'",
                                    idx, self.manager.active_bridge_name(),
                                    trunc(&word, 60), trunc(&suggestion, 60));
                                // Mark all alternatives for this sentence occurrence as ignored
                                let ctx = self.writing_errors[idx].sentence_context.clone();
                                let ctx_off = self.writing_errors[idx].doc_offset;
                                for e in &mut self.writing_errors {
                                    if e.sentence_context == ctx && e.doc_offset == ctx_off
                                        && (matches!(e.category, ErrorCategory::Grammar)
                                            || matches!(e.category, ErrorCategory::SentenceBoundary))
                                    {
                                        e.ignored = true;
                                    }
                                }
                            }
                            "suggest" => {
                                let word = self.writing_errors[idx].word.clone();
                                let sentence_ctx = self.writing_errors[idx].sentence_context.clone();
                                // Use unified pipeline — all suggestions are grammar-verified
                                let suggestions = self.find_spelling_suggestions(&word, &sentence_ctx);
                                self.suggestion_window = Some((word, suggestions));
                            }
                            "ignore" => {
                                let error = &self.writing_errors[idx];
                                log!("ACTION ignore: word='{}' rule='{}'", error.word, error.rule_name);
                                // Clear underline immediately
                                self.manager.clear_underline_word(&error.word, &error.paragraph_id);
                                if error.underlined {
                                    self.manager.clear_underline_word(&error.word, &error.paragraph_id);
                                }
                                if matches!(error.category, ErrorCategory::Spelling) {
                                    self.ignored_words.insert(error.word.to_lowercase());
                                }
                                self.writing_errors[idx].ignored = true;
                                self.writing_errors[idx].underlined = false;
                            }
                            "add_to_dict" => {
                                let word = self.writing_errors[idx].word.clone();
                                log!("ACTION add_to_dict: '{}'", word);
                                if let Some(ud) = &self.user_dict {
                                    if let Err(e) = ud.add_word(&word) {
                                        eprintln!("Failed to add '{}' to user dict: {}", word, e);
                                    }
                                }
                                // Clear underlines for all instances of this word, then remove
                                let word_lower = word.to_lowercase();
                                for e in &self.writing_errors {
                                    if matches!(e.category, ErrorCategory::Spelling) && e.word.to_lowercase() == word_lower {
                                        self.manager.clear_underline_word(&e.word, &e.paragraph_id);
                                        if e.underlined {
                                            self.manager.clear_underline_word(&e.word, &e.paragraph_id);
                                        }
                                    }
                                }
                                self.writing_errors.retain(|e| {
                                    !(matches!(e.category, ErrorCategory::Spelling) && e.word.to_lowercase() == word_lower)
                                });
                                // Force rescan so the word is no longer flagged
                                // processed_sentence_hashes NOT cleared — only invalidate changed sentence
                                self.last_doc_hash = 0;
                            }
                            "ignore_group" => {
                                let ctx = self.writing_errors[idx].sentence_context.clone();
                                let ctx_off = self.writing_errors[idx].doc_offset;
                                for e in &mut self.writing_errors {
                                    if e.sentence_context == ctx && e.doc_offset == ctx_off && matches!(e.category, ErrorCategory::Grammar) {
                                        e.ignored = true;
                                    }
                                }
                            }
                            "goto" => {
                                let error = &self.writing_errors[idx];
                                // Find the specific error word to select
                                let goto_word = if !error.error_word.is_empty() {
                                    error.error_word.clone()
                                } else {
                                    error.word.clone()
                                };
                                let para_id = error.paragraph_id.clone();
                                log!("GOTO: select '{}' in paragraph '{}'", goto_word, para_id);
                                let can_navigate = self.manager.can_navigate_to_error(&para_id);
                                // Try paragraph-based selection first (add-in), fall back to range
                                if !can_navigate {
                                    log!("GOTO: navigation unsupported for paragraph '{}'", para_id);
                                }
                                else if !para_id.is_empty() && self.manager.select_word_in_paragraph(&goto_word, &para_id) {
                                    log!("GOTO: select_word_in_paragraph succeeded");
                                    // No screen position from add-in — skip window move
                                }
                                // Fall back to character range selection (Windows COM)
                                else {
                                let (start, end) = if error.word_doc_start < error.word_doc_end {
                                    (error.word_doc_start, error.word_doc_end)
                                } else {
                                    (error.doc_offset, error.doc_offset + error.sentence_context.chars().count())
                                };
                                log!("GOTO: fallback selecting range {}..{}", start, end);
                                match self.manager.select_range(start, end) {
                                    Some((x, y)) => {
                                        log!("GOTO: select_range returned ({}, {})", x, y);
                                        if x != 0 || y != 0 {
                                            self.last_caret_pos = Some((x, y));
                                            self.follow_cursor = true;
                                            // Freeze cursor-follow for 5s so window doesn't jump back
                                            self.goto_freeze_until = Some(Instant::now() + Duration::from_secs(5));
                                            // Force-move window to the selection position
                                            let (screen_w, screen_h) = get_screen_size(&*self.platform);
                                            let win_h = 300.0_f32;
                                            let win_w = 350.0_f32;
                                            let pos_y = if (y as f32 + win_h) > screen_h {
                                                y as f32 - win_h - 30.0
                                            } else {
                                                y as f32
                                            };
                                            let pos_x = (x as f32).min(screen_w - win_w).max(0.0);
                                            ctx.send_viewport_cmd(egui::ViewportCommand::OuterPosition(
                                                egui::pos2(pos_x, pos_y),
                                            ));
                                            log!("GOTO: moved window to ({}, {})", pos_x, pos_y);
                                        }
                                    }
                                    None => {
                                        log!("GOTO: select_range returned None");
                                    }
                                }
                                } // end else (fallback)
                            }
                            _ => {}
                        }
                    }
                }
            }

            // === Suggestion window — separate OS window, centered ===
            if self.suggestion_window.is_some() {
                // Check if a selection was made in a previous frame (via Arc<Mutex>)
                let prev_selection = self.suggestion_selection.lock().unwrap().take();
                let (word, candidates) = self.suggestion_window.as_ref().unwrap();
                let word_clone = word.clone();
                let candidates_clone: Vec<(String, f32)> = candidates.clone();
                let lang_for_vp = self.ui_language.clone();

                if let Some(idx) = prev_selection {
                    if idx < candidates_clone.len() {
                        let replacement = candidates_clone[idx].0.clone();
                        log!("Suggestion selected: '{}' → '{}'", word_clone, replacement);
                        let (sent_ctx, sent_off, para_id) = self.writing_errors.iter()
                            .find(|e| e.word == word_clone && !e.ignored)
                            .map(|e| (e.sentence_context.clone(), e.doc_offset, e.paragraph_id.clone()))
                            .unwrap_or_default();
                        self.pending_fix = Some((word_clone.clone(), replacement.clone(), sent_ctx, sent_off, para_id));
                        for e in &mut self.writing_errors {
                            if e.word == word_clone && !e.ignored {
                                e.suggestion = replacement;
                                e.ignored = true;
                                break;
                            }
                        }
                        self.suggestion_window = None;
                    }
                } else {
                    let mut do_close = false;
                    let selection = self.suggestion_selection.clone();

                    let win_w = 320.0_f32;
                    // +10 px (≈0.25 cm at 96 DPI) so all suggestions fit without clipping
                    let win_h = 350.0_f32;
                    let monitor = ctx.input(|i| i.viewport().monitor_size.unwrap_or(egui::vec2(1920.0, 1080.0)));
                    let screen_center = egui::pos2(
                        (monitor.x - win_w) / 2.0,
                        (monitor.y - win_h) / 2.0,
                    );

                    ctx.show_viewport_immediate(
                        egui::ViewportId::from_hash_of("suggestion_viewport"),
                        spell_viewport_builder()
                            .with_title(lang_for_vp.ui_suggestions_for(&word_clone))
                            .with_inner_size([win_w, win_h])
                            .with_position(screen_center)
                            .with_always_on_top()
                            .with_decorations(true),
                        |vp_ctx, _class| {
                            vp_ctx.set_visuals(egui::Visuals::light());

                            if vp_ctx.input(|i| i.viewport().close_requested()) {
                                do_close = true;
                            }

                            egui::CentralPanel::default()
                                .frame(
                                    egui::Frame::new()
                                        .fill(egui::Color32::WHITE)
                                        .inner_margin(16.0),
                                )
                                .show(vp_ctx, |ui| {
                                    ui.visuals_mut().override_text_color = Some(egui::Color32::from_rgb(30, 30, 30));

                                    ui.label(
                                        egui::RichText::new(lang_for_vp.ui_suggestions_for(&word_clone))
                                            .size(16.0 * s)
                                            .strong()
                                            .color(egui::Color32::from_rgb(30, 70, 150)),
                                    );
                                    ui.add_space(8.0);

                                    if candidates_clone.is_empty() {
                                        ui.label(lang_for_vp.ui_no_suggestions());
                                    } else {
                                        egui::ScrollArea::vertical().max_height(win_h - 80.0).show(ui, |ui| {
                                            for (i, (candidate, _score)) in candidates_clone.iter().enumerate() {
                                                ui.horizontal(|ui| {
                                                    let speak_resp = ui
                                                        .add(egui::Button::new(
                                                            egui::RichText::new("🔊").size(14.0 * s),
                                                        ))
                                                        .on_hover_text(lang_for_vp.ui_read_aloud());
                                                    if speak_resp.hovered() {
                                                        ui.ctx().set_cursor_icon(egui::CursorIcon::PointingHand);
                                                    }
                                                    if speak_resp.clicked() {
                                                        tts::speak_word(candidate);
                                                    }
                                                    if ui.button(
                                                        egui::RichText::new(candidate).size(14.0 * s).strong()
                                                    ).clicked() {
                                                        *selection.lock().unwrap() = Some(i);
                                                    }
                                                });
                                            }
                                        });
                                    }
                                });
                        },
                    );

                    if do_close {
                        self.suggestion_window = None;
                    }
                }
            }

            // === Rule info window — separate OS window ===
            if self.rule_info_window.is_some() {
                let mut do_fix = false;
                let mut do_ignore = false;
                let mut do_close = false;
                let mut show_more = self.rule_info_show_more;
                let (rule_name, explanation, sentence, fix_idx, suggestion) = self.rule_info_window.as_ref().unwrap();
                let rule_name = rule_name.clone();
                // Strip LLM_CHANGES: prefix from explanation for display
                let explanation = if explanation.starts_with("LLM_CHANGES:") {
                    explanation.find('\n').map(|p| &explanation[p+1..]).unwrap_or("").to_string()
                } else {
                    explanation.clone()
                };
                let sentence = sentence.clone();
                let fix_idx = *fix_idx;
                let suggestion = suggestion.clone();
                // For grammar errors, WritingError.word is the full sentence — the
                // actual misspelled/wrong token lives in .error_word. Fall back to
                // .word if error_word is empty (spelling errors use .word directly).
                let error_word = {
                    let e = &self.writing_errors[fix_idx];
                    if !e.error_word.is_empty() { e.error_word.clone() } else { e.word.clone() }
                };
                // `suggestion` already holds the FULL corrected sentence for all
                // grammar error paths (see push sites around lines 3941 and 4068).
                // Previous code did `sentence.replacen(error_word, suggestion)` —
                // which spliced the full corrected sentence *into* the original,
                // producing duplicated text like
                // "Jeg liker å Jeg liker å spille fotball. fotball."
                let corrected_sentence = suggestion.clone();
                let (category, description, wrong, right) = rule_info(&rule_name);
                let lang_for_rule = self.ui_language.clone();
                let ui_copy = ui_copy_for(lang_for_rule.code());
                let popup_theme = theme;

                // Center on screen using actual monitor size.
                // Minimal view (inline diff + word pair + Vis mer + buttons) fits
                // in ~260 px. Detailed view (description, green/red sentence cards,
                // explanation, examples, buttons) needs ~520 px. Grow the window
                // only when the user has opted into the detailed view.
                let win_w = 560.0_f32;
                let win_h = if show_more || rule_name == "llm_correction" || suggestion.is_empty() || error_word.is_empty() {
                    520.0_f32
                } else {
                    260.0_f32
                };
                let monitor = ctx.input(|i| i.viewport().monitor_size.unwrap_or(egui::vec2(1920.0, 1080.0)));
                let screen_center = egui::pos2(
                    (monitor.x - win_w) / 2.0,
                    (monitor.y - win_h) / 2.0,
                );

                ctx.show_viewport_immediate(
                    egui::ViewportId::from_hash_of("rule_info_viewport"),
                    spell_viewport_builder()
                        .with_title(lang_for_rule.ui_rule_info())
                        .with_inner_size([win_w, win_h])
                        .with_position(screen_center)
                        .with_always_on_top()
                        .with_decorations(true),
                    |vp_ctx, _class| {
                        vp_ctx.set_visuals(if popup_theme.bg.r() < 80 { egui::Visuals::dark() } else { egui::Visuals::light() });

                        egui::CentralPanel::default()
                            .frame(
                                egui::Frame::new()
                                    .fill(popup_theme.bg)
                                    .inner_margin(24.0),
                            )
                            .show(vp_ctx, |ui| {
                                ui.visuals_mut().override_text_color = Some(popup_theme.text);

                                // Wrap text for long sentences
                                let max_w = ui.available_width();
                                ui.set_max_width(max_w);

                                // Scrollable content area (everything except buttons)
                                let scroll_height = ui.available_height() - 50.0;
                                egui::ScrollArea::vertical().max_height(scroll_height).show(ui, |ui| {
                                    ui.set_max_width(max_w - 16.0);

                                    // --------------------------------------------------
                                    // MINIMAL INLINE-DIFF VIEW (dyslexia-friendly).
                                    // The ONE sentence, with the wrong word struck
                                    // through in red and the corrected word inserted
                                    // in green right after. Short "fordi" line.
                                    // "Vis mer" toggles the full detailed view.
                                    // --------------------------------------------------
                                    // `suggestion` is the whole corrected sentence. Show only
                                    // the words that differ, exactly as the text will change.
                                    let change = if rule_name == "llm_correction" || suggestion.is_empty() {
                                        None
                                    } else {
                                        apply_suggestion::change_between(&sentence, &suggestion)
                                    };

                                    if let Some(change) = change {
                                        ui.add_space(8.0);
                                        let sentence_size = 18.0 * s;
                                        ui.horizontal_wrapped(|ui| {
                                            if !change.before.is_empty() {
                                                ui.label(egui::RichText::new(&change.before)
                                                    .size(sentence_size)
                                                    .color(popup_theme.text));
                                            }
                                            if !change.removed.is_empty() {
                                                ui.label(egui::RichText::new(&change.removed)
                                                    .size(sentence_size)
                                                    .strikethrough()
                                                    .color(popup_theme.err));
                                            }
                                            if !change.added.is_empty() {
                                                ui.label(egui::RichText::new(&change.added)
                                                    .size(sentence_size)
                                                    .strong()
                                                    .color(popup_theme.ok));
                                            }
                                            if !change.after.is_empty() {
                                                ui.label(egui::RichText::new(&change.after)
                                                    .size(sentence_size)
                                                    .color(popup_theme.text));
                                            }
                                        });
                                        ui.add_space(14.0);
                                        if !change.removed.is_empty() && !change.added.is_empty() {
                                            ui.horizontal(|ui| {
                                                ui.label(egui::RichText::new(&change.removed)
                                                    .size(16.0 * s)
                                                    .strong()
                                                    .strikethrough()
                                                    .color(popup_theme.err));
                                                ui.label(egui::RichText::new("▶")
                                                    .size(14.0 * s)
                                                    .color(popup_theme.muted));
                                                ui.label(egui::RichText::new(&change.added)
                                                    .size(16.0 * s)
                                                    .strong()
                                                    .color(popup_theme.ok));
                                            });
                                        }
                                        ui.add_space(8.0);
                                        // Toggle to reveal the old detailed view
                                        if ui.selectable_label(
                                            show_more,
                                            egui::RichText::new(if show_more { ui_copy.hide_details() } else { ui_copy.show_more() })
                                                .size(13.0 * s)
                                                .color(egui::Color32::from_rgb(90, 120, 180)),
                                        ).clicked() {
                                            show_more = !show_more;
                                        }
                                        ui.add_space(8.0);
                                    }
                                    if rule_name == "llm_correction" || show_more || suggestion.is_empty() || error_word.is_empty() {
                                    ui.separator();
                                    ui.add_space(12.0);

                                    // Category header
                                    ui.label(
                                        egui::RichText::new(category)
                                            .size(22.0 * s)
                                            .strong()
                                            .color(popup_theme.info),
                                    );
                                    ui.add_space(10.0);

                                    // Description
                                    ui.label(
                                        egui::RichText::new(description)
                                            .size(15.0 * s)
                                            .color(popup_theme.text),
                                    );
                                    ui.add_space(14.0);

                                    // Word-level diff for LLM corrections, standard for others
                                    if rule_name == "llm_correction" && !corrected_sentence.is_empty() {
                                        egui::Frame::new()
                                            .fill(egui::Color32::from_rgb(250, 250, 255))
                                            .inner_margin(12.0)
                                            .corner_radius(6.0)
                                            .stroke(egui::Stroke::new(1.0, egui::Color32::from_rgb(200, 200, 220)))
                                            .show(ui, |ui| {
                                                ui.set_max_width(max_w - 40.0);
                                                // Word-level diff: red strikethrough for changed, green for corrections
                                                let orig_words: Vec<&str> = sentence.split_whitespace().collect();
                                                let corr_words: Vec<&str> = corrected_sentence.split_whitespace().collect();
                                                let job = egui::text::LayoutJob::default();
                                                ui.horizontal_wrapped(|ui| {
                                                    let mut oi = 0;
                                                    let mut ci = 0;
                                                    while oi < orig_words.len() || ci < corr_words.len() {
                                                        if oi < orig_words.len() && ci < corr_words.len()
                                                            && orig_words[oi].to_lowercase() == corr_words[ci].to_lowercase() {
                                                            // Same word — normal
                                                            ui.label(egui::RichText::new(orig_words[oi]).size(14.0 * s));
                                                            oi += 1;
                                                            ci += 1;
                                                        } else {
                                                            // Find how many words differ
                                                            // Simple: consume original words until we find a match with corrected
                                                            let mut skip_orig = 0;
                                                            let mut skip_corr = 0;
                                                            // Try to re-sync by looking ahead
                                                            let mut found = false;
                                                            for ahead in 1..5 {
                                                                if ci + ahead < corr_words.len() && oi < orig_words.len()
                                                                    && orig_words[oi].to_lowercase() == corr_words[ci + ahead].to_lowercase() {
                                                                    skip_corr = ahead; found = true; break;
                                                                }
                                                                if oi + ahead < orig_words.len() && ci < corr_words.len()
                                                                    && orig_words[oi + ahead].to_lowercase() == corr_words[ci].to_lowercase() {
                                                                    skip_orig = ahead; found = true; break;
                                                                }
                                                            }
                                                            if !found { skip_orig = 1; skip_corr = 1; }
                                                            // Find matching explanation from LLM changes
                                                            let removed_text: String = (0..skip_orig)
                                                                .filter_map(|k| orig_words.get(oi + k))
                                                                .cloned().collect::<Vec<_>>().join(" ");
                                                            let tooltip = self.rule_info_llm_changes.iter()
                                                                .find(|(from, _, _)| removed_text.to_lowercase().contains(&from.to_lowercase()))
                                                                .map(|(_, _, why)| why.as_str())
                                                                .unwrap_or("");
                                                            // Show removed words in red strikethrough (with tooltip)
                                                            for _ in 0..skip_orig {
                                                                if oi < orig_words.len() {
                                                                    let r = ui.label(egui::RichText::new(orig_words[oi]).size(14.0 * s)
                                                                        .strikethrough().color(egui::Color32::from_rgb(200, 50, 50)));
                                                                    if !tooltip.is_empty() { r.on_hover_text(tooltip); }
                                                                    oi += 1;
                                                                }
                                                            }
                                                            // Show added words in green bold (with tooltip)
                                                            for _ in 0..skip_corr {
                                                                if ci < corr_words.len() {
                                                                    let r = ui.label(egui::RichText::new(corr_words[ci]).size(14.0 * s)
                                                                        .strong().color(egui::Color32::from_rgb(0, 140, 50)));
                                                                    if !tooltip.is_empty() { r.on_hover_text(tooltip); }
                                                                    ci += 1;
                                                                }
                                                            }
                                                        }
                                                    }
                                                });
                                            });
                                    } else {
                                        // Standard: original (red) and corrected (green)
                                        // Frame fill/stroke derived from theme err/ok so dark mode
                                        // doesn't get blinding white cards.
                                        let err_fill = tint_bg(popup_theme.bg, popup_theme.err, 0.10);
                                        let err_stroke = tint_bg(popup_theme.bg, popup_theme.err, 0.35);
                                        let ok_fill = tint_bg(popup_theme.bg, popup_theme.ok, 0.10);
                                        let ok_stroke = tint_bg(popup_theme.bg, popup_theme.ok, 0.35);
                                        egui::Frame::new()
                                            .fill(err_fill)
                                            .inner_margin(10.0)
                                            .corner_radius(6.0)
                                            .stroke(egui::Stroke::new(1.0, err_stroke))
                                            .show(ui, |ui| {
                                                ui.set_max_width(max_w - 40.0);
                                                ui.label(
                                                    egui::RichText::new(&sentence)
                                                        .size(15.0 * s)
                                                        .strikethrough()
                                                        .color(popup_theme.err),
                                                );
                                            });
                                        ui.add_space(4.0);
                                        if !corrected_sentence.is_empty() {
                                            egui::Frame::new()
                                                .fill(ok_fill)
                                                .inner_margin(10.0)
                                                .corner_radius(6.0)
                                                .stroke(egui::Stroke::new(1.0, ok_stroke))
                                                .show(ui, |ui| {
                                                    ui.set_max_width(max_w - 40.0);
                                                    ui.label(
                                                        egui::RichText::new(&corrected_sentence)
                                                            .size(15.0 * s)
                                                            .color(popup_theme.ok),
                                                    );
                                                });
                                        }
                                    }
                                    ui.add_space(12.0);

                                    // Explanation (skip for LLM corrections — diff tooltips explain)
                                    if rule_name != "llm_correction" {
                                    ui.label(
                                        egui::RichText::new(lang_for_rule.ui_explanation())
                                            .size(14.0 * s)
                                            .strong()
                                            .color(popup_theme.muted),
                                    );
                                    ui.add_space(4.0);
                                    }
                                    if rule_name != "llm_correction" {
                                    let explanation_clean = match explanation.find(": ") {
                                        Some(i) if explanation[..i].contains('«') =>
                                            explanation[i + 2..].to_string(),
                                        _ => explanation.clone(),
                                    };
                                    ui.label(
                                        egui::RichText::new(&explanation_clean)
                                            .size(14.0 * s)
                                            .color(popup_theme.text),
                                    );
                                    }

                                    // Examples
                                    if !wrong.is_empty() {
                                        ui.add_space(14.0);
                                        ui.separator();
                                        ui.add_space(8.0);
                                        ui.label(
                                            egui::RichText::new(lang_for_rule.ui_examples())
                                                .size(18.0 * s)
                                                .strong()
                                                .color(popup_theme.info),
                                        );
                                        ui.add_space(8.0);

                                        for (w, r) in wrong.iter().zip(right.iter()) {
                                            ui.horizontal(|ui| {
                                                ui.label(egui::RichText::new("X").size(15.0 * s).strong().color(popup_theme.err));
                                                ui.label(egui::RichText::new(*w).size(15.0 * s).strikethrough().color(popup_theme.err));
                                            });
                                            ui.horizontal(|ui| {
                                                ui.label(egui::RichText::new("V").size(15.0 * s).strong().color(popup_theme.ok));
                                                ui.label(egui::RichText::new(*r).size(15.0 * s).color(popup_theme.ok));
                                            });
                                            ui.add_space(5.0);
                                        }
                                    }
                                    } // end detailed view gate
                                });

                                // Action buttons — always visible at bottom
                                ui.separator();
                                ui.add_space(4.0);
                                ui.horizontal(|ui| {
                                    if !suggestion.is_empty() {
                                        if ui.button(egui::RichText::new(lang_for_rule.ui_fix()).size(14.0 * s).strong().color(popup_theme.ok)).clicked() {
                                            do_fix = true;
                                        }
                                        ui.add_space(8.0);
                                    }
                                    if ui.button(egui::RichText::new(lang_for_rule.ui_ignore()).size(14.0 * s).color(popup_theme.err)).clicked() {
                                        do_ignore = true;
                                    }
                                    ui.add_space(8.0);
                                    if ui.button(egui::RichText::new(lang_for_rule.ui_close()).size(14.0 * s).color(popup_theme.muted)).clicked() {
                                        do_close = true;
                                    }
                                    ui.with_layout(egui::Layout::right_to_left(egui::Align::Center), |ui| {
                                        ui.label(egui::RichText::new(format!("{}: {}", ui_copy.rule_label(), rule_name)).size(11.0 * s).color(popup_theme.muted));
                                    });
                                });
                            });

                        // Close viewport when user clicks X on title bar
                        if vp_ctx.input(|i| i.viewport().close_requested()) {
                            do_close = true;
                        }
                    },
                );

                if do_fix {
                    let error = &self.writing_errors[fix_idx];
                    let s = error.suggestion.clone();
                    let w = error.word.clone();
                    let c = error.sentence_context.clone();
                    let o = error.doc_offset;
                    let p = error.paragraph_id.clone();
                    self.pending_fix = Some((w, s, c, o, p));
                    let sctx = self.writing_errors[fix_idx].sentence_context.clone();
                    let soff = self.writing_errors[fix_idx].doc_offset;
                    for e in &mut self.writing_errors {
                        if e.sentence_context == sctx && e.doc_offset == soff && matches!(e.category, ErrorCategory::Grammar) {
                            e.ignored = true;
                        }
                    }
                    self.rule_info_window = None;
                } else if do_ignore {
                    let sctx = self.writing_errors[fix_idx].sentence_context.clone();
                    let soff = self.writing_errors[fix_idx].doc_offset;
                    for e in &mut self.writing_errors {
                        if e.sentence_context == sctx && e.doc_offset == soff && matches!(e.category, ErrorCategory::Grammar) {
                            e.ignored = true;
                        }
                    }
                    self.rule_info_window = None;
                } else if do_close {
                    self.rule_info_window = None;
                }
                // Persist the show_more toggle back to self.
                self.rule_info_show_more = show_more;
            }

            // === OCR: screenshot detected — handled in separate window below ===

            // === Whisper transcription popup (centered window) ===
            let is_recording = stt::is_recording();
            let is_correcting = self.mic_transcribing && !is_recording;
            let is_streaming = is_recording || self.mic_transcribing;
            let whisper_error_text = self.whisper_error_text.clone();
            let showing_whisper_error = self.mic_result_text.is_none() && whisper_error_text.is_some();
            let show_whisper_popup = self.mic_result_text.is_some()
                || showing_whisper_error
                || is_correcting
                || is_recording
                || self.whisper_loading;
            if show_whisper_popup {
                let mut do_close = false;
                let mut do_copy = false;
                let mut do_stop = false;
                let mut do_improve = false;
                let text_clone = self.mic_result_text.clone()
                    .or(whisper_error_text)
                    .unwrap_or_default();
                let lang_for_stt = self.ui_language.clone();

                let win_w = 600.0_f32;
                let win_h = 400.0_f32;
                let monitor = ctx.input(|i| i.viewport().monitor_size.unwrap_or(egui::vec2(1920.0, 1080.0)));
                let screen_center = egui::pos2(
                    (monitor.x - win_w) / 2.0,
                    (monitor.y - win_h) / 2.0,
                );

                ctx.show_viewport_immediate(
                    egui::ViewportId::from_hash_of("whisper_result_viewport"),
                    spell_viewport_builder()
                        .with_title(lang_for_stt.ui_speech_recognition())
                        .with_inner_size([win_w, win_h])
                        .with_position(screen_center)
                        .with_always_on_top()
                        .with_decorations(true),
                    |vp_ctx, _class| {
                        vp_ctx.set_visuals(egui::Visuals::light());

                        egui::CentralPanel::default()
                            .frame(
                                egui::Frame::new()
                                    .fill(egui::Color32::WHITE)
                                    .inner_margin(20.0),
                            )
                            .show(vp_ctx, |ui| {
                                ui.visuals_mut().override_text_color = Some(egui::Color32::from_rgb(30, 30, 30));
                                let max_w = ui.available_width();
                                ui.set_max_width(max_w);

                                // Status bar: loading / stop button (recording) / correcting spinner
                                if self.whisper_loading && !is_recording {
                                    ui.horizontal(|ui| {
                                        ui.spinner();
                                        let msg = if self.whisper_load_status.is_empty() {
                                            lang_for_stt.ui_loading_speech_model().to_string()
                                        } else {
                                            self.whisper_load_status.clone()
                                        };
                                        ui.label(egui::RichText::new(msg).size(14.0 * s)
                                            .color(egui::Color32::from_rgb(80, 80, 140)));
                                    });
                                    ui.add_space(8.0);
                                } else if is_recording {
                                    ui.horizontal(|ui| {
                                        if ui.add(egui::Button::new(
                                            egui::RichText::new(lang_for_stt.ui_stop()).size(14.0 * s).color(egui::Color32::WHITE)
                                        ).fill(egui::Color32::from_rgb(200, 40, 40))).clicked() {
                                            do_stop = true;
                                        }
                                    });
                                    ui.add_space(8.0);
                                } else if is_correcting {
                                    ui.horizontal(|ui| {
                                        ui.spinner();
                                        let msg = if self.whisper_mode == 1 && cfg!(target_os = "macos") {
                                            lang_for_stt.ui_improving_with_large_model()
                                        } else {
                                            lang_for_stt.ui_transcribing()
                                        };
                                        ui.label(egui::RichText::new(msg).size(14.0 * s)
                                            .color(egui::Color32::from_rgb(100, 80, 140)));
                                    });
                                    ui.add_space(8.0);
                                }

                                let btn_space = if is_streaming { 10.0 } else { 50.0 };
                                let scroll_height = ui.available_height() - btn_space;
                                egui::ScrollArea::vertical().max_height(scroll_height).show(ui, |ui| {
                                    ui.set_max_width(max_w - 16.0);
                                    ui.horizontal_wrapped(|ui| {
                                        let text_color = if showing_whisper_error {
                                            egui::Color32::from_rgb(190, 30, 30)
                                        } else {
                                            egui::Color32::from_rgb(30, 30, 30)
                                        };
                                        ui.label(egui::RichText::new(&text_clone).size(20.0 * s)
                                            .color(text_color));
                                        if is_recording {
                                            ui.label(egui::RichText::new(" ...").size(20.0 * s)
                                                .color(egui::Color32::from_rgb(150, 150, 150)));
                                        }
                                    });
                                });

                                // Show spinner when improving
                                if self.improve_running {
                                    ui.horizontal(|ui| {
                                        ui.spinner();
                                        ui.label(egui::RichText::new(lang_for_stt.ui_improving_with_large_model()).size(14.0 * s)
                                            .color(egui::Color32::from_rgb(100, 80, 140)));
                                    });
                                    ui.add_space(4.0);
                                }

                                ui.add_space(8.0);
                                ui.horizontal(|ui| {
                                    if !is_streaming && !showing_whisper_error {
                                        if ui.button(egui::RichText::new(lang_for_stt.ui_copy()).size(14.0 * s)).clicked() {
                                            do_copy = true;
                                        }
                                        ui.add_space(8.0);
                                        if ui.button(egui::RichText::new(format!("\u{1F50A} {}", lang_for_stt.ui_read_aloud())).size(14.0 * s)).clicked() {
                                            tts::speak_word(&text_clone);
                                        }
                                        ui.add_space(8.0);
                                        if cfg!(target_os = "windows")
                                            && self.whisper_mode == 1
                                            && self.whisper_engine.is_some()
                                            && !should_auto_finalize_stt(self.whisper_mode)
                                            && !self.improve_running
                                        {
                                            if ui.button(egui::RichText::new(lang_for_stt.ui_improve_result()).size(14.0 * s)).clicked() {
                                                do_improve = true;
                                            }
                                            ui.add_space(8.0);
                                        }
                                    }
                                    if ui.button(egui::RichText::new(lang_for_stt.ui_close()).size(14.0 * s)).clicked() {
                                        do_close = true;
                                    }
                                });
                            });

                        if vp_ctx.input(|i| i.viewport().close_requested()) {
                            do_close = true;
                            // Prevent close from propagating to main app
                            vp_ctx.send_viewport_cmd(egui::ViewportCommand::CancelClose);
                        }
                        vp_ctx.request_repaint_after(Duration::from_millis(100));
                    },
                );

                if do_stop {
                    if let Some(handle) = &self.mic_handle {
                        handle.stop();
                        self.mic_transcribing = true;
                        self.mic_waiting_final_since = Some(Instant::now());
                    }
                }
                if do_copy {
                    self.platform.copy_to_clipboard(&text_clone);
                }
                if do_improve {
                    if let Some(final_eng) = &self.whisper_engine {
                        if let Some(rx) = stt::improve_with_final_model(final_eng.clone()) {
                            self.improve_rx = Some(rx);
                            self.improve_running = true;
                            log!("Improve: started re-transcription with final model");
                        }
                    }
                }
                if do_close {
                    // Stop recording if active
                    if let Some(handle) = self.mic_handle.take() {
                        handle.stop();
                    }
                    // Force-clear recording flag so popup closes immediately
                    // (background thread may still be transcribing — it will finish silently)
                    stt::force_stop();
                    self.mic_transcribing = false;
                    self.mic_waiting_final_since = None;
                    self.mic_result_text = None;
                    self.whisper_error_text = None;
                    self.whisper_loading = false;
                    self.whisper_pending_record = false;
                }
            }

            // (Settings tab removed — settings now open in a separate window via the ⚙ icon)

            // === Tab: Debug (3) ===
            if self.selected_tab == 3 {
                let grey = egui::Color32::from_rgb(100, 100, 100);
                let dark = egui::Color32::from_rgb(50, 50, 50);
                let debug_copy = ui_copy_for(self.ui_language.code());
                let word_label = if debug_copy.en() { "Word" } else { "Ord" };
                let sentence_label = if debug_copy.en() { "Sentence" } else { "Setning" };
                let masked_label = if debug_copy.en() { "Masked" } else { "Maskert" };
                let empty_word = if debug_copy.en() { "(empty)" } else { "(tomt)" };
                let empty_sentence = if debug_copy.en() { "(empty)" } else { "(tom)" };
                let no_mask = if debug_copy.en() { "(none)" } else { "(ingen)" };
                ui.horizontal(|ui| {
                    ui.label(egui::RichText::new(format!("{}:", debug_copy.bridge())).size(11.0 * s).strong().color(grey));
                    ui.label(egui::RichText::new(self.manager.active_bridge_name()).size(11.0 * s).color(dark));
                    ui.add_space(12.0);
                    ui.label(egui::RichText::new(format!("{}:", word_label)).size(11.0 * s).strong().color(grey));
                    ui.label(
                        egui::RichText::new(if self.context.word.is_empty() { empty_word } else { &self.context.word })
                            .size(13.0 * s)
                            .color(egui::Color32::from_rgb(0, 70, 160)),
                    );
                });
                ui.add_space(2.0);
                ui.label(egui::RichText::new(format!("{}:", sentence_label)).size(11.0 * s).strong().color(grey));
                ui.label(
                    egui::RichText::new(if self.context.sentence.is_empty() { empty_sentence } else { &self.context.sentence })
                        .size(11.0 * s)
                        .color(dark),
                );
                ui.add_space(2.0);
                ui.label(egui::RichText::new(format!("{}:", masked_label)).size(11.0 * s).strong().color(grey));
                let masked_text = self.context.masked_sentence.clone().unwrap_or_else(|| no_mask.to_string());
                egui::ScrollArea::vertical().max_height(80.0).show(ui, |ui| {
                    ui.label(
                        egui::RichText::new(&masked_text)
                            .size(10.0 * s)
                            .color(egui::Color32::from_rgb(80, 80, 80)),
                    );
                });
                ui.add_space(4.0);
                let copy_debug = if debug_copy.en() { "Copy to clipboard" } else { "Kopier til utklippstavle" };
                if ui.small_button(copy_debug).clicked() {
                    let mut text = format!("{}: {}\n{}: {}\n{}: {}", debug_copy.bridge(), self.manager.active_bridge_name(), word_label, self.context.word, sentence_label, self.context.sentence);
                    if let Some(masked) = &self.context.masked_sentence {
                        text.push_str(&format!("\n{}: {}", masked_label, masked));
                    }
                    ctx.copy_text(text);
                }
            }
        });

        self.render_settings_window(ctx);

        // User dictionary editor window (separate OS window)
        if self.show_userdict_window {
            let mut word_to_remove: Option<String> = None;
            let mut word_to_add: Option<String> = None;
            let mut do_close = false;
            let mut words: Vec<String> = self.user_dict.as_ref().map_or(vec![], |ud| ud.list_words());
            words.sort();
            let mut new_word_buf = self.userdict_new_word.clone();
            let scale = self.ui_scale;
            let lang_for_dict = self.ui_language.clone();

            ctx.show_viewport_immediate(
                egui::ViewportId::from_hash_of("userdict_editor"),
                spell_viewport_builder()
                    .with_title(lang_for_dict.ui_user_dict())
                    .with_inner_size([350.0 * scale, 400.0 * scale])
                    .with_decorations(true),
                |vp_ctx, _class| {
                    vp_ctx.set_visuals(egui::Visuals::light());
                    vp_ctx.set_pixels_per_point(scale);

                    if vp_ctx.input(|i| i.viewport().close_requested()) {
                        do_close = true;
                    }

                    egui::CentralPanel::default()
                        .frame(egui::Frame::new().fill(egui::Color32::WHITE).inner_margin(12.0))
                        .show(vp_ctx, |ui| {
                            ui.label(egui::RichText::new(lang_for_dict.ui_words_you_added())
                                .size(14.0 * s).color(egui::Color32::from_rgb(30, 30, 30)));
                            ui.add_space(4.0);

                            ui.horizontal(|ui| {
                                let response = ui.add(
                                    egui::TextEdit::singleline(&mut new_word_buf)
                                        .hint_text(lang_for_dict.ui_new_word_hint())
                                        .desired_width(220.0)
                                );
                                if ui.button(lang_for_dict.ui_add()).clicked()
                                    || (response.lost_focus() && ui.input(|i| i.key_pressed(egui::Key::Enter)))
                                {
                                    let trimmed = new_word_buf.trim().to_string();
                                    if !trimmed.is_empty() {
                                        word_to_add = Some(trimmed);
                                        new_word_buf.clear();
                                    }
                                }
                            });

                            ui.add_space(8.0);
                            ui.separator();
                            ui.add_space(4.0);

                            egui::ScrollArea::vertical().show(ui, |ui| {
                                if words.is_empty() {
                                    ui.label(egui::RichText::new(lang_for_dict.ui_no_words_added()).size(11.0 * s)
                                        .color(egui::Color32::from_rgb(140, 140, 140)));
                                }
                                for w in &words {
                                    ui.horizontal(|ui| {
                                        ui.label(egui::RichText::new(w).size(13.0 * s));
                                        if ui.small_button(lang_for_dict.ui_remove()).clicked() {
                                            word_to_remove = Some(w.clone());
                                        }
                                    });
                                }
                            });
                        });
                },
            );

            self.userdict_new_word = new_word_buf;

            if let Some(w) = word_to_add {
                if let Some(ud) = &self.user_dict {
                    if let Err(e) = ud.add_word(&w) {
                        eprintln!("Failed to add word: {}", e);
                    } else {
                        log!("User dict: added '{}'", w);
                    }
                }
                self.userdict_new_word.clear();
                let lower = w.to_lowercase();
                self.writing_errors.retain(|e| {
                    !(matches!(e.category, ErrorCategory::Spelling) && e.word.to_lowercase() == lower)
                });
                // processed_sentence_hashes NOT cleared — only invalidate changed sentence
                self.last_doc_hash = 0;
            }
            if let Some(w) = word_to_remove {
                if let Some(ud) = &self.user_dict {
                    if let Err(e) = ud.remove_word(&w) {
                        eprintln!("Failed to remove word: {}", e);
                    } else {
                        log!("User dict: removed '{}'", w);
                    }
                }
                // processed_sentence_hashes NOT cleared — only invalidate changed sentence
                self.last_doc_hash = 0;
            }
            if do_close {
                self.show_userdict_window = false;
            }
        }

        // OCR: screenshot detected prompt (separate OS window)
        let ocr_has_pending = self.ocr.as_ref().map_or(false, |o| o.has_pending_image());
        let ocr_is_busy = self.ocr_receiver.is_some() || self.math_receiver.is_some();
        if ocr_has_pending && !ocr_is_busy {
            let mut do_read = false;
            let mut do_copy = false;
            let mut do_math = false;
            let mut do_dismiss = false;

            let monitor = ctx.input(|i| i.viewport().monitor_size.unwrap_or(egui::vec2(1920.0, 1080.0)));
            let win_w: f32 = 320.0;
            let win_h: f32 = 100.0;
            let screen_center = egui::pos2(
                (monitor.x - win_w) / 2.0,
                (monitor.y - win_h) / 2.0,
            );

            let lang_for_ocr = self.ui_language.clone();
            ctx.show_viewport_immediate(
                egui::ViewportId::from_hash_of("ocr_prompt"),
                spell_viewport_builder()
                    .with_title(lang_for_ocr.ui_screenshot_detected())
                    .with_inner_size([win_w, win_h])
                    .with_position(screen_center)
                    .with_always_on_top()
                    .with_active(true)
                    .with_decorations(true),
                |vp_ctx, _class| {
                    vp_ctx.send_viewport_cmd(egui::ViewportCommand::WindowLevel(egui::WindowLevel::AlwaysOnTop));
                    if vp_ctx.input(|i| i.viewport().close_requested()) {
                        do_dismiss = true;
                    }

                    egui::CentralPanel::default()
                        .frame(egui::Frame::new().fill(egui::Color32::WHITE).inner_margin(16.0))
                        .show(vp_ctx, |ui| {
                            let prompt_button = |ui: &mut egui::Ui, text: &str| {
                                ui.add(
                                    egui::Button::new(
                                        egui::RichText::new(text)
                                            .size(13.0 * s)
                                            .color(egui::Color32::from_rgb(45, 45, 45)),
                                    )
                                    .fill(egui::Color32::from_rgb(232, 232, 232))
                                    .stroke(egui::Stroke::new(
                                        1.0,
                                        egui::Color32::from_rgb(210, 210, 210),
                                    )),
                                )
                            };
                            ui.label(
                                egui::RichText::new(lang_for_ocr.ui_text_found_in_screenshot())
                                    .size(14.0 * s)
                                    .color(egui::Color32::from_rgb(30, 30, 30))
                            );
                            ui.add_space(8.0);
                            ui.horizontal(|ui| {
                                if prompt_button(ui, lang_for_ocr.ui_read_text()).clicked() {
                                    do_read = true;
                                }
                                if prompt_button(ui, lang_for_ocr.ui_copy_text()).clicked() {
                                    do_copy = true;
                                }
                                if prompt_button(ui, lang_for_ocr.ui_math()).clicked() {
                                    do_math = true;
                                }
                                if prompt_button(ui, lang_for_ocr.ui_cancel()).clicked() {
                                    do_dismiss = true;
                                }
                            });
                        });
                },
            );

            if do_read || do_copy {
                self.ocr_copy_mode = do_copy;
                if let Some(ocr) = &mut self.ocr {
                    if let Some(rx) = ocr.start_ocr() {
                        self.ocr_receiver = Some(rx);
                    }
                }
            }
            if do_math {
                // Save clipboard image to temp file, then start math OCR
                if let Some(ocr) = &mut self.ocr {
                    let tmp_path = std::env::temp_dir().join("math_ocr_input.png");
                    if ocr.save_image_to(&tmp_path) {
                        let rx = math_ocr::start_math_ocr(tmp_path.to_string_lossy().to_string());
                        self.math_receiver = Some(rx);
                    } else {
                        log!("Math OCR: failed to save clipboard image");
                    }
                }
            }
            if do_dismiss {
                if let Some(ocr) = &mut self.ocr {
                    ocr.dismiss();
                }
            }
        }
    }
}

// ── Language definitions for picker UI ──

struct LangOption {
    code: &'static str,
    name: &'static str,
}

const AVAILABLE_LANGUAGES: &[LangOption] = &[
    LangOption { code: "nb", name: "Bokmål" },
    LangOption { code: "nn", name: "Nynorsk" },
    LangOption { code: "en", name: "English" },
];

#[derive(Clone, Copy)]
struct InterfaceLanguageOption {
    setting: &'static str,
    code: Option<&'static str>,
}

const INTERFACE_LANGUAGES: &[InterfaceLanguageOption] = &[
    InterfaceLanguageOption { setting: "auto", code: None },
    InterfaceLanguageOption { setting: "nb", code: Some("nb") },
    InterfaceLanguageOption { setting: "nn", code: Some("nn") },
    InterfaceLanguageOption { setting: "en", code: Some("en") },
];

impl ContextApp {
    fn render_settings_window(&mut self, ctx: &egui::Context) {
        let s = self.ui_scale;
        // Settings window (separate OS window, dyslexia-friendly large fonts)
        if self.show_settings_window {
            let mut do_close = false;
            let quality = self.quality;
            let grammar_completion = self.grammar_completion;
            let whisper_mode = self.whisper_mode;
            let speak_on_space = self.speak_on_space;
            let ui_scale = self.ui_scale;
            let dict_count = self.user_dict.as_ref().map_or(0, |ud| ud.list_words().len());
            let bridge_name = self.manager.active_bridge_name().to_string();
            let load_errors: Vec<String> = self.load_errors.clone();

            let mut new_quality = quality;
            let mut new_whisper_mode = whisper_mode;
            // "Sky (server)" is offered when the S3-distributed config (or a
            // local settings.json override) provides a cloud endpoint.
            let stt_cloud_available = load_stt_cloud_config().is_configured();
            let mut new_speak_on_space = speak_on_space;
            let hover_zoom_prev = self.hover_zoom;
            let mut new_hover_zoom = hover_zoom_prev;
            let theme_prev = self.theme;
            let mut new_theme = theme_prev;
            let mut new_ui_scale = ui_scale;
            let ui_language_setting_prev = self.ui_language_setting.clone();
            let mut new_ui_language_setting = ui_language_setting_prev.clone();
            let mut open_userdict = false;
            let mut selected_voice: Option<String> = None;
            let voice_list = tts::available_voices();
            let mut switch_to_language: Option<String> = None;
            let current_lang_code = self.language.code().to_string();
            let current_model_size = load_settings().model_size;
            let current_performance_level =
                performance_level_from_settings(quality, &current_model_size, &current_lang_code);
            let mut new_performance_level = current_performance_level;
            let mut new_model_size = current_model_size.clone();
            let lang_for_settings = self.ui_language.clone();
            let settings_copy = ui_copy_for(lang_for_settings.code());

            // Capture the active theme so the settings viewport can match it.
            // Both viewports share the same egui::Context, so calling
            // set_visuals here would clobber the visuals the main popup
            // already set this frame and corrupt its text rendering until
            // settings closes (only visible in dark theme since other themes
            // already use Visuals::light() in the main popup).
            let main_is_dark = self.theme == 3;
            ctx.show_viewport_immediate(
                egui::ViewportId::from_hash_of("settings_window"),
                spell_viewport_builder()
                    .with_title(lang_for_settings.ui_settings())
                    .with_inner_size([500.0, 600.0])
                    .with_decorations(true)
                    // Match the main popup's WS_EX_TOPMOST so the Settings
                    // window is in the same topmost tier — focus determines
                    // z-order, and Settings just got the click so it lands
                    // above the popup. If Settings was Normal-level, the
                    // popup's WS_EX_TOPMOST kept it permanently above
                    // Settings regardless of focus.
                    .with_always_on_top(),
                |vp_ctx, _class| {
                    vp_ctx.set_visuals(if main_is_dark {
                        egui::Visuals::dark()
                    } else {
                        egui::Visuals::light()
                    });

                    if vp_ctx.input(|i| i.viewport().close_requested()) {
                        do_close = true;
                    }

                    // Settings panel follows the active theme — bg + text from
                    // the same Theme struct the main popup uses, so cream
                    // theme → cream settings, sea-blue → sea-blue, etc. Dark
                    // mode also needs Visuals::dark() (set above) so default
                    // egui chrome (separators, scrollbars) doesn't blend
                    // into the bg.
                    let settings_theme = theme_for(theme_prev);
                    let panel_bg = settings_theme.bg;
                    let label_color = settings_theme.text;
                    egui::CentralPanel::default()
                        .frame(egui::Frame::new().fill(panel_bg).inner_margin(24.0))
                        .show(vp_ctx, |ui| {
                            let heading = 22.0_f32 * s;
                            let body = 18.0_f32 * s;
                            let active_color = egui::Color32::from_rgb(0, 100, 180);
                            let on_color = egui::Color32::from_rgb(0, 130, 60);
                            let off_color = egui::Color32::from_rgb(140, 140, 140);

                            // Tab row
                            let mut settings_tab = self.settings_tab;
                            ui.horizontal(|ui| {
                                let tabs = [
                                    (0u8, settings_copy.settings_tab_writing()),
                                    (1u8, settings_copy.settings_tab_speech()),
                                    (2u8, settings_copy.settings_tab_display()),
                                    (3u8, settings_copy.settings_tab_language()),
                                ];
                                ui.spacing_mut().item_spacing.x = 6.0 * s;
                                ui.spacing_mut().button_padding = egui::vec2(14.0 * s, 4.0 * s);
                                for (idx, label) in tabs.iter() {
                                    // Pill tabs: the active one is filled, the
                                    // others are outlined, so all read as tabs.
                                    let selected = settings_tab == *idx;
                                    let text = egui::RichText::new(*label).size(body * 0.85).strong()
                                        .color(if selected { egui::Color32::WHITE } else { active_color });
                                    let btn = egui::Button::new(text)
                                        .fill(if selected { active_color } else { egui::Color32::TRANSPARENT })
                                        .stroke(egui::Stroke::new(1.0, active_color))
                                        .corner_radius(14.0)
                                        .min_size(egui::vec2(0.0, 30.0 * s));
                                    if ui.add(btn).activation_clicked() {
                                        settings_tab = *idx;
                                    }
                                }
                            });
                            self.settings_tab = settings_tab;
                            ui.add_space(10.0);
                            ui.separator();
                            ui.add_space(14.0);

                            egui::ScrollArea::vertical().show(ui, |ui| {
                            // ============ Tab 0: Skriving (writing) ============
                            if settings_tab == 0 {
                            // -- Quality --
                            ui.label(egui::RichText::new(lang_for_settings.ui_quality()).size(heading).strong().color(label_color));
                            ui.add_space(6.0);
                            {
                                let quality_label =
                                    performance_level_label_for_ui(settings_copy, new_performance_level);
                                let mut selected =
                                    performance_index_from_level(&current_lang_code, new_performance_level);
                                egui::ComboBox::from_id_salt("settings_performance_combo")
                                    .selected_text(egui::RichText::new(quality_label).size(body))
                                    .width(260.0)
                                    .show_index(ui, &mut selected, performance_level_count(&current_lang_code), |i| {
                                        let level = performance_level_for_index(&current_lang_code, i);
                                        performance_level_label_for_ui(settings_copy, level).to_string()
                                    });
                                new_performance_level =
                                    performance_level_for_index(&current_lang_code, selected);
                                let mapped = performance_settings_for_level(new_performance_level, &current_lang_code);
                                new_quality = mapped.0;
                                new_model_size = mapped.1;
                                ui.add_space(4.0);
                                ui.label(
                                    egui::RichText::new(performance_level_description_for_ui(
                                        settings_copy,
                                        new_performance_level,
                                    ))
                                    .size(13.0 * s)
                                    .color(off_color),
                                );
                            }

                            ui.add_space(16.0);
                            ui.separator();
                            ui.add_space(12.0);

                            // -- User dictionary --
                            ui.label(egui::RichText::new(lang_for_settings.ui_user_dict()).size(heading).strong().color(label_color));
                            ui.add_space(6.0);
                            ui.horizontal(|ui| {
                                // Plain text (not link-blue) plus a normal-sized button,
                                // matching the other buttons in Settings.
                                ui.label(egui::RichText::new(settings_copy.words_count(dict_count)).size(body * 0.85).color(label_color));
                                ui.add_space(8.0);
                                if ui.add(egui::Button::new(
                                    egui::RichText::new(lang_for_settings.ui_edit()).size(15.0 * s)
                                ).min_size(egui::vec2(0.0, 28.0 * s))).activation_clicked() {
                                    open_userdict = true;
                                }
                            });
                            } // end Skriving tab

                            // ============ Tab 1: Tale (speech) ============
                            if settings_tab == 1 {
                            // -- Speech recognition --
                            ui.label(egui::RichText::new(lang_for_settings.ui_speech_recognition()).size(heading).strong().color(label_color));
                            ui.add_space(6.0);
                            ui.horizontal(|ui| {
                                if ui.selectable_label(
                                    new_whisper_mode == 0,
                                    egui::RichText::new(lang_for_settings.ui_stt_fast_model()).size(body),
                                ).activation_clicked() {
                                    new_whisper_mode = 0;
                                }
                                ui.add_space(6.0);
                                if ui.selectable_label(
                                    new_whisper_mode == 1,
                                    egui::RichText::new(lang_for_settings.ui_stt_best_model()).size(body),
                                ).activation_clicked() {
                                    new_whisper_mode = 1;
                                }
                                // Cloud STT — only offered when a proxy URL is
                                // configured (stt_cloud_url in settings.json).
                                // Intended for slow machines: local base model
                                // streams live text, our server does the final
                                // pass (it holds the Google credentials — no
                                // tokens on pupil machines).
                                if stt_cloud_available {
                                    ui.add_space(6.0);
                                    if ui.selectable_label(
                                        new_whisper_mode == 2,
                                        egui::RichText::new("Sky (server)").size(body),
                                    ).activation_clicked() {
                                        new_whisper_mode = 2;
                                    }
                                }
                            });

                            ui.add_space(16.0);
                            ui.separator();
                            ui.add_space(12.0);

                            // -- Voice --
                            ui.label(egui::RichText::new(lang_for_settings.ui_voice()).size(heading).strong().color(label_color));
                            ui.add_space(6.0);
                            let current = tts::current_voice();
                            let piper_root = tts::piper_data_root();
                            let (piper_voices, system_voices): (Vec<_>, Vec<_>) =
                                voice_list
                                    .iter()
                                    .filter(|v| tts::voice_matches_language(&v.name, &current_lang_code))
                                    .partition(|v| v.name.starts_with("piper:"));

                            if !piper_voices.is_empty() {
                                ui.label(egui::RichText::new("Piper").size(13.0).color(off_color));
                                for voice in &piper_voices {
                                    let ready = tts::piper_engine::voice_assets_exist(&piper_root, &voice.name);
                                    let is_selected = voice.name == current;
                                    let mut label = voice.name.clone();
                                    if !ready {
                                        label.push_str("  - ");
                                        label.push_str(settings_copy.not_downloaded());
                                    }
                                    let resp = ui.selectable_label(
                                        is_selected,
                                        egui::RichText::new(&label).size(body),
                                    );
                                    if resp.activation_clicked() && ready {
                                        selected_voice = Some(voice.name.clone());
                                    }
                                }
                                ui.add_space(6.0);
                            }

                            if !system_voices.is_empty() {
                                ui.label(egui::RichText::new("System").size(13.0).color(off_color));
                                for voice in &system_voices {
                                    let is_selected = voice.name == current;
                                    if ui.selectable_label(
                                        is_selected,
                                        egui::RichText::new(&voice.name).size(body),
                                    ).activation_clicked() {
                                        selected_voice = Some(voice.name.clone());
                                    }
                                }
                            }

                            if voice_list.is_empty() {
                                ui.label(egui::RichText::new(lang_for_settings.ui_no_voices_found()).size(body).color(off_color));
                            }

                            ui.add_space(16.0);
                            ui.separator();
                            ui.add_space(12.0);

                            // -- Speak on space --
                            ui.label(egui::RichText::new(lang_for_settings.ui_read_words_aloud()).size(heading).strong().color(label_color));
                            ui.add_space(6.0);
                            {
                                let label = if new_speak_on_space {
                                    lang_for_settings.ui_speak_on_space_on()
                                } else {
                                    lang_for_settings.ui_speak_on_space_off()
                                };
                                ui.add(egui::Checkbox::new(
                                    &mut new_speak_on_space,
                                    egui::RichText::new(label).size(body),
                                ));
                            }
                            } // end Tale tab

                            // ============ Tab 2: Visning (display) ============
                            if settings_tab == 2 {
                            // -- Color theme --
                            ui.label(egui::RichText::new(settings_copy.color_theme()).size(heading).strong().color(label_color));
                            ui.add_space(6.0);
                            ui.horizontal_wrapped(|ui| {
                                let themes = [
                                    (0u8, settings_copy.theme_label(0)),
                                    (1u8, settings_copy.theme_label(1)),
                                    (2u8, settings_copy.theme_label(2)),
                                    (3u8, settings_copy.theme_label(3)),
                                ];
                                for (idx, label) in themes.iter() {
                                    let tc = theme_for(*idx);
                                    // Show a little swatch so the user sees the theme bg.
                                    let resp = ui.selectable_label(
                                        new_theme == *idx,
                                        egui::RichText::new(*label).size(body).color(tc.text).background_color(tc.bg),
                                    );
                                    if resp.activation_clicked() {
                                        new_theme = *idx;
                                    }
                                }
                            });

                            ui.add_space(16.0);
                            ui.separator();
                            ui.add_space(12.0);

                            // -- Hover zoom (large-font preview on hover) --
                            ui.label(egui::RichText::new(settings_copy.hover_zoom()).size(heading).strong().color(label_color));
                            ui.add_space(6.0);
                            {
                                let label = if new_hover_zoom {
                                    settings_copy.hover_zoom_on()
                                } else {
                                    settings_copy.hover_zoom_off()
                                };
                                ui.add(egui::Checkbox::new(
                                    &mut new_hover_zoom,
                                    egui::RichText::new(label).size(body),
                                ));
                            }

                            ui.add_space(16.0);
                            ui.separator();
                            ui.add_space(12.0);

                            // -- UI scale --
                            ui.label(egui::RichText::new(lang_for_settings.ui_size()).size(heading).strong().color(label_color));
                            ui.add_space(6.0);
                            ui.horizontal(|ui| {
                                let minus = ui.add(egui::Button::new(egui::RichText::new("  −  ").size(body)));
                                minus.widget_info(|| egui::WidgetInfo::labeled(egui::WidgetType::Button, true, settings_copy.decrease_size()));
                                if minus.activation_clicked() {
                                    new_ui_scale = (new_ui_scale - 0.1).max(0.5);
                                }
                                ui.label(egui::RichText::new(format!("{:.0}%", new_ui_scale * 100.0)).size(body)
                                    .color(active_color));
                                let plus = ui.add(egui::Button::new(egui::RichText::new("  +  ").size(body)));
                                plus.widget_info(|| egui::WidgetInfo::labeled(egui::WidgetType::Button, true, settings_copy.increase_size()));
                                if plus.activation_clicked() {
                                    new_ui_scale = (new_ui_scale + 0.1).min(2.5);
                                }
                            });
                            } // end Visning tab

                            // ============ Tab 3: Språk (language) ============
                            if settings_tab == 3 {
                            ui.label(egui::RichText::new(settings_copy.app_language()).size(heading).strong().color(label_color));
                            ui.add_space(6.0);
                            ui.label(
                                egui::RichText::new(settings_copy.app_language_help())
                                    .size(13.0 * s)
                                    .color(off_color),
                            );
                            ui.add_space(8.0);
                            {
                                let selected_text = if new_ui_language_setting == "auto" {
                                    format!(
                                        "{} ({})",
                                        settings_copy.same_as_writing_language(),
                                        language_display_name(&current_lang_code)
                                    )
                                } else {
                                    language_display_name(&new_ui_language_setting).to_string()
                                };
                                egui::ComboBox::from_id_salt("settings_ui_language_combo")
                                    .selected_text(egui::RichText::new(selected_text).size(body))
                                    .width(300.0)
                                    .show_ui(ui, |ui| {
                                        for opt in INTERFACE_LANGUAGES {
                                            let label = match opt.code {
                                                Some(code) => language_display_name(code).to_string(),
                                                None => format!(
                                                    "{} ({})",
                                                    settings_copy.same_as_writing_language(),
                                                    language_display_name(&current_lang_code)
                                                ),
                                            };
                                            ui.selectable_value(
                                                &mut new_ui_language_setting,
                                                opt.setting.to_string(),
                                                egui::RichText::new(label).size(body),
                                            );
                                        }
                                    });
                            }

                            ui.add_space(16.0);
                            ui.separator();
                            ui.add_space(12.0);

                            ui.label(egui::RichText::new(settings_copy.writing_language()).size(heading).strong().color(label_color));
                            ui.add_space(6.0);
                            ui.label(
                                egui::RichText::new(settings_copy.writing_language_help())
                                    .size(13.0 * s)
                                    .color(off_color),
                            );
                            ui.add_space(8.0);

                            for lang in AVAILABLE_LANGUAGES {
                                let is_active = lang.code == current_lang_code;
                                let is_cached = downloader::language_cached(lang.code, &new_model_size);

                                ui.horizontal(|ui| {
                                    // Flag + name
                                    paint_lang_flag(ui, lang.code, 18.0);
                                    ui.add_space(6.0);
                                    let color = if is_active {
                                        on_color
                                    } else if is_cached {
                                        active_color
                                    } else {
                                        off_color
                                    };
                                    ui.label(egui::RichText::new(lang.name).size(body).color(color));

                                    ui.add_space(8.0);

                                    if is_active {
                                        ui.label(egui::RichText::new(settings_copy.active()).size(14.0 * s).color(on_color));
                                    } else if is_cached {
                                        // Already downloaded — offer to activate
                                        if ui.add(egui::Button::new(
                                            egui::RichText::new(settings_copy.activate()).size(15.0 * s)
                                        )).activation_clicked() {
                                            switch_to_language = Some(lang.code.to_string());
                                        }
                                    } else {
                                        // Not downloaded — offer to download + activate
                                        if ui.add(egui::Button::new(
                                            egui::RichText::new(settings_copy.download()).size(15.0 * s)
                                        )).activation_clicked() {
                                            switch_to_language = Some(lang.code.to_string());
                                        }
                                    }
                                });
                                ui.add_space(4.0);
                            }
                            } // end Språk tab

                            // Load errors (if any) — shown on every tab
                            if !load_errors.is_empty() {
                                ui.add_space(16.0);
                                ui.separator();
                                ui.add_space(12.0);
                                for err in &load_errors {
                                    let err_text = settings_error_text(err, settings_copy);
                                    ui.label(egui::RichText::new(err_text).size(16.0 * s)
                                        .color(egui::Color32::from_rgb(200, 50, 50)));
                                }
                            }

                            // Technical detail: only shown on hover over the version line below.
                            let bridge_detail = format!("{}: {}", settings_copy.bridge(), bridge_name);
                            ui.add_space(12.0);

                            // ── Version + auto-update banner ───────────────
                            // The displayed version prefers Velopack's
                            // current_version (the *installed* version Velopack
                            // tracks); falls back to CARGO_PKG_VERSION for
                            // dev runs / non-Velopack DMGs.
                            ui.add_space(6.0);
                            let version_str = self.update_service
                                .current_version()
                                .unwrap_or_else(|| env!("CARGO_PKG_VERSION").to_string());
                            ui.label(
                                egui::RichText::new(format!("Spell {} — Cognio AS", version_str))
                                    .size(14.0 * s)
                                    .color(off_color),
                            ).on_hover_text(&bridge_detail);

                            // Banner (only when there's something to surface).
                            // Status::NotInstalled is the only state we hide
                            // entirely — everything else is informative.
                            match self.update_service.status() {
                                crate::updates::Status::NotInstalled
                                | crate::updates::Status::Idle => {}
                                crate::updates::Status::Checking => {
                                    ui.add_space(4.0);
                                    ui.horizontal(|ui| {
                                        ui.spinner();
                                        ui.label(egui::RichText::new(settings_copy.checking_updates())
                                            .size(13.0 * s).color(off_color));
                                    });
                                }
                                crate::updates::Status::UpToDate => {
                                    ui.add_space(4.0);
                                    ui.horizontal(|ui| {
                                        ui.label(egui::RichText::new(settings_copy.up_to_date())
                                            .size(13.0 * s).color(on_color));
                                        if ui.button(
                                            egui::RichText::new(settings_copy.check_for_updates())
                                                .size(12.0 * s),
                                        ).activation_clicked() {
                                            self.update_service.check_now();
                                        }
                                    });
                                }
                                crate::updates::Status::Available { version } => {
                                    ui.add_space(4.0);
                                    ui.horizontal(|ui| {
                                        ui.label(
                                            egui::RichText::new(settings_copy.update_available(&version))
                                                .size(14.0 * s).strong().color(active_color),
                                        );
                                        if ui.button(
                                            egui::RichText::new(settings_copy.download_and_restart())
                                                .size(13.0 * s),
                                        ).activation_clicked() {
                                            self.update_service.download_and_restart();
                                        }
                                    });
                                }
                                crate::updates::Status::Downloading => {
                                    ui.add_space(4.0);
                                    ui.horizontal(|ui| {
                                        ui.spinner();
                                        ui.label(egui::RichText::new(settings_copy.downloading_update())
                                            .size(13.0 * s).color(off_color));
                                    });
                                }
                                crate::updates::Status::Ready => {
                                    ui.add_space(4.0);
                                    ui.label(egui::RichText::new(settings_copy.update_ready())
                                        .size(13.0 * s).color(on_color));
                                }
                                crate::updates::Status::Error { message } => {
                                    ui.add_space(4.0);
                                    ui.horizontal(|ui| {
                                        ui.label(
                                            egui::RichText::new(settings_copy.update_check_failed())
                                                .size(13.0 * s).color(off_color),
                                        ).on_hover_text(message);
                                        if ui.button(
                                            egui::RichText::new(settings_copy.try_again()).size(12.0 * s),
                                        ).activation_clicked() {
                                            self.update_service.check_now();
                                        }
                                    });
                                }
                            }
                            }); // end ScrollArea
                        });
                },
            );

            // Apply changes back
            if new_quality != self.quality {
                self.quality = new_quality;
                self.debounce_ms = if self.quality == 0 { 100 } else { 150 };
                log!("Quality changed to {}", self.quality);
            }
            if new_whisper_mode != self.whisper_mode {
                self.whisper_mode = new_whisper_mode;
                self.whisper_engine = None;
                self.whisper_streaming = None;
                log!("Whisper mode changed to {}", self.whisper_mode);
            }
            if new_speak_on_space != self.speak_on_space {
                self.speak_on_space = new_speak_on_space;
                log!("Speak on space: {}", self.speak_on_space);
            }
            if new_hover_zoom != self.hover_zoom {
                self.hover_zoom = new_hover_zoom;
                log!("Hover zoom: {}", self.hover_zoom);
            }
            if new_theme != self.theme {
                self.theme = new_theme;
                log!("Theme: {}", self.theme);
            }
            new_ui_language_setting = normalize_ui_language_setting(&new_ui_language_setting);
            if new_ui_language_setting != self.ui_language_setting {
                self.ui_language_setting = new_ui_language_setting.clone();
                self.ui_language = resolve_ui_language_bundle(&self.ui_language_setting, &*self.language);
                log!("UI language changed to {}", self.ui_language.code());
            }
            if (new_ui_scale - self.ui_scale).abs() > 0.01 {
                self.ui_scale = new_ui_scale;
            }
            let model_size_changed = new_model_size != current_model_size;
            if let Some(ref voice) = selected_voice {
                tts::set_voice(voice);
                tts::speak_word(&tts::available_voices().iter()
                    .find(|v| v.name == *voice)
                    .map(|v| v.sample_text.clone())
                    .unwrap_or_else(|| voice.clone()));
                save_settings(&UserSettings {
                    quality: self.quality,
                    whisper_mode: self.whisper_mode,
                    speak_on_space: self.speak_on_space,
                    ui_scale: self.ui_scale,
                    voice: voice.clone(),
                    language: self.language.code().to_string(),
                    ui_language: self.ui_language_setting.clone(),
                    hover_zoom: self.hover_zoom,
                    theme: self.theme,
                    model_size: new_model_size.clone(),
                    // Preserve any fields not explicitly set above (e.g.
                    // word_addin_wizard_dismissed) by loading current values.
                    ..load_settings()
                });
            }
            if open_userdict {
                self.show_userdict_window = true;
            }
            // Save to disk whenever any setting changed
            if new_quality != quality || new_whisper_mode != whisper_mode
                || new_speak_on_space != speak_on_space
                || new_hover_zoom != hover_zoom_prev
                || new_theme != theme_prev
                || new_ui_language_setting != ui_language_setting_prev
                || model_size_changed
                || (new_ui_scale - ui_scale).abs() > 0.01
            {
                save_settings(&UserSettings {
                    quality: self.quality,
                    whisper_mode: self.whisper_mode,
                    speak_on_space: self.speak_on_space,
                    ui_scale: self.ui_scale,
                    voice: tts::current_voice(),
                    language: self.language.code().to_string(),
                    ui_language: self.ui_language_setting.clone(),
                    hover_zoom: self.hover_zoom,
                    theme: self.theme,
                    model_size: new_model_size.clone(),
                    ..load_settings()
                });
            }
            if let Some(new_lang) = switch_to_language {
                // Save the new language and restart — download happens on startup
                save_settings(&UserSettings {
                    quality: self.quality,
                    whisper_mode: self.whisper_mode,
                    speak_on_space: self.speak_on_space,
                    ui_scale: self.ui_scale,
                    voice: tts::current_voice(),
                    language: new_lang.clone(),
                    ui_language: self.ui_language_setting.clone(),
                    hover_zoom: self.hover_zoom,
                    theme: self.theme,
                    model_size: new_model_size.clone(),
                    ..load_settings()
                });
                // Restart the process with the new language
                let exe = std::env::current_exe().unwrap();
                let mut cmd = std::process::Command::new(exe);
                cmd.arg("--language").arg(&new_lang);
                let _ = cmd.spawn();
                std::process::exit(0);
            }
            if model_size_changed {
                // Restart after performance changes that switch the local
                // downloaded asset. Startup will fetch anything missing before
                // the GUI comes back.
                let exe = std::env::current_exe().unwrap();
                let mut cmd = std::process::Command::new(exe);
                cmd.arg("--language").arg(self.language.code());
                let _ = cmd.spawn();
                std::process::exit(0);
            }
            if do_close {
                self.show_settings_window = false;
            }
        }
    }
}

fn normalize_language_code(code: &str) -> &'static str {
    match code {
        "nn" => "nn",
        "en" => "en",
        "nb" | "no" => "nb",
        _ => "nb",
    }
}

fn normalize_ui_language_setting(setting: &str) -> String {
    match setting {
        "auto" => "auto".to_string(),
        "nn" => "nn".to_string(),
        "en" => "en".to_string(),
        "nb" | "no" => "nb".to_string(),
        _ => "auto".to_string(),
    }
}

fn effective_ui_language_code(setting: &str, writing_code: &str) -> &'static str {
    match setting {
        "auto" | "" => normalize_language_code(writing_code),
        other => normalize_language_code(other),
    }
}

fn resolve_ui_language_bundle(
    setting: &str,
    writing_language: &dyn language::LanguageBundle,
) -> Arc<dyn language::LanguageBundle> {
    let code = effective_ui_language_code(setting, writing_language.code());
    language::resolve_language(code).unwrap_or_else(|_| {
        language::resolve_language(writing_language.code())
            .unwrap_or_else(|_| Arc::new(language::BokmalLanguage))
    })
}

fn language_display_name(code: &str) -> &'static str {
    AVAILABLE_LANGUAGES
        .iter()
        .find(|lang| lang.code == normalize_language_code(code))
        .map(|lang| lang.name)
        .unwrap_or("Bokmål")
}

#[derive(Clone, Copy)]
struct UiCopy {
    code: &'static str,
}

fn ui_copy_for(code: &str) -> UiCopy {
    UiCopy { code: normalize_language_code(code) }
}

fn update_toast_height(scale: f32) -> f32 {
    (32.0 * scale).max(30.0)
}

impl UiCopy {
    fn en(self) -> bool { self.code == "en" }
    fn nn(self) -> bool { self.code == "nn" }

    fn settings_tab_writing(self) -> &'static str {
        if self.en() { "Writing" } else { "Skriving" }
    }
    fn settings_tab_speech(self) -> &'static str {
        if self.en() { "Speech" } else { "Tale" }
    }
    fn settings_tab_display(self) -> &'static str {
        if self.en() { "Display" } else if self.nn() { "Vising" } else { "Visning" }
    }
    fn settings_tab_language(self) -> &'static str {
        if self.en() { "Language" } else { "Språk" }
    }
    fn app_language(self) -> &'static str {
        if self.en() { "App language" } else { "Appspråk" }
    }
    fn app_language_help(self) -> &'static str {
        if self.en() {
            "Controls menus, buttons, messages, and settings text."
        } else if self.nn() {
            "Styrer menyar, knappar, meldingar og tekst i innstillingane."
        } else {
            "Styrer menyer, knapper, meldinger og tekst i innstillingene."
        }
    }
    fn writing_language(self) -> &'static str {
        if self.en() { "Writing language" } else { "Skrivespråk" }
    }
    fn writing_language_help(self) -> &'static str {
        if self.en() {
            "Used for spelling, grammar, completions, speech models, voices, and downloads."
        } else if self.nn() {
            "Brukt for stavekontroll, grammatikk, ordforslag, talemodellar, stemmer og nedlastingar."
        } else {
            "Brukes for stavekontroll, grammatikk, ordforslag, talemodeller, stemmer og nedlastinger."
        }
    }
    fn same_as_writing_language(self) -> &'static str {
        if self.en() { "Same as writing language" } else if self.nn() { "Same som skrivespråk" } else { "Samme som skrivespråk" }
    }
    fn active(self) -> &'static str {
        if self.en() { "(active)" } else if self.nn() { "(aktivt)" } else { "(aktiv)" }
    }
    fn activate(self) -> &'static str {
        if self.en() { "Activate" } else { "Aktiver" }
    }
    fn download(self) -> &'static str {
        if self.en() { "Download" } else { "Last ned" }
    }
    fn not_downloaded(self) -> &'static str {
        if self.en() { "not downloaded" } else if self.nn() { "ikkje lasta ned" } else { "ikke lastet ned" }
    }
    fn words_count(self, count: usize) -> String {
        if self.en() {
            format!("{} {}", count, if count == 1 { "word" } else { "words" })
        } else {
            format!("{} ord", count)
        }
    }
    fn color_theme(self) -> &'static str {
        if self.en() { "Color theme" } else { "Fargetema" }
    }
    fn theme_label(self, idx: u8) -> &'static str {
        match (self.en(), idx) {
            (true, 0) => "Cream",
            (true, 1) => "Sea blue",
            (true, 2) => "Cool gray",
            (true, _) => "Dark",
            (false, 0) => "Krem",
            (false, 1) => "Havblå",
            (false, 2) => "Sval grå",
            (false, _) => "Mørk",
        }
    }
    fn hover_zoom(self) -> &'static str {
        if self.en() { "Enlarge words on hover" } else { "Forstørr ord ved hover" }
    }
    fn hover_zoom_on(self) -> &'static str {
        if self.en() {
            "On - suggestions are shown larger while the mouse is over them"
        } else if self.nn() {
            "På - forslag blir viste i stor skrift når musa er over"
        } else {
            "På - forslag vises i stor skrift når musen er over"
        }
    }
    fn hover_zoom_off(self) -> &'static str {
        if self.en() { "Off" } else { "Av" }
    }
    fn decrease_size(self) -> &'static str {
        if self.en() { "Decrease interface size" } else if self.nn() { "Reduser UI-storleik" } else { "Reduser UI-størrelse" }
    }
    fn increase_size(self) -> &'static str {
        if self.en() { "Increase interface size" } else if self.nn() { "Auk UI-storleik" } else { "Øk UI-størrelse" }
    }
    fn bridge(self) -> &'static str {
        if self.en() { "Bridge" } else { "Bro" }
    }
    fn checking_updates(self) -> &'static str {
        if self.en() { "Checking for updates ..." } else if self.nn() { "Ser etter oppdatering ..." } else { "Sjekker etter oppdatering ..." }
    }
    fn up_to_date(self) -> &'static str {
        if self.en() { "You have the latest version." } else { "Du har siste versjon." }
    }
    fn update_available(self, version: &str) -> String {
        if self.en() { format!("New version available: {}", version) } else if self.nn() { format!("Ny versjon tilgjengeleg: {}", version) } else { format!("Ny versjon tilgjengelig: {}", version) }
    }
    fn update_toast(self, version: &str) -> String {
        if self.en() {
            format!("Update {} available - open Settings", version)
        } else if self.nn() {
            format!("Oppdatering {} tilgjengeleg - opne Innstillingar", version)
        } else {
            format!("Oppdatering {} tilgjengelig - åpne Innstillinger", version)
        }
    }
    fn download_and_restart(self) -> &'static str {
        if self.en() { "Download and restart" } else { "Last ned og start på nytt" }
    }
    fn downloading_update(self) -> &'static str {
        if self.en() { "Downloading update ..." } else if self.nn() { "Lastar ned oppdatering ..." } else { "Laster ned oppdatering ..." }
    }
    fn update_ready(self) -> &'static str {
        if self.en() { "Update ready - restarting app ..." } else if self.nn() { "Oppdatering klar - appen startar på nytt ..." } else { "Oppdatering klar - appen starter på nytt ..." }
    }
    fn update_check_failed(self) -> &'static str {
        if self.en() { "Could not check for updates." } else if self.nn() { "Kunne ikkje sjå etter oppdatering." } else { "Kunne ikke sjekke etter oppdatering." }
    }
    fn check_for_updates(self) -> &'static str {
        if self.en() { "Check for updates" } else if self.nn() { "Sjå etter oppdatering" } else { "Sjekk etter oppdateringer" }
    }
    fn try_again(self) -> &'static str {
        if self.en() { "Try again" } else { "Prøv igjen" }
    }
    fn rule_label(self) -> &'static str {
        if self.en() { "Rule" } else { "Regel" }
    }
    fn show_more(self) -> &'static str {
        if self.en() { "Show more" } else if self.nn() { "Vis meir" } else { "Vis mer" }
    }
    fn hide_details(self) -> &'static str {
        if self.en() { "Hide details" } else if self.nn() { "Skjul detaljar" } else { "Skjul detaljer" }
    }
    fn dictation_disabled(self) -> &'static str {
        if self.en() {
            "Speech to text needs Dictation. Turn it on in System Settings > Keyboard > Dictation."
        } else if self.nn() {
            "Tale til tekst krev diktering. Slå det på i Systeminnstillingar > Tastatur > Diktering."
        } else {
            "Tale til tekst krever diktering. Slå det på i Systeminnstillinger > Tastatur > Diktering."
        }
    }
    fn speech_not_ready(self) -> &'static str {
        if self.en() { "Speech recognition is not ready yet. Check Settings for details." } else if self.nn() { "Talegjenkjenning er ikkje klar enno. Sjå Innstillingar for detaljar." } else { "Talegjenkjenning er ikke klar ennå. Se Innstillinger for detaljer." }
    }
    fn speech_too_slow(self) -> &'static str {
        if self.en() {
            "Speech recognition is too slow on this computer. Try shorter sentences."
        } else if self.nn() {
            "Talegjenkjenninga er for treg på denne maskina. Prøv kortare setningar."
        } else {
            "Talegjenkjenningen er for treg på denne maskinen. Prøv kortere setninger."
        }
    }
    fn speech_service_unavailable(self) -> &'static str {
        if self.en() {
            "The speech service is not available right now. Please try again later."
        } else if self.nn() {
            "Taletenesta er ikkje tilgjengeleg akkurat no. Prøv igjen seinare."
        } else {
            "Taletjenesten er ikke tilgjengelig akkurat nå. Prøv igjen senere."
        }
    }
    fn microphone_error(self, err: &str) -> String {
        if self.en() { format!("Microphone error: {}", err) } else { format!("Mikrofonfeil: {}", err) }
    }
    fn speech_load_failed(self, err: &str) -> String {
        if self.en() { format!("Speech recognition failed to load: {}", err) } else if self.nn() { format!("Talegjenkjenning kunne ikkje lastast: {}", err) } else { format!("Talegjenkjenning kunne ikke lastes: {}", err) }
    }
    fn speech_streaming_failed(self, err: &str) -> String {
        if self.en() { format!("Speech recognition streaming failed to load: {}", err) } else if self.nn() { format!("Direkte talegjenkjenning kunne ikkje lastast: {}", err) } else { format!("Direkte talegjenkjenning kunne ikke lastes: {}", err) }
    }
    fn speech_stopped_unexpectedly(self) -> &'static str {
        if self.en() { "Speech recognition stopped unexpectedly. Please try again." } else if self.nn() { "Talegjenkjenning stoppa uventa. Prøv igjen." } else { "Talegjenkjenning stoppet uventet. Prøv igjen." }
    }
    fn speech_timed_out(self) -> &'static str {
        if self.en() { "Speech recognition took too long. Please try again with a shorter recording." } else if self.nn() { "Talegjenkjenning tok for lang tid. Prøv igjen med eit kortare opptak." } else { "Talegjenkjenning tok for lang tid. Prøv igjen med et kortere opptak." }
    }
    fn speech_language_mismatch(self, selected_language: &str) -> String {
        if self.en() {
            format!("Speech did not look like {}. Select the correct writing language or try again.", selected_language)
        } else if self.nn() {
            format!("Talespr\u{00e5}ket ser ikkje ut til \u{00e5} vere {}. Vel rett skrivespr\u{00e5}k eller pr\u{00f8}v igjen.", selected_language)
        } else {
            format!("Talespr\u{00e5}ket ser ikke ut til \u{00e5} v\u{00e6}re {}. Velg riktig skrivespr\u{00e5}k eller pr\u{00f8}v igjen.", selected_language)
        }
    }
    fn download_title(self, lang_name: &str) -> String {
        if self.en() { format!("Spell - Downloading {}", lang_name) } else if self.nn() { format!("Spell - Lastar ned {}", lang_name) } else { format!("Spell - Laster ned {}", lang_name) }
    }
    fn download_heading(self, lang_name: &str) -> String {
        if self.en() { format!("Downloading {}...", lang_name) } else if self.nn() { format!("Lastar ned {}...", lang_name) } else { format!("Laster ned {}...", lang_name) }
    }
    fn download_failed(self) -> &'static str {
        if self.en() { "Download failed. Some files are missing." } else if self.nn() { "Nedlasting feila. Nokre filer manglar." } else { "Nedlasting feilet. Noen filer mangler." }
    }
    fn download_detail(self) -> &'static str {
        if self.en() { "Detail" } else { "Detalj" }
    }
    fn download_error(self) -> &'static str {
        if self.en() { "Error" } else { "Feil" }
    }
    fn download_done(self) -> &'static str {
        if self.en() { "Done" } else { "Ferdig" }
    }
    fn download_waiting(self) -> &'static str {
        if self.en() { "Waiting..." } else if self.nn() { "Ventar..." } else { "Venter..." }
    }
    fn close(self) -> &'static str {
        if self.en() { "Close" } else { "Lukk" }
    }
    fn download_error_context(self) -> &'static str {
        if self.en() { "Download" } else if self.nn() { "Nedlasting" } else { "Nedlasting" }
    }
    fn whisper_download_context(self) -> &'static str {
        if self.en() { "Whisper download" } else if self.nn() { "Whisper-nedlasting" } else { "Whisper-nedlasting" }
    }
}

/// Blend an accent color toward the base (theme.bg) by `amount` (0..1).
/// Used to produce subtle tinted cards that don't blow out dark themes.
fn tint_bg(base: egui::Color32, accent: egui::Color32, amount: f32) -> egui::Color32 {
    let a = amount.clamp(0.0, 1.0);
    let mix = |b: u8, c: u8| ((b as f32) * (1.0 - a) + (c as f32) * a) as u8;
    egui::Color32::from_rgb(
        mix(base.r(), accent.r()),
        mix(base.g(), accent.g()),
        mix(base.b(), accent.b()),
    )
}

fn toolbar_button_side(icon_size: f32) -> f32 {
    (icon_size + 7.0).max(18.0)
}

/// Clickable toolbar icon with a proper accessibility name and stable hitbox.
fn ax_icon(
    ui: &mut egui::Ui,
    icon: &str,
    icon_size: f32,
    color: egui::Color32,
    label: &str,
) -> egui::Response {
    let side = toolbar_button_side(icon_size);
    let (rect, resp) = ui.allocate_exact_size(
        egui::vec2(side, side),
        egui::Sense::click() | egui::Sense::hover(),
    );
    resp.widget_info(|| egui::WidgetInfo::labeled(egui::WidgetType::Button, true, label));
    let resp = resp.on_hover_text(label);
    if resp.hovered() {
        ui.ctx().set_cursor_icon(egui::CursorIcon::PointingHand);
        // Soft rounded highlight so it is clear the icon is a button.
        ui.painter().rect_filled(rect, 6.0, color.gamma_multiply(0.12));
    }
    ui.painter().text(
        rect.center(),
        egui::Align2::CENTER_CENTER,
        icon,
        egui::FontId::proportional(icon_size),
        color,
    );
    resp
}

fn ax_close_icon(
    ui: &mut egui::Ui,
    icon_size: f32,
    color: egui::Color32,
    label: &str,
) -> egui::Response {
    let side = toolbar_button_side(icon_size);
    let (rect, resp) = ui.allocate_exact_size(
        egui::vec2(side, side),
        egui::Sense::click() | egui::Sense::hover(),
    );
    resp.widget_info(|| egui::WidgetInfo::labeled(egui::WidgetType::Button, true, label));
    let resp = resp.on_hover_text(label);
    if resp.hovered() {
        ui.ctx().set_cursor_icon(egui::CursorIcon::PointingHand);
    }

    let stroke_color = if resp.hovered() {
        egui::Color32::from_rgb(220, 50, 50)
    } else {
        color
    };
    let center = rect.center();
    let cross_sz = (icon_size * 0.32).max(4.5);
    let stroke = egui::Stroke::new((icon_size * 0.10).max(1.4), stroke_color);
    ui.painter().line_segment(
        [center + egui::vec2(-cross_sz, -cross_sz), center + egui::vec2(cross_sz, cross_sz)],
        stroke,
    );
    ui.painter().line_segment(
        [center + egui::vec2(cross_sz, -cross_sz), center + egui::vec2(-cross_sz, cross_sz)],
        stroke,
    );
    resp
}

fn response_clicked(ui: &egui::Ui, resp: &egui::Response, use_press_event: bool) -> bool {
    if use_press_event {
        ui.input(|i| {
            press_event_hits_response(
                i.pointer.button_pressed(egui::PointerButton::Primary),
                resp.hovered(),
                i.pointer.interact_pos(),
                resp.rect,
                cfg!(target_os = "macos"),
            )
        })
    } else {
        resp.clicked()
    }
}

/// Click for windows that may not be active (Settings): macOS and Windows
/// spend the first click on activating the window, so the release alone
/// never makes a `clicked()`. Count the mouse-down there, like the toolbar.
trait ActivationClick {
    fn activation_clicked(&self) -> bool;
}

impl ActivationClick for egui::Response {
    fn activation_clicked(&self) -> bool {
        if !cfg!(any(target_os = "windows", target_os = "macos")) {
            return self.clicked();
        }
        self.enabled()
            && self.ctx.input(|i| {
                press_event_hits_response(
                    i.pointer.button_pressed(egui::PointerButton::Primary),
                    self.hovered(),
                    i.pointer.interact_pos(),
                    self.rect,
                    cfg!(target_os = "macos"),
                )
            })
    }
}

fn press_event_hits_response(
    primary_pressed: bool,
    hovered: bool,
    interact_pos: Option<egui::Pos2>,
    response_rect: egui::Rect,
    allow_interact_position: bool,
) -> bool {
    primary_pressed
        && (hovered
            || (allow_interact_position
                && interact_pos.is_some_and(|pos| response_rect.contains(pos))))
}

#[cfg(any(target_os = "macos", test))]
fn mac_manual_minimize_after_focus(
    manual_minimized: bool,
    was_focused: bool,
    is_focused: bool,
) -> bool {
    manual_minimized && !(is_focused && !was_focused)
}

#[cfg(test)]
mod response_click_tests {
    use super::{mac_manual_minimize_after_focus, press_event_hits_response};

    #[test]
    fn macos_press_requires_a_current_interaction_position_when_not_hovered() {
        let rect = egui::Rect::from_min_max(egui::pos2(10.0, 10.0), egui::pos2(30.0, 30.0));

        assert!(press_event_hits_response(
            true,
            false,
            Some(egui::pos2(20.0, 20.0)),
            rect,
            true,
        ));
        assert!(!press_event_hits_response(true, false, None, rect, true));
    }

    #[test]
    fn macos_manual_minimize_clears_only_after_a_restore_focus_transition() {
        assert!(mac_manual_minimize_after_focus(true, true, true));
        assert!(mac_manual_minimize_after_focus(true, true, false));
        assert!(!mac_manual_minimize_after_focus(true, false, true));
        assert!(!mac_manual_minimize_after_focus(false, false, true));
    }
}

fn toolbar_clicked(ui: &egui::Ui, resp: &egui::Response, use_press_event: bool) -> bool {
    response_clicked(ui, resp, use_press_event)
}

/// Paint a small Norwegian flag at the given position.
fn paint_norwegian_flag(painter: &egui::Painter, pos: egui::Pos2, size: f32) {
    let w = size * 1.5;
    let h = size;
    let rect = egui::Rect::from_min_size(pos, egui::vec2(w, h));

    // Red background
    let red = egui::Color32::from_rgb(186, 12, 47);
    painter.rect_filled(rect, 2.0, red);

    // White cross
    let white = egui::Color32::WHITE;
    let cx = pos.x + w * 0.36; // cross center x (off-center like real flag)
    let cross_w = h * 0.22;    // white cross width
    // Vertical bar
    painter.rect_filled(
        egui::Rect::from_min_max(
            egui::pos2(cx - cross_w / 2.0, pos.y),
            egui::pos2(cx + cross_w / 2.0, pos.y + h),
        ), 0.0, white,
    );
    // Horizontal bar
    painter.rect_filled(
        egui::Rect::from_min_max(
            egui::pos2(pos.x, pos.y + h / 2.0 - cross_w / 2.0),
            egui::pos2(pos.x + w, pos.y + h / 2.0 + cross_w / 2.0),
        ), 0.0, white,
    );

    // Blue cross (inside white)
    let blue = egui::Color32::from_rgb(0, 32, 91);
    let blue_w = h * 0.12;
    // Vertical bar
    painter.rect_filled(
        egui::Rect::from_min_max(
            egui::pos2(cx - blue_w / 2.0, pos.y),
            egui::pos2(cx + blue_w / 2.0, pos.y + h),
        ), 0.0, blue,
    );
    // Horizontal bar
    painter.rect_filled(
        egui::Rect::from_min_max(
            egui::pos2(pos.x, pos.y + h / 2.0 - blue_w / 2.0),
            egui::pos2(pos.x + w, pos.y + h / 2.0 + blue_w / 2.0),
        ), 0.0, blue,
    );

    // Border
    painter.rect_stroke(rect, 2.0, egui::Stroke::new(1.0, egui::Color32::from_rgb(180, 180, 180)), egui::StrokeKind::Outside);
}

/// Paint a small Union Jack (UK flag) at the given position.
fn paint_uk_flag(painter: &egui::Painter, pos: egui::Pos2, size: f32) {
    let w = size * 1.5;
    let h = size;
    let rect = egui::Rect::from_min_size(pos, egui::vec2(w, h));

    // Blue background
    let blue = egui::Color32::from_rgb(0, 36, 125);
    painter.rect_filled(rect, 2.0, blue);

    // White diagonal cross (St Andrew's + St Patrick's)
    let white = egui::Color32::WHITE;
    let diag_w = h * 0.12;
    // Top-left to bottom-right
    painter.line_segment(
        [rect.left_top(), rect.right_bottom()],
        egui::Stroke::new(diag_w, white),
    );
    // Top-right to bottom-left
    painter.line_segment(
        [egui::pos2(rect.right(), rect.top()), egui::pos2(rect.left(), rect.bottom())],
        egui::Stroke::new(diag_w, white),
    );

    // Red diagonal (thinner, offset for St Patrick's)
    let red = egui::Color32::from_rgb(207, 20, 43);
    let red_w = h * 0.06;
    painter.line_segment(
        [rect.left_top(), rect.right_bottom()],
        egui::Stroke::new(red_w, red),
    );
    painter.line_segment(
        [egui::pos2(rect.right(), rect.top()), egui::pos2(rect.left(), rect.bottom())],
        egui::Stroke::new(red_w, red),
    );

    // White cross (St George's background)
    let cross_w = h * 0.22;
    let cx = pos.x + w / 2.0;
    let cy = pos.y + h / 2.0;
    painter.rect_filled(
        egui::Rect::from_min_max(egui::pos2(cx - cross_w / 2.0, pos.y), egui::pos2(cx + cross_w / 2.0, pos.y + h)),
        0.0, white,
    );
    painter.rect_filled(
        egui::Rect::from_min_max(egui::pos2(pos.x, cy - cross_w / 2.0), egui::pos2(pos.x + w, cy + cross_w / 2.0)),
        0.0, white,
    );

    // Red cross (St George's)
    let red_cross_w = h * 0.12;
    painter.rect_filled(
        egui::Rect::from_min_max(egui::pos2(cx - red_cross_w / 2.0, pos.y), egui::pos2(cx + red_cross_w / 2.0, pos.y + h)),
        0.0, red,
    );
    painter.rect_filled(
        egui::Rect::from_min_max(egui::pos2(pos.x, cy - red_cross_w / 2.0), egui::pos2(pos.x + w, cy + red_cross_w / 2.0)),
        0.0, red,
    );

    // Border
    painter.rect_stroke(rect, 2.0, egui::Stroke::new(1.0, egui::Color32::from_rgb(180, 180, 180)), egui::StrokeKind::Outside);
}

/// Paint a flag for the given language code and return the space used.
fn paint_lang_flag(ui: &mut egui::Ui, lang_code: &str, size: f32) {
    let (rect, _response) = ui.allocate_exact_size(egui::vec2(size * 1.5, size), egui::Sense::hover());
    match lang_code {
        "nb" | "nn" => paint_norwegian_flag(ui.painter(), rect.min, size),
        "en" => paint_uk_flag(ui.painter(), rect.min, size),
        _ => {}
    }
}

// ── Language picker: shown on first run ──
// Default UI language is Bokmål for the picker itself.

// ── Word add-in setup wizard (macOS only) ──────────────────────────────────
//
// Shown once after the language picker if Microsoft Word is installed and the
// integration isn't fully set up yet. The same wizard is also reachable from
// Settings later. Idempotent: each step (cert gen, CA trust, manifest copy)
// is safe to re-run, so school IT admins can pre-deploy via MDM/M365 and the
// wizard will detect "Ready" and skip silently.
//
// Returns true if the user took an action that means we should NOT prompt
// again at next launch (Installed or explicitly dismissed). Returns false
// if the wizard wasn't shown (no Word, already Ready, etc.).

#[cfg(target_os = "macos")]
fn run_word_addin_wizard() -> bool {
    use crate::setup::word_addin_setup as setup;

    // Skip silently if there's nothing to do
    match setup::check_status() {
        setup::SetupStatus::NoWord | setup::SetupStatus::Ready => return false,
        setup::SetupStatus::NeedsSetup => {}
    }

    #[derive(Clone, PartialEq)]
    enum Phase {
        Initial,
        Installing,
        Done,
        Error(String),
    }

    let phase: Arc<Mutex<Phase>> = Arc::new(Mutex::new(Phase::Initial));
    let dismissed: Arc<Mutex<bool>> = Arc::new(Mutex::new(false));

    let options = eframe::NativeOptions {
        viewport: spell_viewport_builder()
            .with_inner_size([520.0, 300.0])
            .with_decorations(true)
            .with_title("Spell — Word-integrasjon"),
        ..Default::default()
    };

    struct WizardApp {
        phase: Arc<Mutex<Phase>>,
        dismissed: Arc<Mutex<bool>>,
        /// Window height last requested, so the window fits each phase's content.
        height: f32,
    }

    impl eframe::App for WizardApp {
        fn ui(&mut self, _ui: &mut egui::Ui, _frame: &mut eframe::Frame) {}

        fn update(&mut self, ctx: &egui::Context, _frame: &mut eframe::Frame) {
            ctx.set_visuals(egui::Visuals::light());
            let phase = self.phase.lock().map(|p| p.clone()).unwrap_or(Phase::Initial);
            let wanted = match phase {
                Phase::Initial | Phase::Installing => 300.0,
                Phase::Error(_) => 340.0,
                Phase::Done => 480.0,
            };
            if (wanted - self.height).abs() > 0.5 {
                self.height = wanted;
                ctx.send_viewport_cmd(egui::ViewportCommand::InnerSize(egui::vec2(520.0, wanted)));
            }

            egui::CentralPanel::default()
                .frame(egui::Frame::new().fill(egui::Color32::WHITE).inner_margin(28.0))
                .show(ctx, |ui| {
                    ui.vertical_centered(|ui| {
                        ui.add_space(6.0);
                        ui.label(egui::RichText::new("Word-integrasjon")
                            .size(24.0).strong().color(egui::Color32::from_rgb(40, 40, 40)));
                        ui.add_space(14.0);

                        match &phase {
                            Phase::Initial => {
                                ui.label(egui::RichText::new(
                                    "Spell kan rette stavefeil direkte i Microsoft Word.\n\n\
                                     For å aktivere må Spell installere et sikkerhetssertifikat \
                                     som Word stoler på. Du blir bedt om passordet ditt én gang.")
                                    .size(14.5).color(egui::Color32::from_rgb(80, 80, 80)));
                                ui.add_space(28.0);
                                ui.horizontal(|ui| {
                                    // Centre the two buttons (130 + 12 + 200 wide).
                                    ui.add_space(((ui.available_width() - 342.0) / 2.0).max(0.0));
                                    if ui.add_sized([130.0, 36.0],
                                        egui::Button::new(egui::RichText::new("Hopp over").size(15.0)),
                                    ).clicked() {
                                        if let Ok(mut d) = self.dismissed.lock() { *d = true; }
                                        ctx.send_viewport_cmd(egui::ViewportCommand::Close);
                                    }
                                    ui.add_space(12.0);
                                    if ui.add_sized([200.0, 36.0],
                                        egui::Button::new(
                                            egui::RichText::new("Installer integrasjon").size(15.0).strong()
                                                .color(egui::Color32::WHITE)
                                        ).fill(egui::Color32::from_rgb(40, 110, 200)),
                                    ).clicked() {
                                        // Run setup in a background thread. The osascript admin
                                        // prompt is itself modal, so the UI just shows a spinner.
                                        let phase_arc = Arc::clone(&self.phase);
                                        let ctx_clone = ctx.clone();
                                        if let Ok(mut p) = phase_arc.lock() { *p = Phase::Installing; }
                                        ctx_clone.request_repaint();
                                        std::thread::spawn(move || {
                                            let result = crate::setup::word_addin_setup::run_full_setup();
                                            if let Ok(mut p) = phase_arc.lock() {
                                                *p = match result {
                                                    Ok(()) => Phase::Done,
                                                    Err(e) => Phase::Error(e.to_string()),
                                                };
                                            }
                                            ctx_clone.request_repaint();
                                        });
                                    }
                                });
                            }
                            Phase::Installing => {
                                ui.add_space(48.0);
                                ui.spinner();
                                ui.add_space(14.0);
                                ui.label(egui::RichText::new("Installerer …").size(15.0));
                                ui.add_space(8.0);
                                ui.label(egui::RichText::new(
                                    "Hvis du ser et passordvindu, skriv inn passordet ditt for \
                                     å fortsette.")
                                    .size(13.0).color(egui::Color32::from_rgb(120, 120, 120)));
                            }
                            Phase::Done => {
                                ui.label(egui::RichText::new("OK").size(28.0).strong()
                                    .color(egui::Color32::from_rgb(40, 160, 80)));
                                ui.add_space(8.0);
                                ui.label(egui::RichText::new("Ferdig!").size(20.0).strong());
                                ui.add_space(12.0);
                                ui.label(egui::RichText::new(
                                    "Slik bruker du Spell i Word:")
                                    .size(14.0).strong()
                                    .color(egui::Color32::from_rgb(60, 60, 60)));
                                ui.add_space(8.0);
                                ui.label(egui::RichText::new(
                                    "1. Start Microsoft Word på nytt.\n\
                                     2. Klikk på Sett inn (Insert) i menylinjen.\n\
                                     3. Klikk Mine tillegg (My Add-ins).\n\
                                     4. Klikk Spell. Et panel åpnes på høyre side.\n\
                                     5. Du må holde dette panelet åpent for at Spell \
                                        skal følge med på det du skriver i Word.")
                                    .size(13.5).color(egui::Color32::from_rgb(80, 80, 80)));
                                ui.add_space(20.0);
                                if ui.add_sized([120.0, 36.0],
                                    egui::Button::new(egui::RichText::new("Lukk").size(15.0)),
                                ).clicked() {
                                    if let Ok(mut d) = self.dismissed.lock() { *d = true; }
                                    ctx.send_viewport_cmd(egui::ViewportCommand::Close);
                                }
                            }
                            Phase::Error(msg) => {
                                ui.label(egui::RichText::new("⚠").size(48.0)
                                    .color(egui::Color32::from_rgb(200, 130, 30)));
                                ui.add_space(8.0);
                                ui.label(egui::RichText::new("Noe gikk galt").size(18.0).strong());
                                ui.add_space(8.0);
                                ui.label(egui::RichText::new(msg)
                                    .size(13.0).color(egui::Color32::from_rgb(120, 60, 60)));
                                ui.add_space(20.0);
                                ui.horizontal(|ui| {
                                    ui.add_space(((ui.available_width() - 232.0) / 2.0).max(0.0));
                                    if ui.add_sized([110.0, 32.0],
                                        egui::Button::new("Prøv igjen"),
                                    ).clicked() {
                                        if let Ok(mut p) = self.phase.lock() { *p = Phase::Initial; }
                                    }
                                    ui.add_space(12.0);
                                    if ui.add_sized([110.0, 32.0],
                                        egui::Button::new("Lukk"),
                                    ).clicked() {
                                        ctx.send_viewport_cmd(egui::ViewportCommand::Close);
                                    }
                                });
                            }
                        }
                    });
                });
        }
    }

    let phase_for_app = Arc::clone(&phase);
    let dismissed_for_app = Arc::clone(&dismissed);
    let _ = eframe::run_native(
        "Spell — Word-integrasjon",
        options,
        Box::new(move |_cc| Ok(Box::new(WizardApp {
            phase: phase_for_app,
            dismissed: dismissed_for_app,
            height: 300.0,
        }) as Box<dyn eframe::App>)),
    );

    // "Don't show again" if user installed successfully OR clicked Hopp over.
    let installed = matches!(*phase.lock().unwrap(), Phase::Done);
    let was_dismissed = *dismissed.lock().unwrap();
    installed || was_dismissed
}

#[cfg(not(target_os = "macos"))]
fn run_word_addin_wizard() -> bool { false }

fn run_language_picker() -> Option<String> {
    let chosen: Arc<Mutex<Option<String>>> = Arc::new(Mutex::new(None));

    let options = eframe::NativeOptions {
        viewport: spell_viewport_builder()
            .with_inner_size([400.0, 340.0])
            .with_decorations(true)
            .with_title("Spell — Velg språk"),
        ..Default::default()
    };

    struct PickerApp {
        chosen: Arc<Mutex<Option<String>>>,
    }

    impl eframe::App for PickerApp {
        fn ui(&mut self, _ui: &mut egui::Ui, _frame: &mut eframe::Frame) {}

        fn update(&mut self, ctx: &egui::Context, _frame: &mut eframe::Frame) {
            ctx.set_visuals(egui::Visuals::light());

            egui::CentralPanel::default()
                .frame(egui::Frame::new().fill(egui::Color32::WHITE).inner_margin(32.0))
                .show(ctx, |ui| {
                    ui.vertical_centered(|ui| {
                        ui.add_space(8.0);
                        ui.label(egui::RichText::new("Velg språk")
                            .size(26.0).strong().color(egui::Color32::from_rgb(40, 40, 40)));
                        ui.add_space(8.0);
                        ui.label(egui::RichText::new("Språkdata lastes ned etter valget.")
                            .size(16.0).color(egui::Color32::from_rgb(120, 120, 120)));
                        ui.add_space(24.0);

                        for lang in AVAILABLE_LANGUAGES {
                            let response = ui.horizontal(|ui| {
                                let btn_rect = ui.allocate_exact_size(
                                    egui::vec2(300.0, 48.0), egui::Sense::click()
                                );
                                let rect = btn_rect.0;
                                let response = btn_rect.1;

                                // Button background
                                let bg = if response.hovered() {
                                    egui::Color32::from_rgb(230, 240, 250)
                                } else {
                                    egui::Color32::from_rgb(245, 245, 245)
                                };
                                ui.painter().rect_filled(rect, 8.0, bg);
                                ui.painter().rect_stroke(rect, 8.0,
                                    egui::Stroke::new(1.0, egui::Color32::from_rgb(200, 200, 200)),
                                    egui::StrokeKind::Outside);

                                // Flag
                                let flag_y = rect.min.y + (rect.height() - 22.0) / 2.0;
                                let flag_pos = egui::pos2(rect.min.x + 16.0, flag_y);
                                match lang.code {
                                    "en" => paint_uk_flag(ui.painter(), flag_pos, 22.0),
                                    _ => paint_norwegian_flag(ui.painter(), flag_pos, 22.0),
                                }

                                // Text
                                ui.painter().text(
                                    egui::pos2(rect.min.x + 56.0, rect.center().y),
                                    egui::Align2::LEFT_CENTER,
                                    lang.name,
                                    egui::FontId::proportional(22.0),
                                    egui::Color32::from_rgb(40, 40, 40),
                                );

                                response
                            });

                            if response.inner.clicked() {
                                if let Ok(mut c) = self.chosen.lock() {
                                    *c = Some(lang.code.to_string());
                                }
                                ctx.send_viewport_cmd(egui::ViewportCommand::Close);
                            }
                            ui.add_space(10.0);
                        }
                    });
                });
        }
    }

    let chosen_clone = Arc::clone(&chosen);
    let _ = eframe::run_native(
        "Spell — Velg språk",
        options,
        Box::new(move |_cc| {
            Ok(Box::new(PickerApp { chosen: chosen_clone }) as Box<dyn eframe::App>)
        }),
    );

    chosen.lock().ok().and_then(|c| c.clone())
}

// ── Performance picker: shown on first run after language picker ──
//
// Returns the internal quality/model-size pair. Defaults to Balanced if the
// user closes the window.
fn run_performance_picker(lang_code: &str) -> (u8, String) {
    let chosen: Arc<Mutex<Option<u8>>> = Arc::new(Mutex::new(None));
    let picker_lang = lang_code.to_string();

    let options = eframe::NativeOptions {
        viewport: spell_viewport_builder()
            .with_inner_size([560.0, 560.0])
            .with_decorations(true)
            .with_title("Spell — Velg kvalitet"),
        ..Default::default()
    };

    struct PickerApp {
        chosen: Arc<Mutex<Option<u8>>>,
        lang_code: String,
    }

    impl eframe::App for PickerApp {
        fn ui(&mut self, _ui: &mut egui::Ui, _frame: &mut eframe::Frame) {}

        fn update(&mut self, ctx: &egui::Context, _frame: &mut eframe::Frame) {
            ctx.set_visuals(egui::Visuals::light());

            egui::CentralPanel::default()
                .frame(egui::Frame::new().fill(egui::Color32::WHITE).inner_margin(28.0))
                .show(ctx, |ui| {
                    ui.vertical_centered(|ui| {
                        ui.add_space(4.0);
                        ui.label(egui::RichText::new("Velg kvalitet")
                            .size(24.0).strong().color(egui::Color32::from_rgb(40, 40, 40)));
                        ui.add_space(6.0);
                        ui.label(egui::RichText::new("Du kan endre dette senere i innstillinger.")
                            .size(14.0).color(egui::Color32::from_rgb(120, 120, 120)));
                        ui.add_space(20.0);

                        for i in 0..performance_level_count(&self.lang_code) {
                            let level = performance_level_for_index(&self.lang_code, i);
                            let title = performance_level_label(&self.lang_code, level);
                            let desc = performance_level_description(&self.lang_code, level);
                            let card_rect = ui.allocate_exact_size(
                                egui::vec2(470.0, 76.0), egui::Sense::click()
                            );
                            let rect = card_rect.0;
                            let response = card_rect.1;
                            let bg = if response.hovered() {
                                egui::Color32::from_rgb(230, 240, 250)
                            } else {
                                egui::Color32::from_rgb(247, 247, 247)
                            };
                            ui.painter().rect_filled(rect, 10.0, bg);
                            ui.painter().rect_stroke(rect, 10.0,
                                egui::Stroke::new(1.0, egui::Color32::from_rgb(200, 200, 200)),
                                egui::StrokeKind::Outside);
                            ui.painter().text(
                                egui::pos2(rect.min.x + 20.0, rect.min.y + 22.0),
                                egui::Align2::LEFT_TOP,
                                title,
                                egui::FontId::proportional(20.0),
                                egui::Color32::from_rgb(30, 30, 30),
                            );
                            ui.painter().text(
                                egui::pos2(rect.min.x + 20.0, rect.min.y + 48.0),
                                egui::Align2::LEFT_TOP,
                                desc,
                                egui::FontId::proportional(13.5),
                                egui::Color32::from_rgb(95, 95, 95),
                            );

                            if response.clicked() {
                                if let Ok(mut c) = self.chosen.lock() {
                                    *c = Some(level);
                                }
                                ctx.send_viewport_cmd(egui::ViewportCommand::Close);
                            }
                            ui.add_space(12.0);
                        }
                    });
                });
        }
    }

    let chosen_clone = Arc::clone(&chosen);
    let _ = eframe::run_native(
        "Spell — Velg kvalitet",
        options,
        Box::new(move |_cc| {
            Ok(Box::new(PickerApp {
                chosen: chosen_clone,
                lang_code: picker_lang,
            }) as Box<dyn eframe::App>)
        }),
    );

    let level = chosen.lock().ok().and_then(|level| *level).unwrap_or(2);
    performance_settings_for_level(level, lang_code)
}

// ── Download window: shown when language data is missing ──

fn run_download_window(lang_code: &str) -> bool {
    let settings = load_settings();
    let ui_copy = ui_copy_for(effective_ui_language_code(&settings.ui_language, lang_code));
    let model_size = settings.model_size;
    let mut items = downloader::language_files(lang_code, &model_size);
    // Append Piper TTS files (model + FST + espeak-ng for English).
    // For "en" this performs a synchronous manifest fetch (~100 ms).
    items.extend(downloader::piper_files(lang_code));
    let whisper_mode = settings.whisper_mode;
    items.extend(downloader::whisper_files(lang_code, whisper_mode));
    let cancel = std::sync::Arc::new(std::sync::atomic::AtomicBool::new(false));
    let completed = std::sync::Arc::new(std::sync::atomic::AtomicBool::new(false));
    let progress = downloader::download_missing_with_cancel(items.clone(), std::sync::Arc::clone(&cancel));

    // If nothing to download, return immediately
    if downloader::all_done(&progress) {
        return true;
    }

    let lang_info = AVAILABLE_LANGUAGES.iter().find(|l| l.code == lang_code);
    let lang_name = lang_info.map(|l| l.name).unwrap_or(lang_code);
    let dl_lang_code = lang_code.to_string();

    let win_title = ui_copy.download_title(lang_name);
    let heading_text = ui_copy.download_heading(lang_name);

    let prog = std::sync::Arc::clone(&progress);
    let options = eframe::NativeOptions {
        viewport: spell_viewport_builder()
            .with_inner_size([720.0, 560.0])
            .with_decorations(true)
            .with_title(&win_title),
        ..Default::default()
    };

    struct DownloadApp {
        progress: downloader::SharedProgress,
        cancel: downloader::SharedCancel,
        completed: std::sync::Arc<std::sync::atomic::AtomicBool>,
        items: Vec<downloader::DownloadItem>,
        done: bool,
        heading: String,
        lang_code: String,
        ui_copy: UiCopy,
        error_text: &'static str,
        retry_text: &'static str,
        close_text: &'static str,
    }

    impl Drop for DownloadApp {
        fn drop(&mut self) {
            if !self.done && !self.completed.load(std::sync::atomic::Ordering::Acquire) {
                self.cancel.store(true, std::sync::atomic::Ordering::Release);
            }
        }
    }

    impl eframe::App for DownloadApp {
        fn ui(&mut self, _ui: &mut egui::Ui, _frame: &mut eframe::Frame) {}

        fn update(&mut self, ctx: &egui::Context, _frame: &mut eframe::Frame) {
            ctx.set_visuals(egui::Visuals::light());

            if ctx.input(|i| i.viewport().close_requested()) && !self.done {
                self.cancel.store(true, std::sync::atomic::Ordering::Release);
                ctx.send_viewport_cmd(egui::ViewportCommand::Close);
                return;
            }

            egui::CentralPanel::default()
                .frame(egui::Frame::new().fill(egui::Color32::WHITE).inner_margin(24.0))
                .show(ctx, |ui| {
                    ui.horizontal(|ui| {
                        paint_lang_flag(ui, &self.lang_code, 24.0);
                        ui.add_space(8.0);
                        ui.label(egui::RichText::new(&self.heading)
                            .size(22.0).strong().color(egui::Color32::from_rgb(50, 50, 50)));
                    });
                    ui.add_space(16.0);

                    let all_done = downloader::all_done(&self.progress);
                    let first_error = downloader::any_error(&self.progress);
                    let paused_on_error = first_error.is_some();
                    let mut retry_clicked = false;
                    let footer_height = if paused_on_error { 96.0 } else { 8.0 };
                    let scroll_height = (ui.available_height() - footer_height).max(160.0);

                    egui::ScrollArea::vertical()
                        .id_salt("download-progress-list")
                        .auto_shrink([false, false])
                        .max_height(scroll_height)
                        .show(ui, |ui| {
                            let rows = self.progress.lock()
                                .map(|items| grouped_download_rows(&items))
                                .unwrap_or_default();
                            for item in rows.iter() {
                                let row_width = ui.available_width();
                                let label_width = (row_width * 0.42).clamp(150.0, 420.0);
                                let progress_width = (row_width * 0.26).clamp(120.0, 220.0);

                                ui.horizontal(|ui| {
                                    let pct = if item.total > 0 {
                                        item.downloaded as f32 / item.total as f32
                                    } else {
                                        0.0
                                    };
                                    let status = if item.error.is_some() {
                                        Some(self.ui_copy.download_error().to_string())
                                    } else if item.done {
                                        Some(self.ui_copy.download_done().to_string())
                                    } else if item.count > 1 {
                                        Some(format!("{}/{}", item.done_count, item.count))
                                    } else if item.total > 0 {
                                        None
                                    } else {
                                        Some(self.ui_copy.download_waiting().to_string())
                                    };

                                    let color = if item.error.is_some() {
                                        egui::Color32::from_rgb(200, 50, 50)
                                    } else if item.done {
                                        egui::Color32::from_rgb(0, 130, 60)
                                    } else {
                                        egui::Color32::from_rgb(50, 50, 50)
                                    };

                                    ui.add_sized(
                                        [label_width, 22.0],
                                        egui::Label::new(egui::RichText::new(item.localized_display_label(self.ui_copy))
                                            .size(16.0).color(color)),
                                    );
                                    ui.add_space(8.0);

                                    if let Some(status) = status {
                                        ui.add_sized(
                                            [80.0, 22.0],
                                            egui::Label::new(egui::RichText::new(status)
                                                .size(14.0).color(color)),
                                        );
                                    } else {
                                        let bar = egui::ProgressBar::new(pct)
                                            .desired_width(progress_width)
                                            .text(format!("{:.0}%", pct * 100.0));
                                        ui.add(bar);
                                        let mb = item.downloaded as f64 / (1024.0 * 1024.0);
                                        let total_mb = item.total as f64 / (1024.0 * 1024.0);
                                        ui.label(egui::RichText::new(
                                            format!("{:.1}/{:.1} MB", mb, total_mb)
                                        ).size(13.0).color(egui::Color32::from_rgb(120, 120, 120)));
                                    }

                                    if item.error.is_some()
                                        && ui.button("↻").on_hover_text(self.retry_text).clicked()
                                    {
                                        retry_clicked = true;
                                    }
                                });

                                if let Some(err) = &item.error {
                                    ui.horizontal_wrapped(|ui| {
                                        ui.add_space(16.0);
                                        ui.label(egui::RichText::new(
                                            format!("{}: {}", self.ui_copy.download_detail(), download_error_code(err))
                                        ).size(12.0).color(egui::Color32::from_rgb(150, 50, 50)));
                                    });
                                }
                                ui.add_space(4.0);
                            }
                        });

                    if paused_on_error {
                        ui.add_space(12.0);
                        if let Some(err) = first_error {
                            ui.separator();
                            ui.label(egui::RichText::new(self.error_text)
                                .size(16.0).color(egui::Color32::from_rgb(200, 50, 50)));
                            ui.label(egui::RichText::new(format!("{}: {}", self.ui_copy.download_detail(), download_error_code(&err)))
                                .size(13.0).color(egui::Color32::from_rgb(100, 100, 100)));
                            ui.horizontal(|ui| {
                                if ui.button(self.retry_text).clicked() {
                                    retry_clicked = true;
                                }
                                if ui.button(self.close_text).clicked() {
                                    self.cancel.store(true, std::sync::atomic::Ordering::Release);
                                    ctx.send_viewport_cmd(egui::ViewportCommand::Close);
                                }
                            });
                        }
                    } else if all_done {
                        self.done = true;
                        self.completed.store(true, std::sync::atomic::Ordering::Release);
                        ui.add_space(12.0);
                        // Auto-close after download completes
                        ctx.send_viewport_cmd(egui::ViewportCommand::Close);
                    }

                    if retry_clicked {
                        self.cancel.store(false, std::sync::atomic::Ordering::Release);
                        self.progress = downloader::download_missing_with_cancel(
                            self.items.clone(),
                            std::sync::Arc::clone(&self.cancel),
                        );
                        self.done = false;
                    }
                });

            // Repaint frequently to update progress
            ctx.request_repaint_after(Duration::from_millis(100));
        }
    }

    let error_text_static: &'static str = ui_copy.download_failed();
    let retry_text_static: &'static str = ui_copy.try_again();
    let completed_for_app = std::sync::Arc::clone(&completed);
    let cancel_for_app = std::sync::Arc::clone(&cancel);
    let _ = eframe::run_native(
        &win_title,
        options,
        Box::new(move |_cc| {
            Ok(Box::new(DownloadApp {
                progress: prog,
                cancel: cancel_for_app,
                completed: completed_for_app,
                items,
                done: false,
                heading: heading_text,
                lang_code: dl_lang_code,
                ui_copy,
                error_text: error_text_static,
                retry_text: retry_text_static,
                close_text: ui_copy.close(),
            }) as Box<dyn eframe::App>)
        }),
    );

    let completed_ok = completed.load(std::sync::atomic::Ordering::Acquire)
        || (downloader::all_done(&progress) && downloader::any_error(&progress).is_none());
    if !completed_ok {
        cancel.store(true, std::sync::atomic::Ordering::Release);
    }
    completed_ok
}

fn download_error_code(err: &str) -> &str {
    err.split_whitespace().next().unwrap_or("UNKNOWN_DOWNLOAD_ERROR")
}

fn user_facing_download_error(context: &str, err: &str, ui: UiCopy) -> String {
    let code = download_error_code(err);
    match code {
        "HTTP_404_KEY_NOT_FOUND" => {
            if let Some(key) = s3_key_from_download_error(err) {
                if ui.en() {
                    format!("{}: missing file on the download server ({})", context, key)
                } else if ui.nn() {
                    format!("{}: fila manglar på nedlastingsserveren ({})", context, key)
                } else {
                    format!("{}: filen mangler på nedlastingsserveren ({})", context, key)
                }
            } else {
                if ui.en() {
                    format!("{}: missing file on the download server", context)
                } else if ui.nn() {
                    format!("{}: fila manglar på nedlastingsserveren", context)
                } else {
                    format!("{}: filen mangler på nedlastingsserveren", context)
                }
            }
        }
        "HTTP_403_FORBIDDEN_OR_SIG_INVALID" => {
            if ui.en() {
                format!("{}: download authorization failed", context)
            } else if ui.nn() {
                format!("{}: nedlastingsgodkjenning feila", context)
            } else {
                format!("{}: nedlastingsgodkjenning feilet", context)
            }
        }
        "HTTP_408_TIMEOUT" => {
            if ui.en() { format!("{}: download timed out", context) } else { format!("{}: nedlastingen tidsavbrøt", context) }
        }
        "HTTP_429_RATE_LIMITED" => {
            if ui.en() { format!("{}: download rate limited", context) } else { format!("{}: nedlastingen ble begrenset av serveren", context) }
        }
        "HTTP_5XX_SERVER_ERROR" => {
            if ui.en() { format!("{}: download server error", context) } else { format!("{}: serverfeil under nedlasting", context) }
        }
        _ => {
            if ui.en() { format!("{} failed: {}", context, code) } else { format!("{} feilet: {}", context, code) }
        }
    }
}

fn settings_error_text(err: &str, ui: UiCopy) -> String {
    if err.contains("X-Amz-Signature=") || err.contains("body_first_500=") {
        if let Some(rest) = err.strip_prefix("Whisper download: ") {
            return user_facing_download_error(ui.whisper_download_context(), rest, ui);
        }
        return user_facing_download_error(ui.download_error_context(), err, ui);
    }
    err.to_string()
}

fn s3_key_from_download_error(err: &str) -> Option<String> {
    let marker = "url=https://eu2.contabostorage.com/spell/";
    let rest = err.split(marker).nth(1)?;
    let url_part = rest.split_whitespace().next().unwrap_or(rest);
    let key = url_part.split('?').next().unwrap_or(url_part).trim_matches('/');
    if key.is_empty() {
        None
    } else {
        Some(key.to_string())
    }
}

#[derive(Default)]
struct DownloadDisplayRow {
    label: String,
    downloaded: u64,
    total: u64,
    done: bool,
    error: Option<String>,
    count: usize,
    done_count: usize,
}

impl DownloadDisplayRow {
    fn localized_display_label(&self, ui: UiCopy) -> String {
        let label = localized_download_label(&self.label, ui);
        if self.count > 1 {
            format!("{} ({})", label, self.count)
        } else {
            label
        }
    }
}

fn localized_download_label(label: &str, ui: UiCopy) -> String {
    let plain = label.trim();
    let lower = plain.to_lowercase();
    let mapped = match lower.as_str() {
        "språkmodell" | "language model" => Some(if ui.en() { "Language model" } else { "Språkmodell" }),
        "tokenizer" => Some("Tokenizer"),
        "ytelsesdata" => Some(if ui.en() { "Performance data" } else if ui.nn() { "Ytingsdata" } else { "Ytelsesdata" }),
        "ordbok" | "dictionary" => Some(if ui.en() { "Dictionary" } else { "Ordbok" }),
        "ordfrekvens" | "ordfrekvenser" | "word frequencies" => Some(if ui.en() { "Word frequencies" } else if ui.nn() { "Ordfrekvens" } else { "Ordfrekvenser" }),
        "grammatikk" | "grammar" => Some(if ui.en() { "Grammar" } else { "Grammatikk" }),
        "sammensatte ord" | "samansette ord" | "compound words" => Some(if ui.en() { "Compound words" } else if ui.nn() { "Samansette ord" } else { "Sammensatte ord" }),
        "setningsdeling" | "sentence splitting" => Some(if ui.en() { "Sentence splitting" } else { "Setningsdeling" }),
        "norsk piper-modell" => Some(if ui.en() { "Norwegian Piper model" } else { "Norsk Piper-modell" }),
        "modellkonfig" => Some(if ui.en() { "Model config" } else { "Modellkonfig" }),
        "ordbok-fst" => Some(if ui.en() { "Dictionary FST" } else { "Ordbok-FST" }),
        "ordbok-verdier" => Some(if ui.en() { "Dictionary values" } else if ui.nn() { "Ordbok-verdiar" } else { "Ordbok-verdier" }),
        "fonemtabell" => Some(if ui.en() { "Phoneme table" } else { "Fonemtabell" }),
        "uttaleregler" => Some(if ui.en() { "Pronunciation rules" } else if ui.nn() { "Uttalereglar" } else { "Uttaleregler" }),
        "talemodell (rask)" => Some(if ui.en() { "Speech model (fast)" } else if ui.nn() { "Talemodell (rask)" } else { "Talemodell (rask)" }),
        "talemodell (beste)" => Some(if ui.en() { "Speech model (best)" } else if ui.nn() { "Talemodell (best)" } else { "Talemodell (beste)" }),
        "espeak-ng library" => Some(if ui.en() { "espeak-ng library" } else { "espeak-ng-bibliotek" }),
        "espeak-ng data" => Some(if ui.en() { "espeak-ng data" } else { "espeak-ng-data" }),
        _ => None,
    };
    if let Some(mapped) = mapped {
        return mapped.to_string();
    }

    if let Some(rest) = plain.strip_prefix("English: ") {
        return if ui.en() {
            format!("English: {}", rest)
        } else if ui.nn() {
            format!("Engelsk: {}", rest)
        } else {
            format!("Engelsk: {}", rest)
        };
    }
    if let Some(rest) = plain.strip_prefix("Config: ") {
        return if ui.en() {
            format!("Config: {}", rest)
        } else {
            format!("Konfig: {}", rest)
        };
    }

    plain.to_string()
}

fn grouped_download_rows(items: &[downloader::DownloadProgress]) -> Vec<DownloadDisplayRow> {
    let mut rows: Vec<DownloadDisplayRow> = Vec::new();
    for item in items {
        if let Some(row) = rows.iter_mut().find(|row| row.label == item.label) {
            row.downloaded = row.downloaded.saturating_add(item.downloaded);
            row.total = row.total.saturating_add(item.total);
            row.done = row.done && item.done;
            row.count += 1;
            if item.done {
                row.done_count += 1;
            }
            if row.error.is_none() {
                row.error = item.error.clone();
            }
        } else {
            rows.push(DownloadDisplayRow {
                label: item.label.clone(),
                downloaded: item.downloaded,
                total: item.total,
                done: item.done,
                error: item.error.clone(),
                count: 1,
                done_count: usize::from(item.done),
            });
        }
    }
    rows
}

fn main() -> eframe::Result {
    let debug_mode = std::env::args().any(|arg| arg == "--debug");
    logging::configure_debug_logging(debug_mode);

    // Install the log-crate forwarder so velopack's internal logging
    // (and any other dep that uses log::*) flows into our LOG_FILE.
    // Without this every velopack diagnostic during an update check is
    // silently dropped, which is exactly what was hiding the real cause
    // of the "auto-update doesn't see new release" bug we hit on 0.1.3.
    logging::install_log_forwarder();

    // VelopackApp must run BEFORE anything else — during an in-place update,
    // the bootstrapper invokes our binary with special args (--veloapp-*),
    // does its work, and exits the process. Touching the platform layer or
    // any I/O before this point would race the bootstrapper. Mirrors what
    // ConcentrateDotNet does at the top of Program.cs.
    let mut velo_app = velopack::VelopackApp::build();
    #[cfg(target_os = "windows")]
    {
        velo_app = velo_app
            .on_before_update_fast_callback(|_| {
                native_host::unregister_native_messaging_host_best_effort();
                native_host::stop_native_bridge_processes_best_effort();
            })
            .on_before_uninstall_fast_callback(|_| {
                native_host::unregister_native_messaging_host_best_effort();
                native_host::stop_native_bridge_processes_best_effort();
            });
    }
    velo_app.run();

    #[cfg(target_os = "macos")]
    platform::macos::configure_swipl_home_env();
    #[cfg(target_os = "windows")]
    platform::windows::configure_swipl_home_env();

    // Refresh the S3-distributed cloud-STT config in the background — the
    // settings UI and mode-2 engine read the cached file whenever needed.
    std::thread::spawn(downloader::refresh_stt_cloud_config);

    let setup_platform = platform::create_platform();

    // Clear stale underlines from previous session (saved in document formatting)
    #[cfg(target_os = "macos")]
    {
        let _ = std::process::Command::new("osascript")
            .arg("-e")
            .arg("tell application \"Microsoft Word\"\ntry\nset f to font object of text object of active document\nset underline of f to underline none\nend try\nend tell")
            .output();
    }

    // --clear-cache: remove all downloaded data and settings (for testing)
    if std::env::args().any(|a| a == "--clear-cache") {
        let data = downloader::data_dir();
        eprintln!("Clearing cache: {}", data.display());
        let _ = std::fs::remove_dir_all(&data);
        let settings = settings_path();
        eprintln!("Clearing settings: {}", settings.display());
        let _ = std::fs::remove_file(&settings);
        eprintln!("Cache cleared.");
    }

    // Set ORT_DYLIB_PATH if not already set
    if std::env::var("ORT_DYLIB_PATH").is_err() {
        let candidates = setup_platform.ort_dylib_candidates();
        for path in &candidates {
            if std::path::Path::new(path).exists() {
                unsafe { std::env::set_var("ORT_DYLIB_PATH", path); }
                break;
            }
        }
    }

    #[cfg(target_os = "windows")]
    if let Ok(path) = std::env::var("ORT_DYLIB_PATH") {
        let normalized = path.replace('/', "\\").to_ascii_lowercase();
        if normalized.ends_with("\\windows\\system32\\onnxruntime.dll") {
            eprintln!(
                "Ignoring incompatible Windows System32 ONNX Runtime DLL: {}",
                path
            );
            unsafe { std::env::remove_var("ORT_DYLIB_PATH"); }
        }
    }

    #[cfg(target_os = "windows")]
    if std::env::var("ORT_DYLIB_PATH").map(|s| s.is_empty()).unwrap_or(true) {
        eprintln!(
            "ONNX Runtime 1.23+ not found; NorBERT completions will stay disabled. \
Set ORT_DYLIB_PATH or place onnxruntime.dll under C:\\onnxruntime\\onnxruntime-win-x64-1.24.4\\lib."
        );
        log!(
            "Startup: ONNX Runtime 1.23+ not found; skipped ORT fallback to avoid incompatible System32 DLL"
        );
    }

    /// Test helper: block until all pending BERT worker responses are received.
    fn drain_bert_responses(app: &mut ContextApp) {
        // Wait up to 30s for all pending responses
        let deadline = Instant::now() + Duration::from_secs(30);
        while (!app.pending_spelling_bert.is_empty()
            || !app.pending_grammar_bert.is_empty()
            || !app.pending_consonant_bert.is_empty())
            && Instant::now() < deadline
        {
            // Collect one response at a time to avoid borrow issues
            let resp = app.bert_worker.as_mut().and_then(|w| w.try_recv());
            match resp {
                Some(bert_worker::BertResponse::SpellingScore { id, scored_candidates }) => {
                    if let Some(idx) = app.pending_spelling_bert.iter().position(|p| p.request_id == id) {
                        let pending = app.pending_spelling_bert.remove(idx);
                        app.handle_spelling_bert_response(pending, &scored_candidates);
                    } else if let Some(idx) = app.pending_grammar_bert.iter().position(|p| p.request_id == id) {
                        let pending = app.pending_grammar_bert.remove(idx);
                        app.handle_grammar_bert_response(pending, &scored_candidates);
                    } else if let Some(idx) = app.pending_consonant_bert.iter().position(|p| p.request_id == id) {
                        let pending = app.pending_consonant_bert.remove(idx);
                        app.handle_consonant_bert_response(pending, &scored_candidates);
                    }
                }
                Some(bert_worker::BertResponse::MlmForward { .. }) => {}
                Some(bert_worker::BertResponse::Completion { .. }) => {}
                None => {
                    std::thread::sleep(Duration::from_millis(10));
                }
            }
        }
    }

    // Console spelling test mode — exercises exact same code as GUI
    if std::env::args().any(|a| a == "--test-spelling") {
        eprintln!("=== Spelling test mode ===");
        let test_language: std::sync::Arc<dyn language::LanguageBundle> =
            std::sync::Arc::new(language::BokmalLanguage);
        let test_paths = resolve_paths(&*test_language, "base");
        let mut app = ContextApp::new(test_language, true, 2, false, UserSettings::default(), test_paths);
        // Wait for startup (BERT model loading) to complete
        if let Some(rx) = app.startup_rx.take() {
            eprintln!("Waiting for BERT model to load...");
            while let Ok(item) = rx.recv() {
                match item {
                    StartupItem::Completer { model_label: _, model, prefix_index, baselines, wordfreq, embedding_store, errors } => {
                        if let Some(m) = model {
                            app.bert_worker = Some(bert_worker::spawn_bert_worker(
                                m, egui::Context::default(), build_bpe_completions, build_mtag_completions, build_right_completions,
                                Arc::new(prefix_index.clone().unwrap_or_default()),
                                baselines.clone(),
                                wordfreq.as_ref().cloned(),
                                embedding_store.clone(),
                                app.analyzer.clone(),
                                None,
                                app.compound_fst.clone(),
                                app.language.clone().into(),
                            ));
                            app.bert_ready = true;
                            eprintln!("BERT worker spawned");
                        }
                        app.prefix_index = prefix_index;
                        app.baselines = baselines;
                        app.wordfreq = wordfreq;
                        app.embedding_store = embedding_store;
                        app.load_errors.extend(errors);
                    }
                }
            }
        }
        if !app.bert_ready {
            eprintln!("ERROR: BERT model not loaded!");
            std::process::exit(1);
        }
        let mut pass = 0;
        let mut fail = 0;

        // --- Spelling suggestion tests (word NOT in dictionary) ---
        let spelling_tests: Vec<(&str, &str, &str)> = vec![
            ("fotbal", "jeg spiller og fotbal", "fotball"),
            ("blåsjell", "vi spiser blåsjell", "blåskjell"),
            ("spitlt", "Jeg hadde spitlt fotball.", "spilt"),
            ("skriverfeil", "Det er en skriverfeil.", "skrivefeil"),
        ];
        for (word, sentence, expected) in &spelling_tests {
            app.last_spell_checked_word.clear();
            app.writing_errors.clear();
            app.pending_consonant_checks.clear();
            app.pending_consonant_bert.clear();
            app.pending_spelling_bert.clear();
            app.pending_spelling_grammar.clear();
            app.check_spelling(word, sentence, "", 0);
            // Drain BERT worker responses (async consonant + spelling re-ranking)
            drain_bert_responses(&mut app);
            app.validate_consonant_checks();
            app.upgrade_spelling_suggestions();
            // Drain again for any spelling upgrade requests
            drain_bert_responses(&mut app);
            let suggestion = app.writing_errors.first()
                .map(|e| e.suggestion.as_str()).unwrap_or("(none)");
            let ok = suggestion == *expected;
            if ok { pass += 1; } else { fail += 1; }
            println!("{} '{}' → '{}' (expected '{}')",
                if ok { "✓" } else { "✗" }, word, suggestion, expected);
        }

        // --- Consonant confusion tests (word IS in dictionary, sibling should win) ---
        eprintln!("\n=== Consonant confusion tests ===");
        let consonant_tests: Vec<(&str, &str, &str)> = vec![
            // (word, sentence, expected_variant_word)
            ("spil", "Det er et morsomt spil.", "spill"),
            ("spiler", "Jeg spiler og fotball.", "spiller"),
        ];
        for (word, sentence, expected_variant) in &consonant_tests {
            app.last_spell_checked_word.clear();
            app.writing_errors.clear();
            app.pending_consonant_checks.clear();
            app.pending_consonant_bert.clear();
            app.check_spelling(word, sentence, "", 0);
            // Drain BERT worker responses for consonant scoring
            drain_bert_responses(&mut app);
            eprintln!("  '{}': pending={}", word, app.pending_consonant_checks.len());
            app.validate_consonant_checks();
            let got = app.writing_errors.first()
                .map(|e| e.suggestion.as_str()).unwrap_or("(none)");
            let ok = got.contains(expected_variant);
            if ok { pass += 1; } else { fail += 1; }
            println!("{} consonant '{}' → '{}' (expected '{}')",
                if ok { "✓" } else { "✗" }, word, got, expected_variant);
        }

        println!("\n{}/{} passed", pass, pass + fail);
        std::process::exit(if fail == 0 { 0 } else { 1 });
    }

    let mut saved = load_settings();
    let grammar_completion = !std::env::args().any(|a| a == "--no-grammar");
    let show_debug_tab = debug_mode;
    let args: Vec<String> = std::env::args().collect();
    let cli_quality_forced = args.iter().any(|a| a == "--quality");
    let mut quality: u8 = {
        args.iter()
            .position(|a| a == "--quality")
            .and_then(|i| args.get(i + 1))
            .and_then(|v| v.parse().ok())
            .unwrap_or(saved.quality)
    };

    // Language: CLI flag overrides saved setting
    let lang_code: String = {
        args.iter()
            .position(|a| a == "--language")
            .and_then(|i| args.get(i + 1).cloned())
            .unwrap_or_else(|| {
                if saved.language.is_empty() { "nb".to_string() }
                else { saved.language.clone() }
            })
    };

    // ── First-run: language picker + performance picker + download ──
    let lang_code = if !downloader::language_cached(&lang_code, &saved.model_size) {
        // No cached data — show language picker first (unless CLI forced a language)
        let cli_forced = args.iter().any(|a| a == "--language");
        let picked = if cli_forced {
            lang_code.clone()
        } else {
            match run_language_picker() {
                Some(code) => code,
                None => {
                    eprintln!("No language selected — exiting.");
                    std::process::exit(0);
                }
            }
        };
        // Show the unified performance picker on first Norwegian launch.
        // English has a single downloaded text model today, so the regular
        // Settings quality control is enough there.
        if is_norwegian_lang_code(&picked) && saved.model_size == "base" {
            let cli_size = args.iter()
                .position(|a| a == "--model-size")
                .and_then(|i| args.get(i + 1).cloned());
            if let Some(size) = cli_size {
                if size != saved.model_size {
                    saved.model_size = size;
                    save_settings(&saved);
                }
            } else {
                let (picked_quality, picked_model_size) = run_performance_picker(&picked);
                if !cli_quality_forced {
                    quality = picked_quality;
                    saved.quality = picked_quality;
                }
                saved.model_size = picked_model_size;
                save_settings(&saved);
            }
        }
        eprintln!("Downloading language data for '{}' (model={})...", picked, saved.model_size);
        if !run_download_window(&picked) {
            eprintln!("Language download cancelled for '{}' — exiting.", picked);
            std::process::exit(0);
        }
        picked
    } else if !downloader::piper_cached(&lang_code) {
        // Language data is cached but Piper TTS assets aren't. Run the same
        // download window to fetch them. The window short-circuits if
        // everything is already present.
        eprintln!("Downloading Piper TTS assets for '{}'...", lang_code);
        if !run_download_window(&lang_code) {
            eprintln!("Package download cancelled for '{}' — exiting.", lang_code);
            std::process::exit(0);
        }
        lang_code
    } else {
        lang_code
    };

    // Persist the chosen language
    if saved.language != lang_code {
        saved.language = lang_code.clone();
        save_settings(&saved);
    }

    // ── Word-integrasjon wizard (macOS only, runs once) ────────────────────
    // Show if Word is installed AND we haven't completed/dismissed the wizard
    // yet. Idempotent: if a school IT admin already deployed cert + manifest
    // via MDM/M365, check_status() returns Ready and the wizard skips.
    //
    // Always refresh the wef manifest from the bundled one before/regardless of
    // the wizard. Users who installed Spell via the wizard months ago end up
    // with a stale manifest in Word's wef folder — the wizard's "manifest
    // exists" check considers that Ready and skips, so manifest updates
    // (e.g. adding the IconUrl in v0.1.0-test14) never reach Word until this
    // refresh runs. Cheap (small file copy, only happens if mtime/size differ).
    #[cfg(target_os = "macos")]
    {
        crate::setup::word_addin_setup::refresh_manifest_if_stale();
        match crate::setup::word_addin_setup::refresh_local_leaf_if_ca_trusted() {
            Ok(true) => log!("word-addin: refreshed local TLS leaf certificate"),
            Ok(false) => {}
            Err(e) => log!("word-addin: failed to refresh local TLS leaf certificate: {}", e),
        }
        let needs_repair = crate::setup::word_addin_setup::installed_manifest_needs_repair();
        if !saved.word_addin_wizard_dismissed || needs_repair {
            let dismissed_now = run_word_addin_wizard();
            if dismissed_now {
                saved.word_addin_wizard_dismissed = true;
                save_settings(&saved);
            }
        }
    }

    let selected_language: std::sync::Arc<dyn language::LanguageBundle> =
        match language::resolve_language(&lang_code) {
            Ok(l) => l,
            Err(e) => {
                eprintln!("Language: {}", e);
                std::process::exit(2);
            }
        };

    if grammar_completion {
        eprintln!("Grammar completion: ON");
    }
    eprintln!("SWI-Prolog engine: ON");
    eprintln!(
        "Language: {} ({})",
        selected_language.display_name(),
        selected_language.code()
    );
    let quality_name = match quality { 0 => "Raskere", 1 => "Normal", _ => "Høyeste kvalitet" };
    eprintln!("Quality: {} ({})", quality, quality_name);

    // Initialize TTS engine (platform-specific)
    setup_platform.init_tts(&*selected_language);
    if !saved.voice.is_empty() {
        let v = saved.voice.trim();
        // Acapela legacy voice ids: hardcoded "Kari22k_NV" or any voice ending
        // in "_NV" / containing "22k_". Drop them and keep the engine's default.
        let is_legacy_acapela = v == "Kari22k_NV" || v.contains("22k_") || v.ends_with("_NV");
        if is_legacy_acapela {
            log!("Dropping stale Acapela voice setting '{}', using engine default", v);
        } else if !tts::voice_matches_language(v, selected_language.code()) {
            log!(
                "Dropping saved voice '{}' because it does not match language '{}'",
                v,
                selected_language.code()
            );
            saved.voice = tts::current_voice();
            save_settings(&saved);
        } else {
            tts::set_voice(v);
        }
    }

    let options = eframe::NativeOptions {
        viewport: spell_viewport_builder()
            .with_inner_size([420.0, 250.0])
            .with_always_on_top()
            .with_decorations(false)
            .with_taskbar(true)
            .with_title("Spell")
            .with_close_button(true)
            .with_minimize_button(true),
        ..Default::default()
    };

    let language_for_app = std::sync::Arc::clone(&selected_language);
    eframe::run_native(
        "Spell",
        options,
        Box::new({
            let emoji_font = setup_platform.emoji_font_path().map(|s| s.to_owned());
            move |cc| {
                // Load Open Sans for dyslexia-friendly UI (recommended by British Dyslexia Association).
                // Use it for BOTH Proportional and Monospace families so no text ever falls back
                // to a system font that isn't dyslexia-friendly.
                let font_path = concat!(env!("CARGO_MANIFEST_DIR"), "/fonts/OpenSans-Regular.ttf");
                if let Ok(font_data) = std::fs::read(font_path) {
                    let mut fonts = egui::FontDefinitions::default();
                    fonts.font_data.insert(
                        "OpenSans".to_owned(),
                        egui::FontData::from_owned(font_data).into(),
                    );
                    fonts.families.get_mut(&egui::FontFamily::Proportional).unwrap()
                        .insert(0, "OpenSans".to_owned());
                    fonts.families.get_mut(&egui::FontFamily::Monospace).unwrap()
                        .insert(0, "OpenSans".to_owned());
                    // Add emoji font as fallback for emoji glyphs
                    if let Some(ref emoji_path) = emoji_font {
                        if let Ok(emoji_data) = std::fs::read(emoji_path) {
                            fonts.font_data.insert(
                                "EmojiFont".to_owned(),
                                egui::FontData::from_owned(emoji_data).into(),
                            );
                            fonts.families.get_mut(&egui::FontFamily::Proportional).unwrap()
                                .push("EmojiFont".to_owned());
                            fonts.families.get_mut(&egui::FontFamily::Monospace).unwrap()
                                .push("EmojiFont".to_owned());
                        }
                    }
                    cc.egui_ctx.set_fonts(fonts);
                    eprintln!("Loaded Open Sans font (Proportional + Monospace)");
                } else {
                    eprintln!("Warning: Open Sans font not found at {}", font_path);
                }
                let paths = resolve_paths(&*language_for_app, &saved.model_size);
                let app = ContextApp::new(language_for_app.clone(), grammar_completion, quality, show_debug_tab, saved, paths);
                // Start HTTP /errors endpoint for integration tests
                let errors_json = app.shared_errors_json.clone();
                std::thread::Builder::new().name("test-http".into()).spawn(move || {
                    if let Ok(listener) = std::net::TcpListener::bind("127.0.0.1:52580") {
                        log!("Test HTTP server listening on http://127.0.0.1:52580/errors");
                        for stream in listener.incoming().flatten() {
                            let mut buf = [0u8; 1024];
                            let _ = std::io::Read::read(&mut &stream, &mut buf);
                            let json = errors_json.lock().map(|j| j.clone()).unwrap_or_else(|_| "[]".into());
                            let resp = format!(
                                "HTTP/1.1 200 OK\r\nContent-Type: application/json\r\nAccess-Control-Allow-Origin: *\r\nContent-Length: {}\r\n\r\n{}",
                                json.len(), json
                            );
                            let _ = std::io::Write::write_all(&mut &stream, resp.as_bytes());
                        }
                    }
                }).ok();
                Ok(Box::new(app))
            }
        }),
    )
}
