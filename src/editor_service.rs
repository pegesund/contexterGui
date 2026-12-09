//! Versioned private stdio protocol for Concentrate's editor. Text stays local.
use std::collections::HashMap;
use std::io::{BufRead, Write};
use serde::{Deserialize, Serialize};

const MAX_TEXT: usize = 32_768;
#[derive(Deserialize)]
#[serde(deny_unknown_fields)]
struct Request { id: u64, op: String, #[serde(default)] language: String, #[serde(default)] text: String }
#[derive(Serialize)]
#[serde(rename_all = "camelCase")]
struct Finding { start: usize, length: usize, word: String, suggestions: Vec<String> }
struct Dictionary { analyzer: mtag::Analyzer, fst: fst::raw::Fst<Vec<u8>>, freq: HashMap<String,u64> }
struct Service { dictionaries: HashMap<String, Dictionary>, mic: Option<crate::stt::MicHandle>, tts_ready: bool }
impl Service {
 fn handle(&mut self, r: &Request) -> Result<serde_json::Value, String> {
  if !matches!(r.language.as_str(), "nb" | "nn") { return Err("Choose Bokmål or Nynorsk.".into()); }
  if r.text.encode_utf16().count() > MAX_TEXT { return Err("Select at most 32768 characters.".into()); }
  let lang = language::resolve_language(&r.language).map_err(|_| "Unsupported language")?;
  match r.op.as_str() {
   "hello" => Ok(serde_json::json!({"version":1})),
   "check" => {
    if !self.dictionaries.contains_key(&r.language) {
     let paths = crate::resolve_paths(&*lang,"base");
     let path = paths.mtag_fst.to_str().ok_or("Invalid dictionary path")?;
     let analyzer = mtag::Analyzer::new(path).map_err(|_| "Install this language in Spell first.")?;
     let fst = crate::compound_walker::load_fst_from_mfst(path).map_err(|_| "Spell dictionary is unavailable.")?;
     let freq = nostos_cognio::wordfreq::load_wordfreq(&paths.wordfreq,10);
     self.dictionaries.insert(r.language.clone(), Dictionary {analyzer,fst,freq});
    }
    let d = &self.dictionaries[&r.language];
    let regex = regex::Regex::new(r"[\p{L}\p{M}]+(?:['’-][\p{L}\p{M}]+)*").unwrap();
    let mut findings = Vec::new();
    for m in regex.find_iter(&r.text) {
     let word = m.as_str();
     let lower = word.to_lowercase();
     if word.chars().count() > 48 || d.analyzer.dict_lookup(word).is_some() || d.analyzer.dict_lookup(&lower).is_some() {continue;}
     let candidates = crate::spelling_scorer::find_candidates_pipeline(&d.analyzer,Some(&d.fst),Some(&d.freq),&[],&HashMap::new(),&lower,&r.text,&*lang);
     findings.push(Finding {start:r.text[..m.start()].encode_utf16().count(), length:word.encode_utf16().count(), word:word.into(), suggestions:candidates.into_iter().take(8).map(|(w,_)|w).collect()});
     if findings.len() == 100 {break;}
    }
    Ok(serde_json::json!({"findings":findings}))
   },
   "speak" => {
    if !self.tts_ready {crate::tts::init_tts(&*lang); self.tts_ready=true;}
    if !crate::tts::tts_available() {return Err("No speech voice is available in Spell.".into());}
    crate::tts::speak_selected_text(&r.text,&r.language);
    Ok(serde_json::json!({}))
   },
   "stopSpeech" => {crate::tts::stop_speaking();Ok(serde_json::json!({}))},
   "startDictation" => {
    if self.mic.is_some() {return Err("Dictation is already running.".into());}
    #[cfg(target_os="macos")]
    let handle = crate::stt::start_recording_live(lang.stt_language_code());
    #[cfg(target_os="windows")]
    let handle = {
     let (fast,_,_) = lang.whisper_model_names();
     let path=crate::downloader::whisper_model_path(&r.language,fast);
     let engine=crate::stt::WhisperEngine::load(&crate::whisper_dll_dir().to_string_lossy(),&path.to_string_lossy(),&*lang,&*lang)?;
     let shared=std::sync::Arc::new(std::sync::Mutex::new(Box::new(engine) as Box<dyn crate::stt::SttEngine>));
     crate::stt::start_recording(shared.clone(),shared,false,lang.ui_no_audio_captured().into())
    };
    #[cfg(not(any(target_os="macos",target_os="windows")))]
    let handle: Result<crate::stt::MicHandle,String> = Err("Unsupported platform".into());
    self.mic=Some(handle?);Ok(serde_json::json!({}))
   },
   "finishDictation" => {if let Some(h)=&self.mic {h.stop();} Ok(serde_json::json!({}))},
   "pollDictation" => {
    let mut text=String::new(); let mut finished=false;
    if let Some(h)=&self.mic {
     loop { match h.result_rx.try_recv() {
      Ok(result)=>{text=result.text;finished=!result.partial;if finished {break;}},
      Err(std::sync::mpsc::TryRecvError::Disconnected)=>{finished=true;break;},
      Err(_)=>break
     }}
    } else {finished=true;}
    if finished {self.mic=None;}
    // Existing STT engines also return human-readable errors through this channel.
    if text.starts_with("Feil:") || text.starts_with('(') {return Err("Speech recognition failed or captured no speech. Check microphone and speech permissions.".into());}
    Ok(serde_json::json!({"text":text,"finished":finished}))
   },
   _ => Err("Unknown editor operation.".into())
  }
 }
}
pub fn run() {
 let mut service=Service {dictionaries:HashMap::new(),mic:None,tts_ready:false};
 let stdin=std::io::stdin();let mut input=stdin.lock();let stdout=std::io::stdout();let mut output=stdout.lock();
 loop {
  let mut line=String::new();
  // Bound input before allocating/parsing arbitrary JSON. One child per editor.
  match input.by_ref().take(262_145).read_line(&mut line) {Ok(0)|Err(_)=>break,_=>{}}
  if line.len()>262_144 || !line.ends_with('\n') {break;}
  let response=match serde_json::from_str::<Request>(&line) {
   Ok(request)=>match service.handle(&request) {Ok(value)=>serde_json::json!({"id":request.id,"ok":true,"result":value}),Err(error)=>serde_json::json!({"id":request.id,"ok":false,"error":error})},
   Err(_)=>serde_json::json!({"id":0,"ok":false,"error":"Invalid editor request."})
  };
  if serde_json::to_writer(&mut output,&response).is_err() || writeln!(output).is_err() || output.flush().is_err() {break;}
 }
 if let Some(h)=service.mic {h.stop();}crate::tts::stop_speaking();
}
