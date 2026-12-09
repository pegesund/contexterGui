// STT module — trait-based platform dispatch.
// Windows: Whisper (C API via DLL). macOS: Apple SFSpeechRecognizer (future).

use std::sync::mpsc;
use std::sync::atomic::{AtomicBool, Ordering};
use std::sync::{Arc, Mutex};


/// Marker for "recorded, but too slow to transcribe in time"; the UI shows
/// it translated.
pub const TOO_SLOW: &str = "talegjenkjenningen ble for treg";

static MIC_RECORDING: AtomicBool = AtomicBool::new(false);

/// Set once the medium lane measures itself slower than ~1.2x realtime on
/// this machine: the lane then loses the race against the recording every
/// time AND steals CPU from the streaming lane, so future recordings skip
/// it entirely (streaming text becomes the final). Reset on app restart.
static LANE_TOO_SLOW: AtomicBool = AtomicBool::new(false);
/// Set when a streaming partial ran slower than realtime on this machine.
/// Live partials re-transcribe the whole recording every 2 s, so below
/// realtime they snowball (each pass longer than the last) and starve the
/// CPU. Once set, recordings skip live partials and transcribe once at stop.
static STREAMING_TOO_SLOW: AtomicBool = AtomicBool::new(false);

/// Whisper thread count for a model: never more than the CPU has. A 2-core
/// Pentium asked for 4 + 8 threads ran ~100x slower than realtime.
static SKIP_LIVE_PARTIALS: AtomicBool = AtomicBool::new(false);

/// Weak CPUs (see cpu_check.rs): don't run live partials at all — the whole
/// recording is transcribed once at stop (by the cloud in cloud mode).
pub fn set_skip_live_partials(skip: bool) {
    SKIP_LIVE_PARTIALS.store(skip, Ordering::Release);
}

pub fn whisper_threads(want: usize) -> usize {
    let cores = std::thread::available_parallelism().map(|n| n.get()).unwrap_or(4);
    want.min(cores).max(1)
}
// The UI may hide a recording before Whisper finishes its current blocking
// transcription. Keep a separate lease so that cannot start a second worker.
static MIC_SESSION_ACTIVE: AtomicBool = AtomicBool::new(false);
/// Saved audio from last recording — for re-transcription with final model
static SAVED_AUDIO: Mutex<Option<Vec<f32>>> = Mutex::new(None);

struct RecordingStateGuard;

impl Drop for RecordingStateGuard {
    fn drop(&mut self) {
        MIC_RECORDING.store(false, Ordering::Relaxed);
        MIC_SESSION_ACTIVE.store(false, Ordering::Release);
    }
}

fn begin_recording_session() -> Result<RecordingStateGuard, String> {
    MIC_SESSION_ACTIVE
        .compare_exchange(false, true, Ordering::AcqRel, Ordering::Acquire)
        .map_err(|_| "Already recording".to_string())?;
    MIC_RECORDING.store(true, Ordering::Release);
    Ok(RecordingStateGuard)
}

/// Trait for speech-to-text engines.
/// Implementations must be safe to call from a background thread.
pub trait SttEngine: Send + Sync {
    /// Transcribe 16kHz mono f32 audio to text.
    fn transcribe(&self, audio: &[f32]) -> String;
}

/// Result from transcription
pub struct TranscribeResult {
    pub text: String,
    /// true = partial (more coming), false = final
    pub partial: bool,
}

/// Handle for controlling microphone recording + transcription
pub struct MicHandle {
    stop_flag: Arc<AtomicBool>,
    stop_at: Arc<std::sync::Mutex<Option<std::time::Instant>>>,
    pub result_rx: mpsc::Receiver<TranscribeResult>,
}

impl MicHandle {
    pub fn stop(&self) {
        if let Ok(mut at) = self.stop_at.lock() {
            at.get_or_insert_with(std::time::Instant::now);
        }
        self.stop_flag.store(true, Ordering::Release);
        // Flip the UI's recording indicator IMMEDIATELY. The worker thread
        // may be stuck inside a whisper call for a long time on slow CPUs
        // (it only observes stop_flag between calls) — without this the
        // stop button looked dead for up to a minute on weak machines.
        // The worker still owns MIC_SESSION_ACTIVE until it really exits,
        // so a new session cannot start on top of the old stream.
        MIC_RECORDING.store(false, Ordering::Relaxed);
    }
}

pub fn is_recording() -> bool {
    MIC_RECORDING.load(Ordering::Relaxed)
}

pub fn force_stop() {
    // This is intentionally UI-only. The worker owns MIC_SESSION_ACTIVE until
    // it observes MicHandle::stop and exits after its current Whisper call.
    MIC_RECORDING.store(false, Ordering::Relaxed);
}

/// No-op engine that returns empty string — used for streaming when partials aren't needed
pub struct NoOpSttEngine;

impl SttEngine for NoOpSttEngine {
    fn transcribe(&self, _audio: &[f32]) -> String { String::new() }
}

fn lock_engine<'a>(
    engine: &'a Arc<Mutex<Box<dyn SttEngine>>>,
    label: &str,
) -> std::sync::MutexGuard<'a, Box<dyn SttEngine>> {
    match engine.lock() {
        Ok(guard) => guard,
        Err(poisoned) => {
            mic_log(&format!("Microphone: recovered poisoned {} STT engine lock", label));
            poisoned.into_inner()
        }
    }
}

// Platform implementations
#[cfg(target_os = "windows")]
mod windows_impl;
#[cfg(target_os = "windows")]
pub use windows_impl::WhisperEngine;

pub(crate) mod cloud;
pub use cloud::{CloudSttEngine, LocalFallback};

/// An engine shared between two users (the streaming lane and the cloud
/// engine's local fallback).
pub struct SharedEngine(pub std::sync::Arc<dyn SttEngine>);

impl SttEngine for SharedEngine {
    fn transcribe(&self, audio: &[f32]) -> String {
        self.0.transcribe(audio)
    }
}

#[cfg(target_os = "macos")]
mod macos_impl;
#[cfg(target_os = "macos")]
pub use macos_impl::MacSttEngine;
#[cfg(target_os = "macos")]
pub use macos_impl::start_recording_live;

/// Start recording from default microphone.
/// Uses `streaming_engine` for fast partial transcription during recording.
/// If `auto_final` is true, re-transcribes with `final_engine` after stop (Mac default).
/// If `auto_final` is false, uses streaming engine for final result (Windows: user clicks "Forbedre").
pub fn start_recording(
    final_engine: Arc<Mutex<Box<dyn SttEngine>>>,
    streaming_engine: Arc<Mutex<Box<dyn SttEngine>>>,
    auto_final: bool,
    no_audio_msg: String,
) -> Result<MicHandle, String> {
    let recording_guard = begin_recording_session()?;

    let stop_flag = Arc::new(AtomicBool::new(false));
    let stop_at: Arc<std::sync::Mutex<Option<std::time::Instant>>> =
        Arc::new(std::sync::Mutex::new(None));
    let (result_tx, result_rx) = mpsc::channel();

    let stop_clone = stop_flag.clone();
    let stop_at_clone = stop_at.clone();

    std::thread::spawn(move || {
        let _recording_guard = recording_guard;
        use cpal::traits::{DeviceTrait, HostTrait, StreamTrait};

        let host = cpal::default_host();
        let device = match host.default_input_device() {
            Some(d) => d,
            None => {
                mic_log("Microphone: no input device found");
                MIC_RECORDING.store(false, Ordering::Relaxed);
                let _ = result_tx.send(TranscribeResult { text: "(ingen mikrofon funnet)".into(), partial: false });
                return;
            }
        };
        mic_log(&format!("Microphone: using '{}'", device.name().unwrap_or_default()));

        let config = match device.default_input_config() {
            Ok(c) => c,
            Err(e) => {
                mic_log(&format!("Microphone: no config: {}", e));
                MIC_RECORDING.store(false, Ordering::Relaxed);
                let _ = result_tx.send(TranscribeResult { text: format!("Feil: {}", e), partial: false });
                return;
            }
        };
        let sample_rate = config.sample_rate().0;
        let channels = config.channels() as usize;
        mic_log(&format!("Microphone: {}Hz, {} channels, format {:?}", sample_rate, channels, config.sample_format()));

        let audio_buf: Arc<std::sync::Mutex<Vec<f32>>> = Arc::new(std::sync::Mutex::new(Vec::new()));
        let buf_clone = audio_buf.clone();

        let stream = match config.sample_format() {
            cpal::SampleFormat::F32 => {
                device.build_input_stream(
                    &config.into(),
                    move |data: &[f32], _: &cpal::InputCallbackInfo| {
                        let mut buf = buf_clone.lock().unwrap();
                        if channels == 1 {
                            buf.extend_from_slice(data);
                        } else {
                            for chunk in data.chunks(channels) {
                                let sum: f32 = chunk.iter().sum();
                                buf.push(sum / channels as f32);
                            }
                        }
                    },
                    |err| mic_log(&format!("Microphone error: {}", err)),
                    None,
                )
            }
            cpal::SampleFormat::I16 => {
                let buf_clone2 = audio_buf.clone();
                device.build_input_stream(
                    &config.into(),
                    move |data: &[i16], _: &cpal::InputCallbackInfo| {
                        let mut buf = buf_clone2.lock().unwrap();
                        if channels == 1 {
                            buf.extend(data.iter().map(|&s| s as f32 / 32768.0));
                        } else {
                            for chunk in data.chunks(channels) {
                                let sum: f32 = chunk.iter().map(|&s| s as f32 / 32768.0).sum();
                                buf.push(sum / channels as f32);
                            }
                        }
                    },
                    |err| mic_log(&format!("Microphone error: {}", err)),
                    None,
                )
            }
            fmt => {
                mic_log(&format!("Microphone: unsupported format {:?}", fmt));
                MIC_RECORDING.store(false, Ordering::Relaxed);
                let _ = result_tx.send(TranscribeResult { text: format!("Feil: format {:?}", fmt), partial: false });
                return;
            }
        };

        let stream = match stream {
            Ok(s) => s,
            Err(e) => {
                mic_log(&format!("Microphone: failed to build stream: {}", e));
                MIC_RECORDING.store(false, Ordering::Relaxed);
                let _ = result_tx.send(TranscribeResult { text: format!("Feil: {}", e), partial: false });
                return;
            }
        };

        if let Err(e) = stream.play() {
            mic_log(&format!("Microphone: failed to start: {}", e));
            MIC_RECORDING.store(false, Ordering::Relaxed);
            let _ = result_tx.send(TranscribeResult { text: format!("Feil: {}", e), partial: false });
            return;
        }

        mic_log("Microphone: recording started");

        // ── Medium lane (auto_final only) ─────────────────────────────────
        // The final (medium) model chews through the recording IN PARALLEL
        // with the base streaming lane, segment by segment, so the wait on
        // stop shrinks from "whole recording × medium speed" to "last
        // segment × medium speed". Segments are cut at the quietest point
        // near the 30s mark so we split between words, not inside them.
        // The lane owns the FINAL result in this mode; the main loop below
        // only does streaming partials.
        let lane_done = Arc::new(AtomicBool::new(false));
        let lane_discard = Arc::new(AtomicBool::new(false));
        let lane_gave_up = Arc::new(AtomicBool::new(false));
        let medium_lane: Option<std::thread::JoinHandle<()>> = if auto_final
            && !LANE_TOO_SLOW.load(Ordering::Acquire)
            && !STREAMING_TOO_SLOW.load(Ordering::Acquire)
        {
            let lane_buf = audio_buf.clone();
            let lane_stop = stop_clone.clone();
            let lane_engine = final_engine.clone();
            let lane_tx = result_tx.clone();
            let lane_no_audio = no_audio_msg.clone();
            // 20s segments: with small-q5 at ~2× realtime the lane stays
            // caught up, and the tail after stop is ≤20s of audio ≈ ≤10s
            // transcribe, typically ~5s.
            let segment_samples = sample_rate as usize * 20;
            let sr = sample_rate;
            let done_flag = lane_done.clone();
            let discard_flag = lane_discard.clone();
            let gave_up_flag = lane_gave_up.clone();
            Some(std::thread::spawn(move || {
                let mut done: usize = 0;
                let mut parts: Vec<String> = Vec::new();

                let transcribe_range = |from: usize, to: usize| -> String {
                    let raw: Vec<f32> = {
                        let buf = lane_buf.lock().unwrap();
                        buf[from..to.min(buf.len())].to_vec()
                    };
                    if raw.is_empty() {
                        return String::new();
                    }
                    // Cheap silence gate: don't run the model on dead air
                    // (its "no speech" placeholder would otherwise land in
                    // the middle of the assembled text).
                    let max_abs = raw.iter().fold(0.0f32, |m, s| m.max(s.abs()));
                    if max_abs < 1e-3 {
                        return String::new();
                    }
                    let audio_16k = if sr != 16000 { resample(&raw, sr, 16000) } else { raw };
                    let start = std::time::Instant::now();
                    let text = {
                        let eng = lock_engine(&lane_engine, "medium-lane");
                        eng.transcribe(&audio_16k)
                    };
                    mic_log(&format!(
                        "Medium lane: segment {:.1}s-{:.1}s transcribed in {:.1}s",
                        from as f64 / sr as f64, to as f64 / sr as f64,
                        start.elapsed().as_secs_f64()));
                    text
                };

                loop {
                    if lane_stop.load(Ordering::Acquire) {
                        break;
                    }
                    // Even the small streaming model can't keep up here, so
                    // the bigger final model certainly can't: stop competing
                    // for the CPU and let the streaming text be the final.
                    if STREAMING_TOO_SLOW.load(Ordering::Acquire) {
                        mic_log("Medium lane: streaming model is slower than realtime on this machine — giving up");
                        LANE_TOO_SLOW.store(true, Ordering::Release);
                        gave_up_flag.store(true, Ordering::Release);
                        return;
                    }
                    let available = { lane_buf.lock().unwrap().len() };
                    if available >= done + segment_samples {
                        // Cut at the quietest 20ms frame within the last 3s
                        // of the segment window.
                        let target = done + segment_samples;
                        let cut = {
                            let buf = lane_buf.lock().unwrap();
                            find_quiet_cut(&buf, target.saturating_sub(sr as usize * 3), target, sr as usize / 50)
                        };
                        let seg_start = std::time::Instant::now();
                        let text = transcribe_range(done, cut);
                        // Self-measurement on the first segment: below ~1.2x
                        // realtime the lane can never catch up with the
                        // recording AND it starves the streaming lane's CPU.
                        // Give up for the rest of this app session — the
                        // streaming text becomes the final instead.
                        let seg_secs = (cut - done) as f64 / sr as f64;
                        let factor = seg_secs / seg_start.elapsed().as_secs_f64().max(0.001);
                        if factor < 1.2 {
                            mic_log(&format!(
                                "Medium lane: {:.1}x realtime on this machine — giving up (streaming text will be the final)",
                                factor));
                            LANE_TOO_SLOW.store(true, Ordering::Release);
                            gave_up_flag.store(true, Ordering::Release);
                            return;
                        }
                        if !text.trim().is_empty() {
                            parts.push(text.trim().to_string());
                        }
                        done = cut;
                    } else {
                        std::thread::sleep(std::time::Duration::from_millis(200));
                    }
                }

                // Tail after stop: whatever the lane hasn't processed yet.
                let total = { lane_buf.lock().unwrap().len() };
                if total == 0 {
                    done_flag.store(true, Ordering::Release);
                    if !discard_flag.load(Ordering::Acquire) {
                        let _ = lane_tx.send(TranscribeResult { text: lane_no_audio, partial: false });
                    }
                    return;
                }
                if total > done {
                    let tail_start = std::time::Instant::now();
                    let text = transcribe_range(done, total);
                    // Short recordings never ran an in-loop segment, so the
                    // tail is the first (and only) measurement opportunity —
                    // teach the rest of the session even though this result
                    // is already computed and will be delivered if in time.
                    let tail_secs = (total - done) as f64 / sr as f64;
                    let factor = tail_secs / tail_start.elapsed().as_secs_f64().max(0.001);
                    if factor < 1.2 && !LANE_TOO_SLOW.load(Ordering::Acquire) {
                        mic_log(&format!(
                            "Medium lane: tail ran {:.1}x realtime — future recordings use streaming text as final",
                            factor));
                        LANE_TOO_SLOW.store(true, Ordering::Release);
                    }
                    if !text.trim().is_empty() {
                        parts.push(text.trim().to_string());
                    }
                }
                // The recording thread only waits a grace period for us — on
                // slow machines it has already delivered the streaming text
                // as the final and set the discard flag; our (very late)
                // result must then be dropped, not shown on top.
                if discard_flag.load(Ordering::Acquire) {
                    mic_log("Medium lane: result discarded (grace period expired, streaming text already delivered)");
                    return;
                }
                let assembled = parts.join(" ");
                let final_text = if assembled.trim().is_empty() { lane_no_audio } else { assembled };
                mic_log(&format!("Medium lane: final assembled ({} chars)", final_text.len()));
                done_flag.store(true, Ordering::Release);
                let _ = lane_tx.send(TranscribeResult { text: final_text, partial: false });
            }))
        } else {
            None
        };

        let first_chunk_samples = sample_rate as usize * 2;
        let chunk_interval_samples = sample_rate as usize * 2;
        let mut last_transcribed_len: usize = 0;
        let mut next_threshold = first_chunk_samples;
        // Latest streaming text — the fallback final on machines where the
        // medium lane can't finish within the post-stop grace period.
        let mut last_partial_text = String::new();

        loop {
            if stop_clone.load(Ordering::Acquire) {
                break;
            }
            std::thread::sleep(std::time::Duration::from_millis(100));

            let current_len = {
                let buf = audio_buf.lock().unwrap();
                buf.len()
            };

            if !STREAMING_TOO_SLOW.load(Ordering::Acquire)
                && !SKIP_LIVE_PARTIALS.load(Ordering::Acquire)
                && current_len >= next_threshold && current_len > last_transcribed_len {
                let raw_audio = {
                    let buf = audio_buf.lock().unwrap();
                    buf.clone()
                };

                let audio_16k = if sample_rate != 16000 {
                    resample(&raw_audio, sample_rate, 16000)
                } else {
                    raw_audio
                };

                let audio_16k_len_secs = audio_16k.len() as f64 / 16000.0;
                mic_log(&format!("Microphone: streaming transcribe {:.1}s of audio...",
                    audio_16k_len_secs));
                let start = std::time::Instant::now();
                let text = {
                    let eng = lock_engine(&streaming_engine, "streaming");
                    eng.transcribe(&audio_16k)
                };
                let took = start.elapsed().as_secs_f64();
                mic_log(&format!("Microphone: partial result in {:.1}s: '{}'",
                    took, &text[..text.len().min(80)]));
                let audio_secs = audio_16k_len_secs;
                if took > audio_secs {
                    mic_log(&format!(
                        "Microphone: streaming {:.2}x realtime — no more live partials; transcribing once at stop",
                        audio_secs / took.max(0.001)));
                    STREAMING_TOO_SLOW.store(true, Ordering::Release);
                }

                last_partial_text = text.clone();
                let _ = result_tx.send(TranscribeResult { text, partial: true });
                last_transcribed_len = current_len;
                next_threshold = current_len + chunk_interval_samples;
            }
        }

        drop(stream);
        MIC_RECORDING.store(false, Ordering::Relaxed);
        mic_log("Microphone: recording stopped");

        // auto_final mode: the medium lane owns the final result — it has
        // already transcribed everything except the tail. Give it a GRACE
        // PERIOD; on machines where the model runs slower than realtime the
        // lane can be minutes away, and the user must not wait: deliver the
        // latest streaming text as the final instead and discard the lane's
        // result when it eventually lands. Fast machines finish the tail
        // within the grace window and never hit the fallback.
        if let Some(lane) = medium_lane {
            const GRACE_MS: u128 = 10_000;
            // Grace is measured from when the user PRESSED stop, not from
            // when this thread finally got here — an in-flight streaming
            // partial can eat tens of seconds on slow machines, and the
            // user's wait budget started at the button press.
            let pressed_at = stop_at_clone.lock().ok()
                .and_then(|g| *g)
                .unwrap_or_else(std::time::Instant::now);
            while pressed_at.elapsed().as_millis() < GRACE_MS
                && !lane_gave_up.load(Ordering::Acquire)
            {
                if lane_done.load(Ordering::Acquire) {
                    let _ = lane.join();
                    return;
                }
                std::thread::sleep(std::time::Duration::from_millis(100));
            }
            // Grace expired — discard-first ordering closes the race: the
            // lane checks the flag right before sending its final.
            lane_discard.store(true, Ordering::Release);
            if lane_done.load(Ordering::Acquire) {
                // Lane slipped in just under the wire — its final is on the
                // channel; nothing more to do.
                let _ = lane.join();
                return;
            }
            mic_log(&format!(
                "Microphone: medium lane still busy after {}s grace — delivering streaming text as final",
                GRACE_MS / 1000));
            let fallback = if STREAMING_TOO_SLOW.load(Ordering::Acquire) {
                // Live partials stopped mid-recording, so the last one is
                // stale: one pass over the whole recording instead.
                full_streaming_pass(&audio_buf, sample_rate, &streaming_engine, &no_audio_msg)
            } else if last_partial_text.trim().is_empty() {
                // Sound WAS recorded, the machine just could not transcribe
                // it in time: say so instead of "no sound captured".
                let recorded_secs = audio_buf.lock().map(|b| b.len()).unwrap_or(0) as f64
                    / sample_rate.max(1) as f64;
                if recorded_secs >= 0.5 {
                    format!("Feil: {}", TOO_SLOW)
                } else {
                    no_audio_msg
                }
            } else {
                last_partial_text
            };
            let _ = result_tx.send(TranscribeResult { text: fallback, partial: false });
            // Don't join: the lane finishes (and discards) on its own time.
            drop(lane);
            return;
        }

        // auto_final but no lane: this machine already measured the final
        // model slower than realtime (LANE_TOO_SLOW) — the streaming text
        // IS the final, delivered instantly.
        if auto_final {
            let fallback = if !last_partial_text.trim().is_empty()
                && !STREAMING_TOO_SLOW.load(Ordering::Acquire)
            {
                last_partial_text
            } else {
                // Recording shorter than the first partial threshold — one
                // quick base pass over the (tiny) buffer.
                let raw_audio = { audio_buf.lock().unwrap().clone() };
                if raw_audio.is_empty() {
                    no_audio_msg
                } else {
                    let audio_16k = if sample_rate != 16000 {
                        resample(&raw_audio, sample_rate, 16000)
                    } else {
                        raw_audio
                    };
                    let eng = lock_engine(&streaming_engine, "streaming");
                    eng.transcribe(&audio_16k)
                }
            };
            mic_log("Microphone: final model known-slow on this machine — streaming text delivered as final");
            let _ = result_tx.send(TranscribeResult { text: fallback, partial: false });
            return;
        }

        let raw_audio = {
            let buf = audio_buf.lock().unwrap();
            buf.clone()
        };

        if raw_audio.is_empty() {
            let _ = result_tx.send(TranscribeResult { text: no_audio_msg, partial: false });
            return;
        }

        mic_log(&format!("Microphone: final transcribe {:.1}s of audio",
            raw_audio.len() as f64 / sample_rate as f64));

        let audio_16k = if sample_rate != 16000 {
            resample(&raw_audio, sample_rate, 16000)
        } else {
            raw_audio
        };

        mic_log(&format!("Microphone: final transcribe {:.1}s (quick pass)...",
            audio_16k.len() as f64 / 16000.0));
        let final_start = std::time::Instant::now();
        let text = {
            // Use streaming engine for quick result — user can click "Forbedre" later
            let eng = lock_engine(&streaming_engine, "streaming");
            eng.transcribe(&audio_16k)
        };
        mic_log(&format!("STT final result in {:.1}s: '{}'", final_start.elapsed().as_secs_f64(), text));
        // Save audio for later re-transcription with final model
        if let Ok(mut buf) = SAVED_AUDIO.lock() {
            *buf = Some(audio_16k);
        }
        let _ = result_tx.send(TranscribeResult { text, partial: false });
    });

    Ok(MicHandle { stop_flag, stop_at, result_rx })
}

/// One streaming-model pass over everything recorded so far.
fn full_streaming_pass(
    audio_buf: &Arc<Mutex<Vec<f32>>>,
    sample_rate: u32,
    engine: &Arc<Mutex<Box<dyn SttEngine>>>,
    no_audio_msg: &str,
) -> String {
    let raw = { audio_buf.lock().unwrap().clone() };
    if raw.is_empty() {
        return no_audio_msg.to_string();
    }
    let audio_16k = if sample_rate != 16000 { resample(&raw, sample_rate, 16000) } else { raw };
    mic_log(&format!("Microphone: one pass over {:.1}s of audio (slow machine)", audio_16k.len() as f64 / 16000.0));
    let eng = lock_engine(engine, "streaming");
    eng.transcribe(&audio_16k)
}

/// Re-transcribe saved audio with the final (large) model.
/// Returns a channel that will receive the improved text.
pub fn improve_with_final_model(
    final_engine: Arc<Mutex<Box<dyn SttEngine>>>,
) -> Option<mpsc::Receiver<String>> {
    let audio = {
        let buf = SAVED_AUDIO.lock().ok()?;
        buf.clone()?
    };
    let (tx, rx) = mpsc::channel();
    std::thread::spawn(move || {
        mic_log(&format!("Improve: re-transcribing {:.1}s with final model...",
            audio.len() as f64 / 16000.0));
        let start = std::time::Instant::now();
        let text = {
            let eng = lock_engine(&final_engine, "final");
            eng.transcribe(&audio)
        };
        mic_log(&format!("Improve: done in {:.1}s: '{}'", start.elapsed().as_secs_f64(), text));
        let _ = tx.send(text);
    });
    Some(rx)
}

/// Log to the shared log file
/// Find the quietest 20ms-ish frame in `buf[from..to]` and return the sample
/// index at its center — used to cut whisper segments between words instead
/// of through them. Falls back to `to` when the range is degenerate.
fn find_quiet_cut(buf: &[f32], from: usize, to: usize, frame_len: usize) -> usize {
    let to = to.min(buf.len());
    if from >= to || frame_len == 0 || to - from < frame_len * 2 {
        return to;
    }
    let mut best_start = to - frame_len;
    let mut best_energy = f32::MAX;
    let mut i = from;
    while i + frame_len <= to {
        let energy: f32 = buf[i..i + frame_len].iter().map(|s| s * s).sum();
        if energy < best_energy {
            best_energy = energy;
            best_start = i;
        }
        i += frame_len;
    }
    best_start + frame_len / 2
}

fn mic_log(msg: &str) {
    if std::env::args().any(|a| a == "--editor-service") { return; }
    use std::io::Write;
    let path = std::env::temp_dir().join("spell.log");
    if let Ok(mut f) = std::fs::OpenOptions::new().create(true).append(true).open(&path) {
        let _ = writeln!(f, "[{}] {}", crate::logging::log_timestamp(), msg);
    }
}

/// Resample audio from one sample rate to another using rubato
fn resample(input: &[f32], from_rate: u32, to_rate: u32) -> Vec<f32> {
    use rubato::{SincFixedIn, SincInterpolationType, SincInterpolationParameters, WindowFunction, Resampler};

    let params = SincInterpolationParameters {
        sinc_len: 256,
        f_cutoff: 0.95,
        interpolation: SincInterpolationType::Linear,
        oversampling_factor: 256,
        window: WindowFunction::BlackmanHarris2,
    };

    let chunk_size = input.len().min(1024 * 1024);
    let mut resampler = match SincFixedIn::<f32>::new(
        to_rate as f64 / from_rate as f64,
        2.0,
        params,
        chunk_size,
        1,
    ) {
        Ok(r) => r,
        Err(e) => {
            mic_log(&format!("Resample error: {}", e));
            return input.to_vec();
        }
    };

    let waves_in = vec![input.to_vec()];
    match resampler.process(&waves_in, None) {
        Ok(waves_out) => waves_out.into_iter().next().unwrap_or_default(),
        Err(e) => {
            mic_log(&format!("Resample error: {}", e));
            input.to_vec()
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    static RECORDING_STATE_TEST_LOCK: Mutex<()> = Mutex::new(());

    #[test]
    fn hiding_recording_ui_does_not_release_active_worker_session() {
        let _test_lock = RECORDING_STATE_TEST_LOCK.lock().unwrap();
        MIC_RECORDING.store(false, Ordering::Relaxed);
        MIC_SESSION_ACTIVE.store(false, Ordering::Relaxed);

        let recording_guard = begin_recording_session().expect("first session starts");
        assert!(is_recording());

        force_stop();
        assert!(!is_recording());
        assert!(begin_recording_session().is_err());

        drop(recording_guard);
        assert!(begin_recording_session().is_ok());
    }
}
