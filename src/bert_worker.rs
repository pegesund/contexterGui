//! BERT worker thread — owns the Model exclusively, processes requests via channels.
//! Eliminates all lock contention between background completion, spelling, and grammar scoring.
//!
//! Uses existing nostos-cognio functions:
//! - score_spelling() for spelling re-ranking (batched_forward)
//! - single_forward() for completion logits
//! NEVER rewrite these functions here.

use std::collections::{HashMap, HashSet};
use std::sync::atomic::{AtomicBool, Ordering};
use std::sync::{mpsc, Arc};

use nostos_cognio::baseline::Baselines;
use nostos_cognio::complete::{complete_word, Completion};
use nostos_cognio::embeddings::EmbeddingStore;
use nostos_cognio::model::Model;
use nostos_cognio::prefix_index::PrefixIndex;
use nostos_cognio::spelling;

pub type RequestId = u64;

/// Requests sent to the BERT worker thread
pub enum BertRequest {
    /// Word completion
    Completion {
        id: RequestId,
        masked_text: String,
        prefix_lower: String,
        matches: Vec<(u32, String)>,
        mtag_candidates: Vec<String>,
        mtag_valid: HashSet<String>,
        nearby_words: HashSet<String>,
        wordfreq: Option<Arc<HashMap<String, u64>>>,
        capitalize: bool,
        cancel: Arc<AtomicBool>,
        cache_key: String,
    },

    /// Score spelling candidates using score_spelling() (batched_forward).
    /// Replaces the old SentenceScoreBatch which used a slow single_forward loop.
    ///
    /// `sentence` must be the FULL original sentence with the misspelled
    /// word still in it. The worker used to reconstruct it as
    /// `format!("{}{}", context_before, context_after)`, but that dropped
    /// the misspelled word when both context slices were trimmed and
    /// context_after ended up empty — the hybrid reranker in
    /// `score_and_rerank` then failed to locate the word position and
    /// returned `NEG_INFINITY` for every candidate (word-boundary spell
    /// check is exactly this state: context_after is "" right after the
    /// user presses space). Pass the real sentence through.
    SpellingScore {
        id: RequestId,
        context_before: String,
        context_after: String,
        candidates: Vec<String>,
        sentence: String,
    },

    /// MLM forward pass: get top token predictions at <mask> position.
    MlmForward {
        id: RequestId,
        masked_text: String,
        top_k: usize,
    },

    /// Full spelling pipeline — runs `find_candidates_pipeline` (compound
    /// walker + prefix/wordfreq/user-dict/inflected sources + ortho score +
    /// dict-filter), then grammar-batch filter, then `score_and_rerank`
    /// (BERT boundary + sentence-level hybrid). Sends back the same
    /// `SpellingScore` response shape.
    ///
    /// Why this exists: `poll_grammar_responses` on the main thread used
    /// to call `find_spelling_suggestions` for every unknown word in a
    /// grammar response, which blocked the UI for hundreds of ms (mostly
    /// in the synchronous `actor.check_sentences_batch` call). The worker
    /// thread can run the same work without freezing rendering.
    ///
    /// `doc_word_counts` and `user_dict_words` are snapshots so the worker
    /// doesn't need to share mutable state with the main thread.
    SpellingFull {
        id: RequestId,
        word: String,
        sentence: String,
        doc_word_counts: HashMap<String, u16>,
        user_dict_words: Vec<String>,
    },

    /// Full word completion via complete_word() — the original working pipeline.
    CompleteWord {
        id: RequestId,
        context: String,
        prefix: String,
        capitalize: bool,
        top_n: usize,
        max_steps: usize,
        cache_key: String,
        masked_text: String,
        cancel: Arc<AtomicBool>,
        sentence: String,
    },
}

fn is_background_completion(request: &BertRequest) -> bool {
    matches!(
        request,
        BertRequest::Completion { .. } | BertRequest::CompleteWord { .. }
    )
}

fn is_unknown_word_spelling(request: &BertRequest) -> bool {
    matches!(request, BertRequest::SpellingFull { .. })
}

/// Spelling and other explicit analysis requests must not wait behind stale
/// autocomplete work. Unknown-word ranking runs before known-word variant
/// checks so a pasted paragraph shows real typos first. An already-running
/// inference is allowed to finish.
fn pop_next_request(pending: &mut std::collections::VecDeque<BertRequest>) -> Option<BertRequest> {
    if let Some(index) = pending.iter().position(is_unknown_word_spelling) {
        return pending.remove(index);
    }
    let priority_index = pending
        .iter()
        .position(|request| !is_background_completion(request));
    priority_index.and_then(|index| pending.remove(index)).or_else(|| pending.pop_front())
}

/// Preserve all analysis work, but retain only the newest queued completion of
/// each background type. This matches the existing same-type replacement rule
/// in `worker_loop` and prevents an interleaved stream of spelling requests
/// from letting stale autocomplete requests accumulate in `pending`.
fn push_pending_request(
    pending: &mut std::collections::VecDeque<BertRequest>,
    request: BertRequest,
) {
    match &request {
        BertRequest::Completion { .. } => {
            pending.retain(|queued| !matches!(queued, BertRequest::Completion { .. }));
        }
        BertRequest::CompleteWord { .. } => {
            pending.retain(|queued| !matches!(queued, BertRequest::CompleteWord { .. }));
        }
        BertRequest::SpellingScore { .. }
        | BertRequest::MlmForward { .. }
        | BertRequest::SpellingFull { .. } => {}
    }
    pending.push_back(request);
}

/// Responses from the BERT worker thread
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub enum CompletionStage {
    Preview,
    Final,
}

#[derive(Clone, Copy, Debug, Default)]
pub struct CompletionTimings {
    pub left_ms: u128,
    pub right_ms: u128,
    pub dict_ms: u128,
    pub grammar_ms: u128,
    pub total_ms: u128,
}

pub enum BertResponse {
    Completion {
        id: RequestId,
        cache_key: String,
        left: Vec<Completion>,
        right: Vec<Completion>,
        stage: CompletionStage,
        timings: CompletionTimings,
    },

    /// Spelling scores — scored_candidates sorted best-first
    SpellingScore {
        id: RequestId,
        scored_candidates: Vec<(String, f32)>,
    },

    MlmForward {
        id: RequestId,
        /// (decoded_token_clean, logit_score)
        predictions: Vec<(String, f32)>,
    },
}

/// Handle for communicating with the BERT worker thread
pub struct BertWorkerHandle {
    sender: mpsc::Sender<BertRequest>,
    receiver: mpsc::Receiver<BertResponse>,
    next_id: u64,
}

impl BertWorkerHandle {
    /// Send a request, returns the request ID for matching the response
    pub fn send(&mut self, make_request: impl FnOnce(RequestId) -> BertRequest) -> RequestId {
        let id = self.next_id;
        self.next_id += 1;
        let _ = self.sender.send(make_request(id));
        id
    }

    /// Non-blocking poll for responses
    pub fn try_recv(&self) -> Option<BertResponse> {
        self.receiver.try_recv().ok()
    }
}

/// Spawn the BERT worker thread. Takes ownership of the Model.
/// `repaint_ctx` is used to wake up the GUI when results are ready.
pub fn spawn_bert_worker(
    model: Model,
    repaint_ctx: egui::Context,
    build_bpe: fn(&mut Model, &str, &str, &[(u32, String)], &[f32], Option<&HashMap<String, u64>>, &HashSet<String>, &HashSet<String>, bool, &AtomicBool) -> Vec<Completion>,
    build_mtag: fn(&mut Model, &str, &[String], &[f32], bool, &AtomicBool) -> Vec<Completion>,
    build_right: fn(&Model, &[f32], Option<&HashMap<String, u64>>, &HashSet<String>, &HashSet<String>, Option<&nostos_cognio::baseline::Baselines>, Option<&mtag::Analyzer>) -> Vec<Completion>,
    prefix_index: Arc<PrefixIndex>,
    baselines: Option<Arc<Baselines>>,
    wordfreq_shared: Option<Arc<HashMap<String, u64>>>,
    embedding_store: Option<Arc<EmbeddingStore>>,
    analyzer: Option<Arc<mtag::Analyzer>>,
    grammar_sender: Option<mpsc::Sender<crate::grammar_actor::ActorMessage>>,
    // SpellingFull request needs the compound FST and the active language
    // trait object to drive `find_candidates_pipeline`. Optional so callers
    // that haven't loaded the compound FST yet still get a working worker
    // (SpellingFull just produces an empty result in that case).
    compound_fst: Option<Arc<fst::raw::Fst<Vec<u8>>>>,
    language: Arc<dyn language::LanguageBundle>,
) -> BertWorkerHandle {
    let (req_tx, req_rx) = mpsc::channel::<BertRequest>();
    let (resp_tx, resp_rx) = mpsc::channel::<BertResponse>();

    std::thread::Builder::new()
        .name("bert-worker".to_string())
        .spawn(move || {
            worker_loop(model, repaint_ctx, req_rx, resp_tx, build_bpe, build_mtag, build_right,
                prefix_index, baselines, wordfreq_shared, embedding_store, analyzer, grammar_sender,
                compound_fst, language);
        })
        .expect("Failed to spawn BERT worker thread");

    BertWorkerHandle {
        sender: req_tx,
        receiver: resp_rx,
        next_id: 1,
    }
}

fn worker_loop(
    mut model: Model,
    repaint_ctx: egui::Context,
    rx: mpsc::Receiver<BertRequest>,
    tx: mpsc::Sender<BertResponse>,
    build_bpe: fn(&mut Model, &str, &str, &[(u32, String)], &[f32], Option<&HashMap<String, u64>>, &HashSet<String>, &HashSet<String>, bool, &AtomicBool) -> Vec<Completion>,
    build_mtag: fn(&mut Model, &str, &[String], &[f32], bool, &AtomicBool) -> Vec<Completion>,
    build_right: fn(&Model, &[f32], Option<&HashMap<String, u64>>, &HashSet<String>, &HashSet<String>, Option<&nostos_cognio::baseline::Baselines>, Option<&mtag::Analyzer>) -> Vec<Completion>,
    prefix_index: Arc<PrefixIndex>,
    baselines: Option<Arc<Baselines>>,
    wordfreq_shared: Option<Arc<HashMap<String, u64>>>,
    embedding_store: Option<Arc<EmbeddingStore>>,
    analyzer: Option<Arc<mtag::Analyzer>>,
    grammar_sender: Option<mpsc::Sender<crate::grammar_actor::ActorMessage>>,
    compound_fst: Option<Arc<fst::raw::Fst<Vec<u8>>>>,
    language: Arc<dyn language::LanguageBundle>,
) {
    use std::ops::Deref;
    let mask_tok = model.mask_token_str();
    // Local pending queue for different-type requests that come in while
    // we're draining stale completions. The old code dropped them on the
    // floor — see the TODO from 2026-04 — which silently lost every
    // SpellingFull request that arrived between two CompleteWord requests.
    let mut pending: std::collections::VecDeque<BertRequest> = std::collections::VecDeque::new();
    loop {
        let req = if let Some(r) = pop_next_request(&mut pending) {
            r
        } else {
            match rx.recv() {
                Ok(r) => r,
                Err(_) => break,
            }
        };
        // Drain stale completion requests: if newer CompleteWord/Completion
        // of the SAME type is queued, replace the current one. Different-type
        // requests (SpellingFull, SpellingScore, MlmForward) go on the local
        // pending queue and run after the current one — never dropped.
        let req = {
            let mut current = req;
            loop {
                match rx.try_recv() {
                    Ok(newer) => {
                        let same_type = matches!(
                            (&current, &newer),
                            (BertRequest::CompleteWord { .. }, BertRequest::CompleteWord { .. })
                            | (BertRequest::Completion { .. }, BertRequest::Completion { .. })
                        );
                        if same_type {
                            current = newer; // Skip older, keep newer
                        } else {
                            push_pending_request(&mut pending, newer);
                        }
                    }
                    Err(_) => break, // Queue empty
                }
            }
            current
        };
        // A variant check or completion can be dequeued first. If an unknown-word
        // spelling request arrived in the same burst, rank that typo first.
        let req = if !is_unknown_word_spelling(&req)
            && pending.iter().any(is_unknown_word_spelling)
        {
            push_pending_request(&mut pending, req);
            pop_next_request(&mut pending).expect("unknown-word spelling request just queued")
        } else {
            req
        };

        match req {
            BertRequest::Completion {
                id, masked_text, prefix_lower, matches, mtag_candidates,
                mtag_valid, nearby_words, wordfreq, capitalize, cancel, cache_key,
            } => {
                debug_log!("OLD Completion: prefix='{}' matches={}", prefix_lower, matches.len());
                if cancel.load(Ordering::Acquire) { continue; }

                let logits = match model.single_forward(&masked_text) {
                    Ok((l, _)) => l,
                    Err(_) => continue,
                };
                if cancel.load(Ordering::Acquire) { continue; }

                let left = if matches.is_empty() && !prefix_lower.is_empty() {
                    build_mtag(&mut model, &masked_text, &mtag_candidates, &logits, capitalize, &cancel)
                } else if !prefix_lower.is_empty() {
                    build_bpe(&mut model, &masked_text, &prefix_lower, &matches, &logits, wordfreq.as_deref(), &nearby_words, &mtag_valid, capitalize, &cancel)
                } else {
                    vec![]
                };

                if cancel.load(Ordering::Acquire) { continue; }

                let left_words: HashSet<String> = left.iter().map(|c| c.word.to_lowercase()).collect();
                let right = build_right(&model, &logits, wordfreq.as_deref(), &nearby_words, &left_words, baselines.as_deref(), analyzer.as_deref());

                let _ = tx.send(BertResponse::Completion {
                    id,
                    cache_key,
                    left,
                    right,
                    stage: CompletionStage::Final,
                    timings: CompletionTimings::default(),
                });
                repaint_ctx.request_repaint();
            }

            BertRequest::SpellingScore { id, context_before, context_after, candidates, sentence } => {
                // Build ortho-scored candidates for the shared scorer
                let ortho_candidates: Vec<(String, f32)> = candidates.iter()
                    .map(|c| (c.clone(), 0.5))
                    .collect();
                // No grammar call here — grammar runs on the grammar actor in
                // parallel, dispatched by main thread after this response lands.
                // See `feedback_*` memory: BERT worker must never block on SWI.
                let scored = crate::spelling_scorer::bert_score_only(
                    &mut model, &ortho_candidates,
                    &context_before, &context_after, &sentence,
                );
                let _ = tx.send(BertResponse::SpellingScore { id, scored_candidates: scored });
                repaint_ctx.request_repaint();
            }

            BertRequest::MlmForward { id, masked_text, top_k } => {
                let predictions = mlm_forward_impl(&mut model, &masked_text, top_k);
                let _ = tx.send(BertResponse::MlmForward { id, predictions });
                repaint_ctx.request_repaint();
            }

            BertRequest::SpellingFull { id, word, sentence, doc_word_counts, user_dict_words } => {
                let started_at = std::time::Instant::now();
                // Full pipeline on the worker thread — replaces the main
                // thread's `find_spelling_suggestions`. NO grammar call —
                // grammar batch is dispatched async by main thread after
                // this response lands (see `feedback_*` memory).
                let analyzer_ref = match analyzer.as_deref() {
                    Some(a) => a,
                    None => {
                        let _ = tx.send(BertResponse::SpellingScore { id, scored_candidates: Vec::new() });
                        repaint_ctx.request_repaint();
                        continue;
                    }
                };
                let compound_fst_ref = compound_fst.as_deref();
                let candidates_started = std::time::Instant::now();
                let ortho_candidates = crate::spelling_scorer::find_candidates_pipeline(
                    analyzer_ref,
                    compound_fst_ref,
                    wordfreq_shared.as_deref(),
                    &user_dict_words,
                    &doc_word_counts,
                    &word,
                    &sentence,
                    &*language,
                );
                let candidates_ms = candidates_started.elapsed().as_millis();
                let word_lower = word.to_lowercase();
                let sentence_lower = sentence.to_lowercase();
                let (context_before, context_after) = if let Some(pos) = sentence_lower.find(&word_lower) {
                    (sentence_lower[..pos].trim_end().to_string(),
                     sentence_lower[pos + word_lower.len()..].trim_start().to_string())
                } else {
                    (sentence_lower.clone(), String::new())
                };
                let (context_after, rerank_sentence) = if context_after.trim().is_empty() {
                    (".".to_string(), format!("{}.", sentence))
                } else {
                    (context_after, sentence.clone())
                };
                let score_started = std::time::Instant::now();
                let scored = crate::spelling_scorer::bert_score_only(
                    &mut model, &ortho_candidates,
                    &context_before, &context_after, &rerank_sentence,
                );
                let score_ms = score_started.elapsed().as_millis();
                let elapsed_ms = started_at.elapsed().as_millis();
                if crate::logging::debug_logging_enabled() && elapsed_ms >= 150 {
                    debug_log!(
                        "BERT perf: spelling worker id={} word='{}' worker_ms={} candidates_ms={} score_ms={} candidates={} queued_after={}",
                        id,
                        word,
                        elapsed_ms,
                        candidates_ms,
                        score_ms,
                        scored.len(),
                        pending.len()
                    );
                }
                let _ = tx.send(BertResponse::SpellingScore { id, scored_candidates: scored });
                repaint_ctx.request_repaint();
            }

            BertRequest::CompleteWord { id, context, prefix, capitalize: _cap, top_n, max_steps, cache_key, masked_text, cancel, sentence } => {
                let total_start = std::time::Instant::now();
                // For right column: extract context before <mask> from masked_text
                // "Om våren liker jeg <mask> best." → "Om våren liker jeg"
                // This puts BERT's <mask> at the CURRENT WORD, not at end of sentence
                let right_context = masked_text.split(&mask_tok).next()
                    .unwrap_or(&context).trim_end().to_string();
                if cancel.load(Ordering::Acquire) { continue; }
                debug_log!("CompleteWord: ctx='{}' prefix='{}' wf={} analyzer={} pi={} top_n={} max_steps={}",
                    &context, prefix,
                    wordfreq_shared.is_some(), analyzer.is_some(), prefix_index.len(), top_n, max_steps);
                let pi = &*prefix_index;
                let fallback_fn: Option<Box<dyn Fn(&str) -> bool>> = analyzer.as_ref().map(|a| {
                    let a = Arc::clone(a);
                    Box::new(move |w: &str| a.has_word(w)) as Box<dyn Fn(&str) -> bool>
                });
                let fallback_ref: Option<&dyn Fn(&str) -> bool> = fallback_fn.as_ref().map(|b| b.as_ref());
                let prefix_fn: Option<Box<dyn Fn(&str, usize) -> Vec<String>>> = analyzer.as_ref().map(|a| {
                    let a = Arc::clone(a);
                    Box::new(move |p: &str, limit: usize| a.prefix_lookup(p, limit)) as Box<dyn Fn(&str, usize) -> Vec<String>>
                });
                let prefix_ref: Option<&dyn Fn(&str, usize) -> Vec<String>> = prefix_fn.as_ref().map(|b| b.as_ref());

                let t_cw = std::time::Instant::now();

                // When prefix is empty, only do ONE call (right column / open predictions).
                // No point running left+right both with prefix=''.
                // Right column: use full masked sentence with single_forward
                // to predict alternatives for the CURRENT word position.
                // "Fotball er en <mask> idrett." → predicts "spennende, morsom, interessant"
                let right_from_mask = |model: &mut Model, masked: &str, left_words: &HashSet<String>, use_pmi: bool| -> Vec<Completion> {
                    let logits = match model.single_forward(masked) {
                        Ok((l, _)) => l,
                        Err(_) => return vec![],
                    };
                    // PMI: only for mid-sentence (fill-in-the-blank), not next-word prediction
                    let scored_logits: Vec<f32> = if use_pmi {
                        if let Some(bl) = baselines.as_deref() {
                            logits.iter().enumerate().map(|(i, &raw)| {
                                let base = if i < bl.sentence.len() { bl.sentence[i] } else { 0.0 };
                                raw + 0.7 * (raw - base)
                            }).collect()
                        } else {
                            logits
                        }
                    } else {
                        logits
                    };
                    let mut scored: Vec<(String, f32)> = model.id_to_token.iter()
                        .enumerate()
                        .filter(|(_, tok)| tok.starts_with('\u{0120}'))  // word-initial tokens
                        .filter_map(|(i, _)| {
                            let w = model.tokenizer.decode(&[i as u32], false)
                                .unwrap_or_default().trim().to_lowercase();
                            if w.len() < 2 || left_words.contains(&w) { return None; }
                            // Must be in analyzer (Norwegian words only)
                            let in_dict = analyzer.as_ref().map_or(true, |a| a.has_word(&w));
                            if !in_dict { return None; }
                            Some((w, scored_logits[i]))
                        })
                        .collect();
                    scored.sort_by(|a, b| b.1.partial_cmp(&a.1).unwrap_or(std::cmp::Ordering::Equal));
                    scored.into_iter().take(10)
                        .map(|(w, s)| Completion { word: w, score: s, elapsed_ms: 0.0 })
                        .collect()
                };

                let (left_raw, right_raw, left_ms, right_ms) = if prefix.is_empty() {
                    // Empty prefix: use complete_word with empty prefix for next-word prediction
                    let right_start = std::time::Instant::now();
                    let right = match complete_word(
                        &mut model, &context, "", pi,
                        baselines.as_deref(), wordfreq_shared.as_deref(),
                        fallback_ref, prefix_ref, embedding_store.as_deref(),
                        1.0, 10.0, 15, 0,
                    ) {
                        Ok(r) => r,
                        Err(_) => vec![],
                    };
                    (vec![], right, 0, right_start.elapsed().as_millis())
                } else {
                    let left_start = std::time::Instant::now();
                    let left = match complete_word(
                        &mut model, &context, &prefix, pi,
                        baselines.as_deref(), wordfreq_shared.as_deref(),
                        fallback_ref, prefix_ref, embedding_store.as_deref(),
                        1.0, 10.0, top_n, max_steps,
                    ) {
                        Ok(l) => l,
                        Err(_) => vec![],
                    };
                    let left_ms = left_start.elapsed().as_millis();
                    debug_log!("complete_word(prefix='{}', top_n={}, max_steps={}) -> {} results in {:?}",
                        prefix, top_n, max_steps, left.len(), t_cw.elapsed());
                    let preview_left: Vec<Completion> = if let Some(ref a) = analyzer {
                        left.iter()
                            .filter(|c| a.has_word(&c.word.to_lowercase()))
                            .take(5)
                            .cloned()
                            .collect()
                    } else {
                        left.iter().take(5).cloned().collect()
                    };
                    if !preview_left.is_empty() && !cancel.load(Ordering::Acquire) {
                        let preview_total = total_start.elapsed().as_millis();
                        debug_log!("CompleteWord preview: prefix='{}' left={} left_ms={} total_ms={}",
                            prefix, preview_left.len(), left_ms, preview_total);
                        let _ = tx.send(BertResponse::Completion {
                            id,
                            cache_key: cache_key.clone(),
                            left: preview_left,
                            right: vec![],
                            stage: CompletionStage::Preview,
                            timings: CompletionTimings {
                                left_ms,
                                right_ms: 0,
                                dict_ms: 0,
                                grammar_ms: 0,
                                total_ms: preview_total,
                            },
                        });
                        repaint_ctx.request_repaint();
                    }
                    let left_words: HashSet<String> = left.iter().map(|c| c.word.to_lowercase()).collect();
                    // Use full-mask approach only when there's right context (mid-sentence).
                    // End-of-sentence: fall back to complete_word (normal completer).
                    let has_right_context = masked_text.split(&mask_tok).nth(1)
                        .map_or(false, |after| after.trim().trim_matches('.').trim().len() > 0);
                    let right_start = std::time::Instant::now();
                    let right = if has_right_context {
                        right_from_mask(&mut model, &masked_text, &left_words, true)
                    } else {
                        match complete_word(
                            &mut model, &right_context, "", pi,
                            baselines.as_deref(), wordfreq_shared.as_deref(),
                            fallback_ref, prefix_ref, embedding_store.as_deref(),
                            1.0, 10.0, 15, 0,
                        ) {
                            Ok(r) => r.into_iter().filter(|c| !left_words.contains(&c.word.to_lowercase())).collect(),
                            Err(_) => vec![],
                        }
                    };
                    let right_ms = right_start.elapsed().as_millis();
                    debug_log!("complete_word(prefix='', right) -> {} results in {:?}",
                        right.len(), t_cw.elapsed());
                    (left, right, left_ms, right_ms)
                };

                match Ok::<_, anyhow::Error>((left_raw, right_raw)) {
                    Ok((left, right)) => {
                        // Dictionary filter
                        let dict_start = std::time::Instant::now();
                        let (left_dict, right_dict) = if let Some(ref a) = analyzer {
                            let lf: Vec<Completion> = left.into_iter().filter(|c| a.has_word(&c.word.to_lowercase())).collect();
                            let rf: Vec<Completion> = right.into_iter().filter(|c| a.has_word(&c.word.to_lowercase())).collect();
                            (lf, rf)
                        } else {
                            (left, right)
                        };
                        let dict_ms = dict_start.elapsed().as_millis();

                        // Grammar filter — but skip if already cancelled (user typed more)
                        let grammar_start = std::time::Instant::now();
                        let (left_filtered, right_filtered) = if !cancel.load(Ordering::Acquire) {
                            if let Some(ref gs) = grammar_sender {
                                let filter_batch = |candidates: Vec<Completion>, ctx: &str| -> Vec<Completion> {
                                    if candidates.is_empty() { return candidates; }
                                    let last_start = ctx.rfind(|c: char| ".!?".contains(c))
                                        .map(|i| i + 1).unwrap_or(0);
                                    let fragment = ctx[last_start..].trim();
                                    let sentences: Vec<String> = candidates.iter()
                                        .map(|c| format!("{} {}.", fragment, c.word))
                                        .collect();
                                    let results = crate::grammar_actor::grammar_batch_via_sender(gs, &sentences);
                                    candidates.into_iter().zip(results.iter())
                                        .filter(|(_, errs)| errs.is_empty())
                                        .map(|(c, _)| c)
                                        .take(5)
                                        .collect()
                                };
                                let lf = filter_batch(left_dict, &context);
                                let rf = filter_batch(right_dict, &context);
                                (lf, rf)
                            } else {
                                (left_dict.into_iter().take(5).collect(), right_dict.into_iter().take(5).collect())
                            }
                        } else {
                            // Cancelled — skip grammar filter, will be discarded anyway
                            (vec![], vec![])
                        };
                        let grammar_ms = grammar_start.elapsed().as_millis();
                        let total_ms = total_start.elapsed().as_millis();
                        debug_log!("CompleteWord final: prefix='{}' left={} right={} left_ms={} right_ms={} dict_ms={} grammar_ms={} total_ms={}",
                            prefix, left_filtered.len(), right_filtered.len(), left_ms, right_ms, dict_ms, grammar_ms, total_ms);

                        // Skip sending if cancelled (newer request arrived)
                        if !cancel.load(Ordering::Acquire) {
                            let _ = tx.send(BertResponse::Completion {
                                id,
                                cache_key,
                                left: left_filtered,
                                right: right_filtered,
                                stage: CompletionStage::Final,
                                timings: CompletionTimings {
                                    left_ms,
                                    right_ms,
                                    dict_ms,
                                    grammar_ms,
                                    total_ms,
                                },
                            });
                        }
                        repaint_ctx.request_repaint();
                    }
                    Err(e) => {
                        eprintln!("complete_word error: {}", e);
                        let _ = tx.send(BertResponse::Completion {
                            id,
                            cache_key,
                            left: vec![],
                            right: vec![],
                            stage: CompletionStage::Final,
                            timings: CompletionTimings::default(),
                        });
                        repaint_ctx.request_repaint();
                    }
                }
            }
        }
    }
}

/// MLM forward pass: get top-k token predictions at <mask> position.
fn mlm_forward_impl(model: &mut Model, masked_text: &str, top_k: usize) -> Vec<(String, f32)> {
    let logits = match model.single_forward(masked_text) {
        Ok((l, _)) => l,
        Err(_) => return Vec::new(),
    };

    let mut logit_indexed: Vec<(usize, f32)> = logits.iter().enumerate()
        .filter(|&(_, v)| *v > 0.0)
        .map(|(i, &v)| (i, v))
        .collect();
    logit_indexed.sort_by(|a, b| b.1.partial_cmp(&a.1).unwrap_or(std::cmp::Ordering::Equal));

    let mut predictions = Vec::new();
    for (tid, score) in logit_indexed.iter().take(top_k) {
        if let Some(token) = model.tokenizer.id_to_token(*tid as u32) {
            let clean = token.replace("Ġ", "").to_lowercase();
            if clean.len() >= 2 && !clean.contains('<') && !clean.contains('[') {
                predictions.push((clean, *score));
            }
        }
    }
    predictions
}

/// Full sentence scoring: mask each word, sum BERT's prediction logits.
/// More accurate than boundary scoring but ~200ms per sentence.
fn sentence_score(model: &mut Model, sentence: &str, mask_token: &str) -> f32 {
    let words: Vec<&str> = sentence.split_whitespace().collect();
    if words.is_empty() { return f32::NEG_INFINITY; }
    let mut total: f32 = 0.0;
    for i in 0..words.len() {
        let masked: String = words.iter().enumerate()
            .map(|(j, w)| if j == i { mask_token } else { *w })
            .collect::<Vec<_>>().join(" ");
        if let Ok((logits, _)) = model.single_forward(&masked) {
            let word_clean = words[i].trim_matches(|c: char| c.is_ascii_punctuation());
            let token_with_g = format!("Ġ{}", word_clean.to_lowercase());
            let tid = model.tokenizer.token_to_id(&token_with_g)
                .or_else(|| model.tokenizer.token_to_id(&word_clean.to_lowercase()));
            if let Some(id) = tid {
                total += logits[id as usize];
            }
        }
    }
    total / words.len() as f32
}

#[cfg(test)]
mod tests {
    use super::*;

    fn completion(id: RequestId) -> BertRequest {
        BertRequest::CompleteWord {
            id,
            context: String::new(),
            prefix: String::new(),
            capitalize: false,
            top_n: 1,
            max_steps: 1,
            cache_key: String::new(),
            masked_text: String::new(),
            cancel: Arc::new(AtomicBool::new(false)),
            sentence: String::new(),
        }
    }

    fn spelling(id: RequestId) -> BertRequest {
        BertRequest::SpellingFull {
            id,
            word: "nott".to_string(),
            sentence: "This is nott.".to_string(),
            doc_word_counts: HashMap::new(),
            user_dict_words: Vec::new(),
        }
    }

    fn variant_check(id: RequestId) -> BertRequest {
        BertRequest::SpellingScore {
            id,
            context_before: "This is".to_string(),
            context_after: ".".to_string(),
            candidates: vec!["nott".to_string(), "not".to_string()],
            sentence: "This is nott.".to_string(),
        }
    }

    #[test]
    fn pending_spelling_runs_before_queued_completion() {
        let mut pending = std::collections::VecDeque::from([
            completion(1),
            spelling(2),
            completion(3),
        ]);

        assert!(matches!(pop_next_request(&mut pending), Some(BertRequest::SpellingFull { id: 2, .. })));
        assert!(matches!(pop_next_request(&mut pending), Some(BertRequest::CompleteWord { id: 1, .. })));
        assert!(matches!(pop_next_request(&mut pending), Some(BertRequest::CompleteWord { id: 3, .. })));
    }

    #[test]
    fn unknown_word_spelling_runs_before_known_word_variant_checks() {
        let mut pending = std::collections::VecDeque::from([
            variant_check(1),
            spelling(2),
            variant_check(3),
        ]);

        assert!(matches!(pop_next_request(&mut pending), Some(BertRequest::SpellingFull { id: 2, .. })));
        assert!(matches!(pop_next_request(&mut pending), Some(BertRequest::SpellingScore { id: 1, .. })));
        assert!(matches!(pop_next_request(&mut pending), Some(BertRequest::SpellingScore { id: 3, .. })));
    }

    #[test]
    fn interleaved_completions_keep_only_the_newest_of_each_type() {
        let mut pending = std::collections::VecDeque::new();
        push_pending_request(&mut pending, completion(1));
        push_pending_request(&mut pending, spelling(2));
        push_pending_request(&mut pending, completion(3));
        push_pending_request(&mut pending, spelling(4));

        assert_eq!(pending.len(), 3);
        assert!(matches!(pending.pop_front(), Some(BertRequest::SpellingFull { id: 2, .. })));
        assert!(matches!(pending.pop_front(), Some(BertRequest::CompleteWord { id: 3, .. })));
        assert!(matches!(pending.pop_front(), Some(BertRequest::SpellingFull { id: 4, .. })));
    }
}
