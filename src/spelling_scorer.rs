//! Shared spelling suggestion pipeline.
//!
//! There is **one** candidate-generation function: `find_candidates_pipeline`.
//! Both `main.rs::find_spelling_suggestions` (the GUI path) and
//! `test_spelling.rs` (the regression test) MUST call this function. Test
//! coverage that bypasses it is a lie — if the GUI runs different code than
//! the test, "X/Y passed" tells you nothing about user-visible behaviour.
//! See `feedback_spelling_pipeline_duplicated.md` for the incident this
//! arrangement was created to prevent.
//!
//! Language dispatch for fuzzy matching lives inside this function:
//!   - `lang.uses_compound_lookup() == true` (Bokmål, Nynorsk): the compound
//!     walker is the ONLY source of fuzzy-distance candidates. It handles
//!     single-word matches AND multi-part decompositions with Damerau
//!     transposition and UTF-8 vowel swaps. We do NOT also call
//!     `analyzer.fuzzy_lookup` — that loses transposition and dyslexic
//!     vowel-swap handling.
//!   - `lang.uses_compound_lookup() == false` (English, future others):
//!     `analyzer.fuzzy_lookup` is the only fuzzy source. We do NOT call
//!     the compound walker — those languages don't form productive
//!     compounds and the walker would just generate junk.
//!
//! Phase 1: `find_candidates_pipeline` — candidate generation + ortho scoring + dict filter
//! Phase 2: `score_and_rerank` — BERT boundary scoring + grammar correction + hybrid sentence re-ranking

use std::collections::{HashMap, HashSet};
use nostos_cognio::grammar::types::GrammarError;
use nostos_cognio::model::Model;
use nostos_cognio::spelling;

/// Levenshtein edit distance between two strings.
pub fn levenshtein_distance(a: &str, b: &str) -> u32 {
    let (a, b): (Vec<char>, Vec<char>) = (a.chars().collect(), b.chars().collect());
    let (m, n) = (a.len(), b.len());
    let mut d = vec![vec![0u32; n + 1]; m + 1];
    for i in 0..=m { d[i][0] = i as u32; }
    for j in 0..=n { d[0][j] = j as u32; }
    for i in 1..=m {
        for j in 1..=n {
            let cost = if a[i - 1] == b[j - 1] { 0 } else { 1 };
            d[i][j] = (d[i - 1][j] + 1).min(d[i][j - 1] + 1).min(d[i - 1][j - 1] + cost);
        }
    }
    d[m][n]
}

fn common_prefix_len(a: &str, b: &str) -> usize {
    a.chars()
        .zip(b.chars())
        .take_while(|(left, right)| left == right)
        .count()
}

fn is_repeated_char_repair(word_lower: &str, candidate_lower: &str) -> bool {
    let word_chars: Vec<char> = word_lower.chars().collect();
    let candidate_chars: Vec<char> = candidate_lower.chars().collect();
    if word_chars.len() != candidate_chars.len() + 1 {
        return false;
    }

    for idx in 1..word_chars.len() {
        if word_chars[idx] != word_chars[idx - 1] || !word_chars[idx].is_alphabetic() {
            continue;
        }
        let mut repaired = word_chars.clone();
        repaired.remove(idx);
        if repaired == candidate_chars {
            return true;
        }
    }

    false
}

fn promote_short_repeated_char_anchor(
    word_lower: &str,
    ranked: &mut Vec<(String, f32)>,
    ortho_map: &HashMap<String, f32>,
    best_ortho: f32,
    best_dist: u32,
) {
    let anchor = ranked
        .iter()
        .enumerate()
        .take(10)
        .filter_map(|(idx, (candidate, _))| {
            if idx == 0 {
                return None;
            }
            let candidate_lower = candidate.to_lowercase();
            if !is_repeated_char_repair(word_lower, &candidate_lower) {
                return None;
            }
            let ortho = ortho_map.get(candidate.as_str()).copied().unwrap_or(0.0);
            let dist = levenshtein_distance(word_lower, &candidate_lower);
            if dist > best_dist || ortho < 0.82 || ortho < best_ortho * 1.10 {
                return None;
            }
            Some((idx, ortho))
        })
        .max_by(|left, right| {
            left.1
                .partial_cmp(&right.1)
                .unwrap_or(std::cmp::Ordering::Equal)
        });

    if let Some((anchor_idx, _)) = anchor {
        let anchor = ranked.remove(anchor_idx);
        ranked.insert(0, anchor);
    }
}

fn is_short_prefix_completion(word_lower: &str, candidate_lower: &str) -> bool {
    candidate_lower.starts_with(word_lower)
        && candidate_lower.chars().count() == word_lower.chars().count() + 1
        && levenshtein_distance(word_lower, candidate_lower) == 1
}

fn promote_short_prefix_completion_anchor(
    word_lower: &str,
    ranked: &mut Vec<(String, f32)>,
    ortho_map: &HashMap<String, f32>,
    best_ortho: f32,
    best_dist: u32,
) {
    let anchor = ranked
        .iter()
        .enumerate()
        .take(10)
        .filter_map(|(idx, (candidate, _))| {
            if idx == 0 {
                return None;
            }
            let candidate_lower = candidate.to_lowercase();
            if !is_short_prefix_completion(word_lower, &candidate_lower) {
                return None;
            }
            let ortho = ortho_map.get(candidate.as_str()).copied().unwrap_or(0.0);
            let dist = levenshtein_distance(word_lower, &candidate_lower);
            if dist >= best_dist || ortho < 0.82 || ortho < best_ortho * 1.10 {
                return None;
            }
            Some((idx, ortho))
        })
        .max_by(|left, right| left.1.partial_cmp(&right.1).unwrap_or(std::cmp::Ordering::Equal));

    if let Some((anchor_idx, _)) = anchor {
        let anchor = ranked.remove(anchor_idx);
        ranked.insert(0, anchor);
    }
}

fn promote_orthographic_anchor(
    word_lower: &str,
    ranked: &mut Vec<(String, f32)>,
    ortho_map: &HashMap<String, f32>,
) {
    if ranked.len() < 2 {
        return;
    }

    let best_lower = ranked[0].0.to_lowercase();
    let best_prefix = common_prefix_len(word_lower, &best_lower);
    let best_dist = levenshtein_distance(word_lower, &best_lower);
    let best_ortho = ortho_map
        .get(ranked[0].0.as_str())
        .copied()
        .unwrap_or(0.0);

    if word_lower.chars().count() < 8 {
        promote_short_prefix_completion_anchor(word_lower, ranked, ortho_map, best_ortho, best_dist);
        promote_short_repeated_char_anchor(word_lower, ranked, ortho_map, best_ortho, best_dist);
        return;
    }

    let anchor = ranked
        .iter()
        .enumerate()
        .take(10)
        .filter_map(|(idx, (candidate, _))| {
            let candidate_lower = candidate.to_lowercase();
            let prefix = common_prefix_len(word_lower, &candidate_lower);
            if prefix < 4 {
                return None;
            }
            let ortho = ortho_map.get(candidate.as_str()).copied().unwrap_or(0.0);
            let dist = levenshtein_distance(word_lower, &candidate_lower);
            Some((idx, prefix, ortho, dist))
        })
        .max_by(|left, right| {
            left.2
                .partial_cmp(&right.2)
                .unwrap_or(std::cmp::Ordering::Equal)
                .then_with(|| left.1.cmp(&right.1))
                .then_with(|| right.3.cmp(&left.3))
        });

    let Some((anchor_idx, _prefix, anchor_ortho, anchor_dist)) = anchor else {
        return;
    };
    if anchor_idx == 0 {
        return;
    }

    let weak_best_shape = best_prefix < 4
        && anchor_ortho >= 0.55
        && anchor_ortho >= best_ortho * 1.30;
    let much_closer_shape = anchor_ortho >= 0.82
        && anchor_dist.saturating_add(1) <= best_dist
        && anchor_ortho >= best_ortho * 1.15;

    if !weak_best_shape && !much_closer_shape {
        return;
    }

    let anchor = ranked.remove(anchor_idx);
    ranked.insert(0, anchor);
}

#[cfg(test)]
mod orthographic_anchor_tests {
    use super::promote_orthographic_anchor;
    use std::collections::HashMap;

    #[test]
    fn promotes_short_repeated_char_repair_over_contextual_neighbor() {
        let mut ranked = vec![
            ("uår".to_string(), 12.0),
            ("år".to_string(), 11.0),
        ];
        let ortho_map = HashMap::from([
            ("uår".to_string(), 1.06),
            ("år".to_string(), 1.50),
        ]);

        promote_orthographic_anchor("åår", &mut ranked, &ortho_map);

        assert_eq!(ranked[0].0, "år");
    }

    #[test]
    fn keeps_short_bert_pick_when_repeated_repair_is_not_clearly_better() {
        let mut ranked = vec![
            ("uår".to_string(), 12.0),
            ("år".to_string(), 11.0),
        ];
        let ortho_map = HashMap::from([
            ("uår".to_string(), 1.42),
            ("år".to_string(), 1.50),
        ]);

        promote_orthographic_anchor("åår", &mut ranked, &ortho_map);

        assert_eq!(ranked[0].0, "uår");
    }

    #[test]
    fn promotes_short_direct_completion_over_contextual_neighbor() {
        let mut ranked = vec![
            ("gjoa".to_string(), 12.0),
            ("gjekk".to_string(), 11.0),
        ];
        let ortho_map = HashMap::from([
            ("gjoa".to_string(), 0.63),
            ("gjekk".to_string(), 0.94),
        ]);

        promote_orthographic_anchor("gjek", &mut ranked, &ortho_map);

        assert_eq!(ranked[0].0, "gjekk");
    }

    #[test]
    fn promotes_close_norwegian_form_over_contextual_plural() {
        let mut ranked = vec![
            ("dokumenta".to_string(), 12.0),
            ("dokumentet".to_string(), 11.0),
        ];
        let ortho_map = HashMap::from([
            ("dokumenta".to_string(), 0.72),
            ("dokumentet".to_string(), 0.96),
        ]);

        promote_orthographic_anchor("dokummentet", &mut ranked, &ortho_map);

        assert_eq!(ranked[0].0, "dokumentet");
    }

    #[test]
    fn promotes_same_stem_over_unrelated_semantic_candidate() {
        let mut ranked = vec![
            ("attraksjonen".to_string(), 12.0),
            ("applikasjonen".to_string(), 11.0),
        ];
        let ortho_map = HashMap::from([
            ("attraksjonen".to_string(), 0.31),
            ("applikasjonen".to_string(), 0.87),
        ]);

        promote_orthographic_anchor("appllicationen", &mut ranked, &ortho_map);

        assert_eq!(ranked[0].0, "applikasjonen");
    }

    #[test]
    fn keeps_bert_pick_when_spelling_gap_is_small() {
        let mut ranked = vec![
            ("message".to_string(), 12.0),
            ("massage".to_string(), 11.0),
        ];
        let ortho_map = HashMap::from([
            ("message".to_string(), 0.86),
            ("massage".to_string(), 0.90),
        ]);

        promote_orthographic_anchor("mesage", &mut ranked, &ortho_map);

        assert_eq!(ranked[0].0, "message");
    }
}

/// Compute trigrams for a word.
pub fn trigrams(word: &str) -> Vec<String> {
    let chars: Vec<char> = word.chars().collect();
    if chars.len() < 3 {
        return vec![word.to_string()];
    }
    (0..chars.len() - 2)
        .map(|i| chars[i..i + 3].iter().collect())
        .collect()
}

/// Try splitting a word into function_word + remainder.
/// Returns None if the word is already a valid dictionary word (no split needed).
pub fn try_split_function_word(word: &str, analyzer: &mtag::Analyzer, lang: &dyn language::LanguageSpelling) -> Option<String> {
    // Don't split valid compound words (avstand, tilstand, imorgen, etc.)
    if analyzer.has_word(&word.to_lowercase()) {
        return None;
    }
    let function_words = lang.function_words();
    let lower = word.to_lowercase();
    for prefix in function_words {
        if lower.len() <= prefix.len() + 1 { continue; }
        if !lower.starts_with(prefix) { continue; }
        let remainder = &lower[prefix.len()..];
        if remainder.len() < 2 { continue; }
        if analyzer.has_word(remainder) {
            return Some(format!("{} {}", prefix, remainder));
        }
    }
    let chars: Vec<char> = lower.chars().collect();
    let mut best_split: Option<(String, usize)> = None;
    for split_at in 3..=(chars.len().saturating_sub(3)) {
        let left: String = chars[..split_at].iter().collect();
        let right: String = chars[split_at..].iter().collect();
        if analyzer.has_word(&left) && analyzer.has_word(&right) {
            let balance = left.len().min(right.len());
            if best_split.as_ref().map(|(_, b)| balance > *b).unwrap_or(true) {
                best_split = Some((format!("{} {}", left, right), balance));
            }
        }
    }
    best_split.map(|(s, _)| s)
}

/// Compute boost multiplier for document-frequency and user-dictionary.
///
/// Previously this returned a flat 1.0 for any candidate not in the
/// document/user dictionary, so a rare-but-valid dictionary entry like
/// "blakr" tied with a far more common word like "blåbær" and the
/// BERT contextual score was the only tiebreaker. For sentences where
/// the rare word also looks contextually plausible (BERT 14.8 vs 14.2)
/// the wrong candidate would win.
///
/// We now apply a smooth log10-based wordfreq boost (capped at +25 % for
/// the most common words) on top of the existing in-doc / in-user
/// multipliers. Candidates absent from wordfreq still score 1.0, so
/// fabricated junk that happens to be in the dictionary gets no boost.
pub fn compute_boost(
    word: &str,
    doc_word_counts: &HashMap<String, u16>,
    user_dict_words: &[String],
    wordfreq: Option<&HashMap<String, u64>>,
) -> f32 {
    let lower = word.to_lowercase();
    let freq = wordfreq.and_then(|wf| wf.get(&lower)).copied().unwrap_or(0);
    let wf_boost = 1.0 + ((freq as f32 + 1.0).log10() * 0.10).min(0.25);

    let in_doc = doc_word_counts.get(&lower).copied().unwrap_or(0) >= 2;
    let in_user = user_dict_words.iter().any(|uw| uw.eq_ignore_ascii_case(&lower));
    let ctx_mult = match (in_doc, in_user) {
        (true, true)   => 1.6,
        (false, true)  => 1.3,
        (true, false)  => 1.25,
        (false, false) => 1.0,
    };

    wf_boost * ctx_mult
}

fn repeated_char_repairs(word: &str, analyzer: &mtag::Analyzer) -> Vec<String> {
    let chars: Vec<char> = word.chars().collect();
    if chars.len() < 2 {
        return Vec::new();
    }

    let mut repairs = Vec::new();
    for idx in 1..chars.len() {
        if chars[idx] != chars[idx - 1] || !chars[idx].is_alphabetic() {
            continue;
        }
        let mut candidate_chars = chars.clone();
        candidate_chars.remove(idx);
        let candidate: String = candidate_chars.into_iter().collect();
        if candidate != word && analyzer.has_word(&candidate) {
            repairs.push(candidate);
        }
    }
    repairs.sort();
    repairs.dedup();
    repairs
}

#[cfg(test)]
mod candidate_generation_tests {
    use super::{find_candidates_pipeline, repeated_char_repairs};
    use crate::compound_walker::load_fst_from_mfst;
    use std::collections::HashMap;
    use std::path::PathBuf;

    fn norwegian_resources(dict_name: &str, wordfreq_name: &str) -> (mtag::Analyzer, fst::raw::Fst<Vec<u8>>, HashMap<String, u64>) {
        let base = PathBuf::from(env!("CARGO_MANIFEST_DIR"));
        let dict = base.join("../rustSpell/mtag-rs/data").join(dict_name);
        let training = {
            let mac = base.join("../contexter-repo/training-data");
            if mac.exists() { mac } else { base.join("../contexter/training-data") }
        };
        let analyzer = mtag::Analyzer::new(dict.to_str().unwrap()).expect("load analyzer");
        let fst = load_fst_from_mfst(dict.to_str().unwrap()).expect("load compound fst");
        let wordfreq = nostos_cognio::wordfreq::load_wordfreq(training.join(wordfreq_name).as_path(), 10);
        (analyzer, fst, wordfreq)
    }

    fn bokmal_resources() -> (mtag::Analyzer, fst::raw::Fst<Vec<u8>>, HashMap<String, u64>) {
        norwegian_resources("fullform_bm.mfst", "wordfreq.tsv")
    }

    fn nynorsk_resources() -> (mtag::Analyzer, fst::raw::Fst<Vec<u8>>, HashMap<String, u64>) {
        norwegian_resources("fullform_nn.mfst", "wordfreq_nn.tsv")
    }

    #[test]
    fn repeated_special_vowel_repairs_known_word() {
        let (analyzer, _fst, _wordfreq) = bokmal_resources();

        let repairs = repeated_char_repairs("åår", &analyzer);

        assert!(repairs.iter().any(|candidate| candidate == "år"), "got {repairs:?}");
    }

    #[test]
    fn repeated_special_vowel_repair_beats_short_neighbors() {
        let (analyzer, fst, wordfreq) = bokmal_resources();
        let empty_user: Vec<String> = Vec::new();
        let empty_doc: HashMap<String, u16> = HashMap::new();

        let candidates = find_candidates_pipeline(
            &analyzer,
            Some(&fst),
            Some(&wordfreq),
            &empty_user,
            &empty_doc,
            "åår",
            "Det er et fiønt åår.",
            &language::BokmalLanguage,
        );

        assert_eq!(candidates.first().map(|(word, _)| word.as_str()), Some("år"));
    }

    #[test]
    fn two_character_repeated_letter_typo_can_suggest_one_character_word() {
        let (analyzer, fst, wordfreq) = bokmal_resources();
        let empty_user: Vec<String> = Vec::new();
        let empty_doc: HashMap<String, u16> = HashMap::new();

        let candidates = find_candidates_pipeline(
            &analyzer, Some(&fst), Some(&wordfreq), &empty_user, &empty_doc,
            "ii", "Jg er veldig glad ii dag.", &language::BokmalLanguage,
        );

        assert!(candidates.iter().any(|(word, _)| word == "i"), "expected i in {candidates:?}");
    }

    #[test]
    fn two_character_missing_vowel_typo_can_suggest_jeg() {
        let (analyzer, fst, wordfreq) = bokmal_resources();
        let empty_user: Vec<String> = Vec::new();
        let empty_doc: HashMap<String, u16> = HashMap::new();

        let candidates = find_candidates_pipeline(
            &analyzer, Some(&fst), Some(&wordfreq), &empty_user, &empty_doc,
            "Jg", "Jg er veldig glad i dag.", &language::BokmalLanguage,
        );

        assert!(candidates.iter().any(|(word, _)| word == "jeg"), "expected jeg in {candidates:?}");
    }

    #[test]
    fn nynorsk_missing_final_consonant_includes_gjekk() {
        let (analyzer, fst, wordfreq) = nynorsk_resources();
        let empty_user: Vec<String> = Vec::new();
        let empty_doc: HashMap<String, u16> = HashMap::new();

        let candidates = find_candidates_pipeline(
            &analyzer, Some(&fst), Some(&wordfreq), &empty_user, &empty_doc,
            "gjek", "Han gjek til skulen i dag.", &language::NynorskLanguage,
        );

        assert!(candidates.iter().any(|(word, _)| word == "gjekk"), "expected gjekk in {candidates:?}");
    }

    #[test]
    fn qa_sentence_unknown_words_have_expected_candidates() {
        let (analyzer, fst, wordfreq) = bokmal_resources();
        let empty_user: Vec<String> = Vec::new();
        let empty_doc: HashMap<String, u16> = HashMap::new();
        let cases = [
            ("gik", "Han gik til skolen i dag.", "gikk"),
            ("Bergeen", "Vi skal reise til Bergeen neste uke.", "bergen"),
            ("telefoon", "Hun kjøpte en ny telefoon.", "telefon"),
        ];

        for (word, sentence, expected) in cases {
            let candidates = find_candidates_pipeline(
                &analyzer,
                Some(&fst),
                Some(&wordfreq),
                &empty_user,
                &empty_doc,
                word,
                sentence,
                &language::BokmalLanguage,
            );

            assert!(
                candidates.iter().any(|(candidate, _)| candidate == expected),
                "{word} should include {expected}; got {candidates:?}"
            );
        }
    }
}

/// Phase 1: Generate spelling candidates, ortho-score them, and dictionary-filter.
///
/// THIS IS THE ONLY CANDIDATE-GENERATION ENTRY POINT. Both the GUI path
/// (`main.rs::find_spelling_suggestions`) and the regression test
/// (`test_spelling.rs`) call this function. Do not create a parallel
/// pipeline in main.rs or anywhere else — see the file-level docstring.
///
/// Language dispatch for fuzzy matching:
///   - `lang.uses_compound_lookup()` → compound walker via `compound_fst`
///     (Bokmål, Nynorsk).
///   - Otherwise → `analyzer.fuzzy_lookup` (English, others).
///
/// `compound_fst` must be `Some` whenever `uses_compound_lookup()` is true
/// or no fuzzy candidates will be produced. Conversely, `compound_fst` is
/// ignored when `uses_compound_lookup()` is false.
/// Common Bokmål words and their Nynorsk form (only offered under Nynorsk,
/// and only if the Nynorsk form is in the dictionary).
const BOKMAL_TO_NYNORSK: &[(&str, &str)] = &[
    ("hjem", "heim"), ("hjemme", "heime"), ("hjemmefra", "heimanfrå"),
    ("ikke", "ikkje"), ("jeg", "eg"), ("hva", "kva"), ("hvem", "kven"),
    ("hvor", "kvar"), ("hvordan", "korleis"), ("hvorfor", "kvifor"),
    ("noe", "noko"), ("noen", "nokon"), ("mye", "mykje"), ("bare", "berre"),
    ("også", "òg"), ("nå", "no"), ("fikk", "fekk"), ("gikk", "gjekk"),
    ("dem", "dei"), ("deres", "deira"), ("hennes", "hennar"), ("sier", "seier"),
    ("vært", "vore"), ("fra", "frå"), ("hvis", "viss"), ("hver", "kvar"),
    ("skole", "skule"), ("skolen", "skulen"), ("uke", "veke"), ("uka", "veka"),
    ("kirke", "kyrkje"), ("syk", "sjuk"),
];

pub fn find_candidates_pipeline(
    analyzer: &mtag::Analyzer,
    compound_fst: Option<&fst::raw::Fst<Vec<u8>>>,
    wordfreq: Option<&HashMap<String, u64>>,
    user_dict_words: &[String],
    doc_word_counts: &HashMap<String, u16>,
    word: &str,
    _sentence_ctx: &str,
    lang: &dyn language::LanguageSpelling,
) -> Vec<(String, f32)> {
    // Sabotage probe — set `SPELLING_PIPELINE_SABOTAGE=1` and run anything
    // that should produce spelling suggestions. If suggestions still appear
    // somewhere, that caller is bypassing this function and is a duplicated
    // pipeline that must be deleted. Verified 2026-06-26: test_spelling
    // returns 0 candidates under the probe (so test_spelling reaches here),
    // and the GUI also reaches here via main.rs::find_spelling_suggestions.
    if std::env::var("SPELLING_PIPELINE_SABOTAGE").is_ok() {
        return Vec::new();
    }
    let word_lower = word.to_lowercase();
    let word_trigrams = trigrams(&word_lower);
    let word_first = word_lower.chars().next().unwrap_or(' ');
    let char_count = word_lower.chars().count();
    let min_candidate_chars = if char_count <= 2 { 1 } else { 2 };
    let candidate_is_long_enough = |candidate: &str| candidate.chars().count() >= min_candidate_chars;

    let mut candidates: Vec<String> = Vec::new();
    let mut seen = HashSet::new();
    let mut edit_distances: HashMap<String, u32> = HashMap::new();
    // Single-word matches discovered by the compound walker (1-part results).
    // Kept separate from the multi-part `compound_candidates` set so callers
    // that distinguish "this is a real compound" from "this is a fuzzy
    // single-word hit" still can.
    let mut compound_candidates: HashSet<String> = HashSet::new();
    let mut repeated_char_candidates: HashSet<String> = HashSet::new();

    let uses_compound = lang.uses_compound_lookup();
    let phase_started = std::time::Instant::now();

    // ── Fuzzy lookup — language-dispatched ──────────────────────────────
    // BM/NN: compound walker handles BOTH single-word fuzzy AND multi-part
    // decompositions, with Damerau transposition + free vowel swaps for
    // dyslexic substitutions. Plain `analyzer.fuzzy_lookup` does NOT have
    // those, so we intentionally skip it for these languages. Mixing the
    // two created the duplicated-pipeline bug logged in memory.
    //
    // Other languages: plain `analyzer.fuzzy_lookup` is the source. The
    // compound walker is skipped — English (and most languages) don't form
    // productive compounds the way Norwegian does, and running the walker
    // would generate junk multi-part suggestions.
    if uses_compound {
        if let Some(fst) = compound_fst {
            // Allow the walker to fire on any length so it can replace the
            // plain fuzzy_lookup for short words too. The walker's own
            // edit-budget (MAX_EDITS_PER_PART = 2, MAX_TOTAL_EDITS = 4)
            // keeps the candidate count bounded.
            let word_check = |w: &str| -> bool {
                analyzer.dict_lookup(w).map_or(false, |rs|
                    rs.iter().any(|r| r.pos != mtag::types::Pos::Prop))
            };
            let results = crate::compound_walker::compound_fuzzy_walk(
                fst, &word_lower, lang, wordfreq,
                Some(&word_check), None,
            );
            // Do NOT cap with `take(N)` here. The walker returns its hits
            // sorted by edit count ascending, so a small cap (was take(30))
            // drops every edits=2 match the moment there are 30+ edits=1
            // single-vowel siblings of the misspelling. For consonant-only
            // input like "lgn" that's exactly what happens: 30+ dist-1
            // variants (lån, len, lon, lin, lyn …) crowd out "lege" at
            // dist=2 and "lege" never reaches the ortho phase. Ortho +
            // dict-filter further down already cap the pool the BERT
            // scorer sees, so adding all walker hits here is free.
            for r in &results {
                let cw = r.compound_word.to_lowercase();
                if cw == word_lower || !candidate_is_long_enough(&cw) { continue; }
                if seen.insert(cw.clone()) {
                    edit_distances.insert(cw.clone(), r.total_edits.max(1));
                    compound_candidates.insert(cw.clone());
                    candidates.push(cw);
                }
            }
        }
    } else {
        // Source 1: Fuzzy Levenshtein (distance 2)
        for (w, dist) in analyzer.fuzzy_lookup(&word_lower, 2) {
            let wl = w.to_lowercase();
            if wl == word_lower || !candidate_is_long_enough(&wl) { continue; }
            edit_distances.insert(wl.clone(), dist);
            if seen.insert(wl.clone()) { candidates.push(wl); }
        }

        // Source 4: Truncated fuzzy (strip 1-2 trailing chars then fuzzy)
        for strip in 1..=2u32 {
            let chars: Vec<char> = word_lower.chars().collect();
            if chars.len() <= 3 + strip as usize { continue; }
            let truncated: String = chars[..chars.len() - strip as usize].iter().collect();
            for (w, dist) in analyzer.fuzzy_lookup(&truncated, 2) {
                let wl = w.to_lowercase();
                edit_distances.entry(wl.clone()).or_insert(dist + strip);
                if wl != word_lower && candidate_is_long_enough(&wl) && seen.insert(wl.clone()) {
                    candidates.push(wl);
                }
            }
        }
    }
    let fuzzy_ms = phase_started.elapsed().as_millis();
    let after_fuzzy_n = candidates.len();

    // Source 2: Prefix lookup (missing-letter typos)
    // Applies to all languages — it's a targeted source, not a fuzzy lookup.
    for w in analyzer.prefix_lookup(&word_lower, 20) {
        let wl = w.to_lowercase();
        let extra = wl.len() as i32 - word_lower.len() as i32;
        if extra >= 1 && extra <= 3 {
            edit_distances.entry(wl.clone()).or_insert(extra as u32);
            if wl != word_lower && candidate_is_long_enough(&wl) && seen.insert(wl.clone()) {
                candidates.push(wl);
            }
        }
    }

    // Source 3: Prefix with last char removed
    if char_count >= 2 {
        let end_byte = word_lower.char_indices().rev().next().map(|(i, _)| i).unwrap_or(0);
        let shorter = &word_lower[..end_byte];
        for w in analyzer.prefix_lookup(shorter, 20) {
            let wl = w.to_lowercase();
            let diff = (wl.len() as i32 - word_lower.len() as i32).unsigned_abs() + 1;
            edit_distances.entry(wl.clone()).or_insert(diff);
            if wl != word_lower && candidate_is_long_enough(&wl) && seen.insert(wl.clone()) {
                candidates.push(wl);
            }
        }
    }

    // Source 3c: Repeated-character collapse.
    // Handles typos such as "åår" -> "år". The generic fuzzy path also finds
    // many one-edit neighbours for short words, so track this source for an
    // ortho boost below instead of letting FST order decide.
    for repaired in repeated_char_repairs(&word_lower, analyzer) {
        edit_distances.entry(repaired.clone()).or_insert(1);
        repeated_char_candidates.insert(repaired.clone());
        if seen.insert(repaired.clone()) {
            candidates.push(repaired);
        }
    }

    // Source 3b: Long-word prefix rescue.
    //
    // BM/NN normally get long fuzzy candidates from the compound walker, but
    // one-part corrections still obey MAX_EDITS_PER_PART=2 there. Loanword
    // typos such as "appllicationen" -> "applikasjonen" are edit-distance 4
    // (extra l, c->k, t->s, i->j). Bokmal happened to recover these via
    // wordfreq, while Nynorsk can miss them when the valid form is in the FST
    // but absent from wordfreq. Reuse the existing prefix source with a short
    // stable prefix, then keep only close dictionary words.
    if char_count >= 8 {
        let prefix_len = 4.min(char_count);
        let prefix_end = word_lower
            .char_indices()
            .nth(prefix_len)
            .map(|(idx, _)| idx)
            .unwrap_or(word_lower.len());
        let broad_prefix = &word_lower[..prefix_end];
        if broad_prefix.len() >= 4 {
            for w in analyzer.prefix_lookup(broad_prefix, 80) {
                let wl = w.to_lowercase();
                if wl == word_lower || wl.len() < 5 || seen.contains(&wl) {
                    continue;
                }
                let len_delta = (wl.chars().count() as i32 - char_count as i32).unsigned_abs();
                if len_delta > 3 {
                    continue;
                }
                let dist = levenshtein_distance(&word_lower, &wl);
                if dist > 4 {
                    continue;
                }
                let w_tri = trigrams(&wl);
                let common = word_trigrams.iter().filter(|t| w_tri.contains(t)).count();
                if common >= 2 && seen.insert(wl.clone()) {
                    edit_distances.entry(wl.clone()).or_insert(dist);
                    candidates.push(wl);
                }
            }
        }
    }

    // Source 5b: Nynorsk form of a common Bokmål word. Pupils writing
    // Nynorsk often type the Bokmål word ("hjem", "ikke"); the Nynorsk form
    // can be 2+ edits away ("heim"), so fuzzy search alone never offers it.
    if lang.code() == "nn" {
        if let Some((_, nn)) = BOKMAL_TO_NYNORSK.iter().find(|(nb, _)| *nb == word_lower) {
            if analyzer.has_word(nn) && seen.insert(nn.to_string()) {
                candidates.push(nn.to_string());
            }
        }
    }

    // Source 6: Split function word
    if let Some(split) = try_split_function_word(&word_lower, analyzer, lang) {
        let sl = split.to_lowercase();
        if seen.insert(sl.clone()) { candidates.push(sl); }
    }

    // Source 7: Wordfreq — common words with trigram overlap
    if let Some(wf) = wordfreq {
        for (w, _freq) in wf.iter() {
            let wl = w.to_lowercase();
            if wl == word_lower || seen.contains(&wl) { continue; }
            if wl.chars().next().unwrap_or(' ') != word_first { continue; }
            let w_tri = trigrams(&wl);
            let common = word_trigrams.iter().filter(|t| w_tri.contains(t)).count();
            if common >= 2 && seen.insert(wl.clone()) {
                candidates.push(wl);
            }
        }
    }

    // Source 8: User dictionary — words within edit distance 2
    for uw in user_dict_words {
        let uwl = uw.to_lowercase();
        if uwl == word_lower || seen.contains(&uwl) { continue; }
        let dist = levenshtein_distance(&word_lower, &uwl);
        if dist <= 2 {
            edit_distances.entry(uwl.clone()).or_insert(dist);
            if seen.insert(uwl.clone()) { candidates.push(uwl); }
        }
    }

    // Source 9: Long word truncation (>= 10 chars).
    // The "is this word real" check accepts either a direct dict hit OR a
    // 0-edit compound decomposition (BM/NN). For non-compound languages the
    // compound_fst is None so only the dict hit applies.
    if word_lower.len() >= 10 {
        let is_known = |w: &str| -> bool {
            if analyzer.has_word(w) { return true; }
            if uses_compound {
                if let Some(fst) = compound_fst {
                    let r = crate::compound_walker::compound_fuzzy_walk(
                        fst, w, lang, wordfreq, None, None,
                    );
                    return r.iter().any(|c| c.total_edits == 0);
                }
            }
            false
        };
        for strip in 1..=2usize {
            if word_lower.is_char_boundary(strip) {
                let trimmed = &word_lower[strip..];
                if trimmed.len() >= 5 && is_known(trimmed) && seen.insert(trimmed.to_string()) {
                    edit_distances.insert(trimmed.to_string(), strip as u32);
                    candidates.push(trimmed.to_string());
                }
            }
            let end = word_lower.len() - strip;
            if word_lower.is_char_boundary(end) {
                let trimmed = &word_lower[..end];
                if trimmed.len() >= 5 && is_known(trimmed) && seen.insert(trimmed.to_string()) {
                    edit_distances.insert(trimmed.to_string(), strip as u32);
                    candidates.push(trimmed.to_string());
                }
            }
        }
    }

    // Source 10: First-character swap
    if word_lower.len() >= 3 {
        let rest = &word_lower[word_first.len_utf8()..];
        for c in lang.first_char_alphabet().chars() {
            if c == word_first { continue; }
            let candidate = format!("{}{}", c, rest);
            if analyzer.has_word(&candidate) && seen.insert(candidate.clone()) {
                edit_distances.insert(candidate.clone(), 1);
                candidates.push(candidate);
            }
        }
    }
    let extra_ms = phase_started.elapsed().as_millis().saturating_sub(fuzzy_ms);
    let after_extra_n = candidates.len();

    // Source 11: Inflected forms of candidates
    {
        use mtag::types::{Pos, Tag};
        let base_candidates: Vec<String> = candidates.clone();
        for base in &base_candidates {
            // Skeleton-match heritage: an inflected form derived from a
            // walker-confirmed lemma should ride the same wf-cap floor as
            // the lemma itself. Without this, "skog" wins ortho 1.000 via
            // its compound_candidates flag while "skogen" (added here from
            // skog's Be inflection) sits at 0.998 and gets crowded out of
            // the dict filter by the 100+ siblings of the misspelling that
            // also hit the cap. For consonant-skeleton typos this is the
            // exact failure mode the test exercises (skgn→skogen,
            // bnkn→benken, lgn→legen).
            let base_is_compound_hit = compound_candidates.contains(base);
            if let Some(readings) = analyzer.dict_lookup(base) {
                for r in &readings {
                    if !matches!(r.pos, Pos::Subst) { continue; }
                    for tag in &[Tag::Be, Tag::Fl] {
                        let forms = analyzer.forms_for_lemma(&r.lemma, &Pos::Subst, tag);
                        for form in forms {
                            let fl = form.to_lowercase();
                            if fl != word_lower && candidate_is_long_enough(&fl) && seen.insert(fl.clone()) {
                                let dist = levenshtein_distance(&word_lower, &fl);
                                if dist <= 4 {
                                    edit_distances.insert(fl.clone(), dist);
                                    if base_is_compound_hit {
                                        compound_candidates.insert(fl.clone());
                                    }
                                    candidates.push(fl);
                                }
                            }
                        }
                    }
                }
            }
        }
    }
    let inflect_ms = phase_started.elapsed().as_millis().saturating_sub(fuzzy_ms + extra_ms);
    let after_inflect_n = candidates.len();

    // Source 12: Phonetic substitutions for dyslexic users
    // Language-specific sound confusions from the LanguageSpelling trait.
    // For BM/NN the compound walker's built-in free_vowel_swaps already
    // covers the dyslexic substitutions (e↔ø, o↔å, a↔æ), so we skip this
    // pass to avoid duplicating that work — and to keep all fuzzy-style
    // candidate generation funneled through the compound walker per the
    // language dispatch rule above.
    if !uses_compound {
        let phonetic_subs = lang.phonetic_substitutions();

        // Single substitution pass
        let mut phonetic_candidates: Vec<String> = Vec::new();
        for &(from, to) in phonetic_subs {
            let mut pos = 0;
            while let Some(idx) = word_lower[pos..].find(from) {
                let abs_idx = pos + idx;
                let result = format!("{}{}{}", &word_lower[..abs_idx], to, &word_lower[abs_idx + from.len()..]);
                if result != word_lower && analyzer.has_word(&result) && seen.insert(result.clone()) {
                    edit_distances.insert(result.clone(), 1);
                    candidates.push(result.clone());
                    phonetic_candidates.push(result);
                }
                pos = abs_idx + from.len();
            }
        }

        // Two-step phonetic chain: apply a second substitution to results of the first
        // Catches "gåtterier" → "gotterier" (å→o) → "godterier" (tt→dt)
        let chain_candidates = phonetic_candidates.clone();
        for base in &chain_candidates {
            for &(from, to) in phonetic_subs {
                let mut pos = 0;
                while let Some(idx) = base[pos..].find(from) {
                    let abs_idx = pos + idx;
                    let result = format!("{}{}{}", &base[..abs_idx], to, &base[abs_idx + from.len()..]);
                    if result != word_lower && result != *base && analyzer.has_word(&result) && seen.insert(result.clone()) {
                        edit_distances.insert(result.clone(), 2);
                        candidates.push(result);
                    }
                    pos = abs_idx + from.len();
                }
            }
        }
    }

    // Phase 2: Ortho score
    //
    // Skeleton heuristic: if the misspelled word is short and contains no
    // vowels, the user almost certainly typed an abbreviation (lgn for
    // legen, skgn for skogen, bnkn for benken). Candidates whose consonant
    // skeleton matches the input letter-for-letter are far more likely
    // intentions than dist-1 single-vowel siblings of the misspelling.
    // Without this lift, "legen" sits at ortho 1.00 while 100+ short
    // siblings (lån, len, lin, lon, lyn, løgn, lign, lun …) all hit the
    // same cap and crowd it out of the top-30 dict filter.
    fn consonant_skeleton(s: &str) -> String {
        s.chars()
            .filter(|c| c.is_alphabetic() && !matches!(c,
                'a' | 'e' | 'i' | 'o' | 'u' | 'y' | 'å' | 'ø' | 'æ'))
            .collect()
    }
    let input_skel = consonant_skeleton(&word_lower);
    let input_is_skeleton = !input_skel.is_empty()
        && word_lower.chars().count() <= 5
        && !word_lower.chars().any(|c|
            matches!(c, 'a' | 'e' | 'i' | 'o' | 'u' | 'y' | 'å' | 'ø' | 'æ'));

    let mut ortho_scored: Vec<(String, f32)> = Vec::new();
    for w in &candidates {
        let w_tri = trigrams(w);
        let common = word_trigrams.iter().filter(|t| w_tri.contains(t)).count();
        let max_t = word_trigrams.len().max(w_tri.len()).max(1);
        let trigram_sim = common as f32 / max_t as f32;

        let prefix_len = word_lower.chars().zip(w.chars())
            .take_while(|(a, b)| a == b).count();
        let max_len = word_lower.chars().count().max(w.chars().count()).max(1);
        let prefix_sim = prefix_len as f32 / max_len as f32;

        let edit_sim = match edit_distances.get(w.as_str()) {
            Some(1) => 0.85,
            Some(2) => 0.65,
            Some(3) => 0.45,
            _ => 0.0,
        };
        let mut ortho_sim = trigram_sim.max(edit_sim).max(prefix_sim);
        if w.chars().next() == Some(word_first) {
            ortho_sim += 0.15;
        }
        let boost = compute_boost(w, doc_word_counts, user_dict_words, wordfreq);
        // Compound-walker single-word matches must not be penalized for being
        // absent from wordfreq. The walker only emits dict-real words within
        // its strict edit budget, so the match itself is a strong signal;
        // floor the boost at the wf-cap so a rare-but-walker-confirmed hit
        // can compete with common siblings of the misspelling.
        let mut effective_boost = if compound_candidates.contains(w) { boost.max(1.25) } else { boost };

        // Skeleton-match lift: see Phase 2 docstring above. Compares the
        // misspelling's consonant skeleton with the candidate's, and lifts
        // ortho by a factor that puts skeleton hits above all the dist-1
        // single-vowel siblings of the input. 1.5 was chosen empirically:
        // 1.25 was not enough to clear the cap, 2.0 dragged junk skeleton
        // matches above legitimate dist-1 fixes for non-skeleton inputs
        // (but the gate above prevents that branch entirely for those).
        if input_is_skeleton && consonant_skeleton(w) == input_skel {
            effective_boost = effective_boost.max(1.5);
        }
        if repeated_char_candidates.contains(w) {
            effective_boost = effective_boost.max(1.5);
        }
        ortho_sim *= effective_boost;
        ortho_scored.push((w.clone(), ortho_sim));
    }
    ortho_scored.sort_by(|a, b| b.1.partial_cmp(&a.1).unwrap_or(std::cmp::Ordering::Equal));

    // Phase 4: Dictionary filter (top 30)
    //
    // We need a generous pool so that for typos where competitors share a
    // common prefix (e.g. "sykell" matches the entire "syk*" inflection
    // family) the actually-intended word ("sykkel") still survives ortho
    // sorting and reaches BERT. BERT re-ranks the top 30 fast (~24ms) so
    // the extra candidates are cheap.
    let mut passing: Vec<(String, f32)> = Vec::new();
    let mut checked = 0;
    for (candidate, score) in &ortho_scored {
        if checked >= 30 { break; }
        if !word_lower.contains('-') && candidate.contains('-') { continue; }
        let words: Vec<&str> = candidate.split_whitespace().collect();
        if words.iter().any(|w| {
            !analyzer.has_word(w)
            && !user_dict_words.iter().any(|uw| uw.eq_ignore_ascii_case(w))
        }) {
            continue;
        }
        checked += 1;
        passing.push((candidate.clone(), *score));
    }

    let total_ms = phase_started.elapsed().as_millis();
    if total_ms >= 50 {
        log::debug!(
            "candidate phase: word='{}' total_ms={} fuzzy_ms={} extra_ms={} inflect_ms={} rest_ms={} n_fuzzy={} n_extra={} n_inflect={} n_pass={}",
            word_lower,
            total_ms,
            fuzzy_ms,
            extra_ms,
            inflect_ms,
            total_ms.saturating_sub(fuzzy_ms + extra_ms + inflect_ms),
            after_fuzzy_n,
            after_extra_n,
            after_inflect_n,
            passing.len()
        );
    }

    passing
}

/// Score a candidate word in sentence context.
/// Masks each word and sums logits, weighting the TARGET word position 3x.
/// `target` is the candidate word to emphasize (the one that differs between candidates).
pub fn sentence_score(model: &mut Model, sentence: &str, target: &str) -> f32 {
    let words: Vec<&str> = sentence.split_whitespace().collect();
    if words.is_empty() { return f32::NEG_INFINITY; }
    let target_lower = target.to_lowercase();
    let mut total: f32 = 0.0;
    let mask_str = model.mask_token_str();
    let mut weight_sum: f32 = 0.0;
    for i in 0..words.len() {
        let word_clean = words[i].trim_matches(|c: char| c.is_ascii_punctuation());
        if word_clean.is_empty() { continue; }
        let masked: String = words.iter().enumerate()
            .map(|(j, w)| if j == i { mask_str.as_str() } else { *w })
            .collect::<Vec<_>>().join(" ");
        if let Ok((logits, _)) = model.single_forward(&masked) {
            if let Ok(enc) = model.tokenizer.encode(format!(" {}", word_clean.to_lowercase()), false) {
                let ids = enc.get_ids();
                if let Some(&first_id) = ids.first() {
                    let w = 1.0_f32; // equal weight for all positions
                    total += logits[first_id as usize] * w;
                    weight_sum += w;
                }
            }
        }
    }
    if weight_sum == 0.0 { return f32::NEG_INFINITY; }
    total / weight_sum
}

const SUBWORD_BATCH_SIZE: usize = 16;

enum PreparedSubword {
    Score(f32),
    Jobs { cand_ids: Vec<u32>, jobs: Vec<(Vec<u32>, usize)> },
    Fallback,
}

fn find_token_span(haystack: &[u32], needle: &[u32]) -> Option<usize> {
    if needle.is_empty() || haystack.len() < needle.len() {
        return None;
    }
    for i in 0..=haystack.len() - needle.len() {
        if haystack[i..i + needle.len()] == needle[..] {
            return Some(i);
        }
    }
    None
}

fn prepare_subword(model: &Model, sentence: &str, candidate: &str) -> PreparedSubword {
    let enc = match model.tokenizer.encode(sentence.to_string(), false) {
        Ok(e) => e,
        Err(_) => return PreparedSubword::Score(f32::NEG_INFINITY),
    };
    let sent_ids: Vec<u32> = enc.get_ids().to_vec();

    let cand_enc = match model.tokenizer.encode(format!(" {}", candidate.to_lowercase()), false) {
        Ok(e) => e,
        Err(_) => return PreparedSubword::Score(f32::NEG_INFINITY),
    };
    let cand_ids: Vec<u32> = cand_enc.get_ids().to_vec();
    if cand_ids.is_empty() {
        return PreparedSubword::Score(f32::NEG_INFINITY);
    }

    let mut start_pos = find_token_span(&sent_ids, &cand_ids);
    if start_pos.is_none() {
        let sent_lower = sentence.to_lowercase();
        let cand_lower = candidate.to_lowercase();
        if let Some(char_pos) = sent_lower.find(&cand_lower) {
            let prefix = &sentence[..char_pos];
            if let Ok(prefix_enc) = model.tokenizer.encode(prefix.to_string(), false) {
                let tok_pos = prefix_enc.get_ids().len();
                if tok_pos + cand_ids.len() <= sent_ids.len() {
                    start_pos = Some(tok_pos);
                }
            }
        }
    }
    if start_pos.is_none() {
        return PreparedSubword::Fallback;
    }

    let enc_full = match model.tokenizer.encode(sentence.to_string(), true) {
        Ok(e) => e,
        Err(_) => return PreparedSubword::Score(f32::NEG_INFINITY),
    };
    let full_ids: Vec<u32> = enc_full.get_ids().to_vec();
    let start_pos = match find_token_span(&full_ids, &cand_ids) {
        Some(s) => s,
        None => return PreparedSubword::Score(f32::NEG_INFINITY),
    };

    let mask_id = model.tokenizer.token_to_id("<mask>")
        .or_else(|| model.tokenizer.token_to_id("[MASK]"))
        .unwrap_or(4);
    let mut jobs = Vec::with_capacity(cand_ids.len());
    for k in 0..cand_ids.len() {
        let pos = start_pos + k;
        if pos >= full_ids.len() {
            break;
        }
        let mut masked = full_ids.clone();
        masked[pos] = mask_id;
        jobs.push((masked, pos));
    }
    if jobs.is_empty() {
        return PreparedSubword::Score(f32::NEG_INFINITY);
    }
    PreparedSubword::Jobs { cand_ids, jobs }
}

fn score_prepared_jobs(
    model: &mut Model,
    prepared: &[PreparedSubword],
) -> Vec<f32> {
    let mut scores = vec![f32::NEG_INFINITY; prepared.len()];
    let mut pending_jobs: Vec<(usize, u32, Vec<u32>, usize)> = Vec::new();
    for (idx, item) in prepared.iter().enumerate() {
        match item {
            PreparedSubword::Score(score) => scores[idx] = *score,
            PreparedSubword::Fallback => {}
            PreparedSubword::Jobs { cand_ids, jobs } => {
                for (k, (ids, pos)) in jobs.iter().enumerate() {
                    pending_jobs.push((idx, cand_ids[k], ids.clone(), *pos));
                }
            }
        }
    }

    let mut totals = vec![0.0f32; prepared.len()];
    let mut counts = vec![0usize; prepared.len()];
    let mut offset = 0;
    while offset < pending_jobs.len() {
        let end = (offset + SUBWORD_BATCH_SIZE).min(pending_jobs.len());
        let chunk: Vec<(Vec<u32>, usize)> = pending_jobs[offset..end]
            .iter()
            .map(|(_, _, ids, pos)| (ids.clone(), *pos))
            .collect();
        let batch_started = std::time::Instant::now();
        let logits_batch = match model.batched_forward_ids(&chunk) {
            Ok((logits, batch_ms)) => {
                log::debug!(
                    "BERT rerank batch: size={} max_len={} infer_ms={:.1} wall_ms={}",
                    chunk.len(),
                    chunk.iter().map(|(ids, _)| ids.len()).max().unwrap_or(0),
                    batch_ms,
                    batch_started.elapsed().as_millis()
                );
                logits
            }
            Err(err) => {
                log::debug!("BERT rerank batch failed, serial fallback: {}", err);
                // Fall back to the original serial path if the backend rejects the batch.
                for (sample_idx, token_id, ids, pos) in &pending_jobs[offset..end] {
                    if let Ok((logits, _)) = model.forward_ids(ids, *pos) {
                        if let Some(&logit) = logits.get(*token_id as usize) {
                            totals[*sample_idx] += logit;
                            counts[*sample_idx] += 1;
                        }
                    }
                }
                offset = end;
                continue;
            }
        };
        for (local_idx, logits) in logits_batch.into_iter().enumerate() {
            let (sample_idx, token_id, _, _) = &pending_jobs[offset + local_idx];
            if let Some(&logit) = logits.get(*token_id as usize) {
                totals[*sample_idx] += logit;
                counts[*sample_idx] += 1;
            }
        }
        offset = end;
    }

    for (idx, item) in prepared.iter().enumerate() {
        if matches!(item, PreparedSubword::Jobs { .. }) {
            scores[idx] = if counts[idx] == 0 {
                f32::NEG_INFINITY
            } else {
                totals[idx] / counts[idx] as f32
            };
        }
    }
    scores
}

/// Score a multi-token candidate by masking each subword token individually.
/// "Katten sitter på stolen" with candidate "sitter" (tokens: "s", "itter"):
///   - Mask "s": "Katten <mask> itter på stolen" → logit for "s"
///   - Mask "itter": "Katten s <mask> på stolen" → logit for "itter"
///   - Sum both → total score for "sitter"
pub fn subword_score(model: &mut Model, sentence: &str, candidate: &str) -> f32 {
    subword_scores_batch(model, &[(sentence.to_string(), candidate.to_string())])
        .into_iter()
        .next()
        .unwrap_or(f32::NEG_INFINITY)
}

/// Score many `(sentence, candidate)` pairs with batched BERT forwards.
pub fn subword_scores_batch(model: &mut Model, items: &[(String, String)]) -> Vec<f32> {
    let prepared: Vec<PreparedSubword> = items
        .iter()
        .map(|(sentence, candidate)| prepare_subword(model, sentence, candidate))
        .collect();
    let mut scores = score_prepared_jobs(model, &prepared);
    for (idx, item) in prepared.iter().enumerate() {
        if matches!(item, PreparedSubword::Fallback) {
            scores[idx] = sentence_score(model, &items[idx].0, &items[idx].1);
        }
    }
    scores
}

/// Phase 2a: BERT scoring only — no grammar.
///
/// The grammar batch used to live inside `score_and_rerank` and blocked the
/// caller's thread for hundreds of ms (one SWI-Prolog call per candidate
/// against a single-threaded actor). When the BERT worker called this
/// synchronously, completion requests piled up behind every spelling check.
///
/// This function does only what BERT can do: boundary score the candidates
/// in context, then hybrid sentence-rerank the top ones. Grammar filtering
/// is now the caller's job and runs on the grammar actor in parallel.
///
/// Returns BERT-ranked candidates (best first), ortho-weighted, ready for a
/// separate `apply_grammar_filter` pass.
pub fn bert_score_only(
    model: &mut Model,
    candidates: &[(String, f32)],
    context_before: &str,
    context_after: &str,
    sentence: &str,
) -> Vec<(String, f32)> {
    if candidates.is_empty() { return Vec::new(); }

    let all_cands: Vec<String> = candidates.iter().take(30).map(|(c, _)| c.clone()).collect();

    // Step 1: Boundary scoring
    let boundary_started = std::time::Instant::now();
    let scored: Vec<(String, f32)> = match spelling::score_spelling(model, context_before, context_after, &all_cands) {
        Ok(result) => result.scored_candidates.into_iter()
            .map(|(c, s)| (c.trim().to_string(), s))
            .collect(),
        Err(_) => return candidates.to_vec(),
    };
    let boundary_ms = boundary_started.elapsed().as_millis();
    if scored.is_empty() { return candidates.to_vec(); }

    let ortho_map: HashMap<String, f32> = candidates.iter().cloned().collect();

    // Apply ortho weighting (sqrt) over BERT-scored
    let mut weighted: Vec<(String, f32)> = scored.iter().map(|(c, bert_score)| {
        let ct = c.trim().to_string();
        let ortho = ortho_map.get(ct.as_str()).copied().unwrap_or(0.5);
        (ct, bert_score * ortho.sqrt())
    }).collect();
    weighted.sort_by(|a, b| b.1.partial_cmp(&a.1).unwrap_or(std::cmp::Ordering::Equal));

    // Step 4 (formerly Step 3 of score_and_rerank): hybrid sentence rerank
    if weighted.len() > 1 {
        let mut top_set: Vec<String> = Vec::new();
        let mut top_seen = HashSet::new();
        for (c, _) in weighted.iter().take(5) {
            if top_seen.insert(c.clone()) { top_set.push(c.clone()); }
        }
        for (c, _) in candidates.iter().take(15) {
            if top_seen.insert(c.clone()) { top_set.push(c.clone()); }
        }
        let top_set: Vec<String> = top_set.into_iter().map(|c| c.trim().to_string()).collect();
        let sentence_lower = sentence.to_lowercase();
        let sentence_cased = sentence.to_string();
        let ctx_before_lower = context_before.to_lowercase();
        let ctx_after_lower = context_after.to_lowercase();
        let word_lower = if let Some(pos) = sentence_lower.find(&ctx_before_lower) {
            let after_before = pos + ctx_before_lower.len();
            if let Some(apos) = sentence_lower[after_before..].find(&ctx_after_lower.trim_start()) {
                sentence_lower[after_before..after_before + apos].trim().to_string()
            } else {
                sentence_lower[after_before..].trim_end_matches(|c: char| c.is_ascii_punctuation() || c.is_whitespace()).to_string()
            }
        } else {
            all_cands.first().map(|c| c.to_lowercase()).unwrap_or_default()
        };
        let rerank_items: Vec<(String, String)> = top_set.iter().map(|candidate| {
            let corrected_sent = if let Some(pos) = sentence_cased.to_lowercase().find(&word_lower) {
                format!("{}{}{}", &sentence_cased[..pos], candidate, &sentence_cased[pos + word_lower.len()..])
            } else {
                format!("{}{}{}", context_before, candidate, context_after)
            };
            (corrected_sent, candidate.clone())
        }).collect();
        let rerank_started = std::time::Instant::now();
        let rerank_scores = subword_scores_batch(model, &rerank_items);
        log::debug!(
            "BERT score timing: cands={} boundary_ms={} rerank_n={} rerank_ms={}",
            all_cands.len(),
            boundary_ms,
            rerank_items.len(),
            rerank_started.elapsed().as_millis()
        );
        let mut reranked: Vec<(String, f32)> = top_set.iter().enumerate().map(|(idx, candidate)| {
            let sent_score = rerank_scores.get(idx).copied().unwrap_or(f32::NEG_INFINITY);
            let ortho = ortho_map.get(candidate.as_str()).copied().unwrap_or(0.5);
            (candidate.clone(), sent_score * ortho.sqrt())
        }).collect();
        reranked.sort_by(|a, b| b.1.partial_cmp(&a.1).unwrap_or(std::cmp::Ordering::Equal));
        promote_orthographic_anchor(&word_lower, &mut reranked, &ortho_map);
        reranked
    } else {
        log::debug!(
            "BERT score timing: cands={} boundary_ms={} rerank_n=0 rerank_ms=0",
            all_cands.len(),
            boundary_ms
        );
        weighted
    }
}

/// Phase 2b: Apply grammar filter to BERT-ranked candidates.
///
/// Runs on the main thread (or wherever the grammar response lands).
/// `grammar_results[i]` are the errors for candidate `bert_ranked[i]` after
/// substitution into the sentence. Caller must pre-build the test sentences
/// the same way `build_grammar_test_sentences` does so indices line up.
///
/// Behaviour matches the original score_and_rerank Step 2:
///   - Candidate with no errors → keep at current score.
///   - Candidate with error carrying a single-word suggestion → replace
///     the candidate with the suggestion (so "teksta" becomes "tekst"
///     after "en"). Original candidate kept at 0.8× score as fallback.
///   - Candidate with error and no usable suggestion → demote to 0.8×.
pub fn apply_grammar_filter(
    bert_ranked: &[(String, f32)],
    grammar_results: &[Vec<GrammarError>],
) -> Vec<(String, f32)> {
    if bert_ranked.is_empty() { return Vec::new(); }
    let mut out: Vec<(String, f32)> = Vec::new();
    let mut seen = HashSet::new();
    for ((candidate, score), errs) in bert_ranked.iter().zip(grammar_results.iter()) {
        if errs.is_empty() {
            if seen.insert(candidate.clone()) {
                out.push((candidate.clone(), *score));
            }
            continue;
        }
        for err in errs {
            if !err.suggestion.is_empty() && err.suggestion != *candidate && !err.suggestion.contains('|') {
                let sug = err.suggestion.to_lowercase();
                if seen.insert(sug.clone()) {
                    out.push((sug, *score));
                }
            }
        }
        if seen.insert(candidate.clone()) {
            out.push((candidate.clone(), score * 0.8));
        }
    }
    out.sort_by(|a, b| b.1.partial_cmp(&a.1).unwrap_or(std::cmp::Ordering::Equal));
    out
}

/// Build the test sentences `apply_grammar_filter` expects: one sentence
/// per candidate with the candidate substituted in place of the misspelled
/// word. The grammar actor batches these and returns per-sentence errors.
pub fn build_grammar_test_sentences(
    bert_ranked: &[(String, f32)],
    context_before: &str,
    context_after: &str,
) -> Vec<String> {
    let last_start = context_before.rfind(|c: char| ".!?".contains(c))
        .map(|i| i + 1).unwrap_or(0);
    let fragment = context_before[last_start..].trim();
    bert_ranked.iter()
        .map(|(c, _)| if context_after.is_empty() {
            format!("{} {}.", fragment, c)
        } else {
            format!("{} {} {}", fragment, c, context_after.trim_start())
        })
        .collect()
}

/// Phase 2: BERT scoring + grammar correction + hybrid sentence re-ranking.
/// `grammar_check` takes sentences and returns errors per sentence.
///
/// Kept as a synchronous wrapper for `test_spelling`, `dyslexia_tests`,
/// and any caller that doesn't have the worker/actor async plumbing.
/// Production GUI uses `bert_score_only` + `apply_grammar_filter` over
/// the async grammar actor instead — see `feedback_*` memory.
pub fn score_and_rerank(
    model: &mut Model,
    grammar_check: &mut dyn FnMut(&[String]) -> Vec<Vec<GrammarError>>,
    candidates: &[(String, f32)],
    context_before: &str,
    context_after: &str,
    sentence: &str,
) -> Vec<(String, f32)> {
    if candidates.is_empty() { return Vec::new(); }

    let all_cands: Vec<String> = candidates.iter().take(30).map(|(c, _)| c.clone()).collect();

    // Step 1: Boundary scoring (~24ms)
    let scored: Vec<(String, f32)> = match spelling::score_spelling(model, context_before, context_after, &all_cands) {
        Ok(result) => result.scored_candidates.into_iter()
            .map(|(c, s)| (c.trim().to_string(), s)) // trim BPE artifacts
            .collect(),
        Err(_) => return candidates.to_vec(),
    };

    // Step 2: Grammar correction — replace candidates with grammar-suggested forms
    let last_start = context_before.rfind(|c: char| ".!?".contains(c))
        .map(|i| i + 1).unwrap_or(0);
    let fragment = context_before[last_start..].trim();
    let test_sentences: Vec<String> = scored.iter()
        .map(|(c, _)| if context_after.is_empty() {
            format!("{} {}.", fragment, c)
        } else {
            format!("{} {} {}", fragment, c, context_after.trim_start())
        })
        .collect();
    let grammar_results = grammar_check(&test_sentences);

    let mut corrected: Vec<(String, f32)> = Vec::new();
    let mut grammar_suggested = HashSet::new();
    let mut seen = HashSet::new();
    for ((candidate, score), errs) in scored.into_iter().zip(grammar_results.iter()) {
        if errs.is_empty() {
            if seen.insert(candidate.clone()) {
                corrected.push((candidate, score));
            }
        } else {
            for err in errs {
                if !err.suggestion.is_empty() && err.suggestion != candidate && !err.suggestion.contains('|') {
                    let sug = err.suggestion.to_lowercase();
                    if seen.insert(sug.clone()) {
                        grammar_suggested.insert(sug.clone());
                        corrected.push((sug, score));
                    }
                }
            }
            if seen.insert(candidate.clone()) {
                corrected.push((candidate, score * 0.8));
            }
        }
    }

    if corrected.is_empty() { return candidates.to_vec(); }

    // Re-score corrected candidates with boundary scorer
    let all_corrected: Vec<String> = corrected.iter().map(|(c, _)| c.clone()).collect();
    let boundary_scored: Vec<(String, f32)> = match spelling::score_spelling(model, context_before, context_after, &all_corrected) {
        Ok(result) => result.scored_candidates.into_iter()
            .map(|(c, s)| (c.trim().to_string(), s)).collect(),
        Err(_) => corrected,
    };

    // Build ortho map from original candidates
    let ortho_map: HashMap<String, f32> = candidates.iter().cloned().collect();

    // Apply ortho weighting (trim any BPE space artifacts)
    let mut weighted: Vec<(String, f32)> = boundary_scored.iter().map(|(c, bert_score)| {
        let ct = c.trim().to_string();
        let ortho = ortho_map.get(ct.as_str()).copied().unwrap_or(0.5);
        let eff = if grammar_suggested.contains(&ct) { 1.0 } else { ortho };
        (ct, bert_score * eff.sqrt())
    }).collect();
    weighted.sort_by(|a, b| b.1.partial_cmp(&a.1).unwrap_or(std::cmp::Ordering::Equal));

    // Step 3: Hybrid — sentence scoring on top candidates
    // Only score single-token candidates with sentence_score (multi-token get inflated prefix logits)
    // For multi-token candidates, keep the boundary score
    if weighted.len() > 1 {
        let mut top_set: Vec<String> = Vec::new();
        let mut top_seen = HashSet::new();
        for (c, _) in weighted.iter().take(5) {
            if top_seen.insert(c.clone()) { top_set.push(c.clone()); }
        }
        for (c, _) in candidates.iter().take(15) {
            if top_seen.insert(c.clone()) { top_set.push(c.clone()); }
        }
        let top_set: Vec<String> = top_set.into_iter().map(|c| c.trim().to_string()).collect();
        let sentence_lower = sentence.to_lowercase();
        // Use original casing for BERT (case-sensitive model)
        let sentence_cased = sentence.to_string();
        // Extract misspelled word from gap between context_before and context_after
        let ctx_before_lower = context_before.to_lowercase();
        let ctx_after_lower = context_after.to_lowercase();
        let word_lower = if let Some(pos) = sentence_lower.find(&ctx_before_lower) {
            let after_before = pos + ctx_before_lower.len();
            if let Some(apos) = sentence_lower[after_before..].find(&ctx_after_lower.trim_start()) {
                sentence_lower[after_before..after_before + apos].trim().to_string()
            } else {
                sentence_lower[after_before..].trim_end_matches(|c: char| c.is_ascii_punctuation() || c.is_whitespace()).to_string()
            }
        } else {
            all_cands.first().map(|c| c.to_lowercase()).unwrap_or_default()
        };
        let weighted_map: HashMap<String, f32> = weighted.iter().cloned().collect();
        let rerank_items: Vec<(String, String)> = top_set.iter().map(|candidate| {
            let corrected_sent = if let Some(pos) = sentence_cased.to_lowercase().find(&word_lower) {
                format!("{}{}{}", &sentence_cased[..pos], candidate, &sentence_cased[pos + word_lower.len()..])
            } else {
                format!("{}{}{}", context_before, candidate, context_after)
            };
            (corrected_sent, candidate.clone())
        }).collect();
        let rerank_scores = subword_scores_batch(model, &rerank_items);
        let mut reranked: Vec<(String, f32)> = top_set.iter().enumerate().map(|(idx, candidate)| {
            let sent_score = rerank_scores.get(idx).copied().unwrap_or(f32::NEG_INFINITY);
            let ortho = ortho_map.get(candidate.as_str()).copied().unwrap_or(0.5);
            let eff = if grammar_suggested.contains(candidate) { 1.0 } else { ortho };
            (candidate.clone(), sent_score * eff.sqrt())
        }).collect();
        reranked.sort_by(|a, b| b.1.partial_cmp(&a.1).unwrap_or(std::cmp::Ordering::Equal));
        promote_orthographic_anchor(&word_lower, &mut reranked, &ortho_map);
        reranked
    } else {
        weighted
    }
}

#[cfg(test)]
mod bokmal_to_nynorsk_tests {
    use super::{find_candidates_pipeline, BOKMAL_TO_NYNORSK};
    use std::collections::HashMap;
    use std::path::PathBuf;

    fn analyzer(file: &str) -> mtag::Analyzer {
        let p = PathBuf::from(env!("CARGO_MANIFEST_DIR")).join("../rustSpell/mtag-rs/data").join(file);
        mtag::Analyzer::new(p.to_str().unwrap()).expect("dict")
    }

    #[test]
    fn nynorsk_offers_nynorsk_form_of_bokmal_word() {
        let nn = analyzer("fullform_nn.mfst");
        let empty = HashMap::new();
        for (word, want) in [("hjem", "heim"), ("hjemme", "heime"), ("ikke", "ikkje")] {
            let got = find_candidates_pipeline(&nn, None, None, &[], &empty, word, "", &language::NynorskLanguage);
            assert!(got.iter().any(|(c, _)| c == want), "{word}: {got:?}");
        }
    }

    #[test]
    fn every_nynorsk_form_is_in_the_dictionary() {
        let nn = analyzer("fullform_nn.mfst");
        for (nb, nnw) in BOKMAL_TO_NYNORSK {
            assert!(nn.has_word(nnw), "{nb} -> {nnw} missing from nn dictionary");
        }
    }

    #[test]
    fn bokmal_does_not_get_nynorsk_forms() {
        let nb = analyzer("fullform_bm.mfst");
        let empty = HashMap::new();
        let got = find_candidates_pipeline(&nb, None, None, &[], &empty, "hjemm", "", &language::BokmalLanguage);
        assert!(!got.iter().any(|(c, _)| c == "heim" || c == "heime"), "{got:?}");
    }
}
