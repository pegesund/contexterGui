//! Puts a grammar suggestion into the sentence.
//!
//! The grammar rules report one word, its token position and a suggestion. The
//! suggestion can also cover the word next to it ("fot ball" → "fotball",
//! "vi går" → "går vi"), remove the word (`<DELETE>`) or replace the whole
//! sentence (`FULL:…`).

pub const DELETE_SENTINEL: &str = "<DELETE>";
const FULL_SENTENCE_PREFIX: &str = "FULL:";

/// Rules whose suggestion is two words written as one. Only these may take the
/// word beside with them: in "mange tallerken er vasket" the suggestion
/// "tallerkener" also looks like "tallerken" + "er".
const JOINING_RULES: &[&str] = &["saerskrivingsfeil", "hverandre_feil"];

/// One whitespace-separated piece of the sentence: byte range of the whole
/// piece, and of the word inside it without surrounding punctuation.
struct Piece {
    start: usize,
    end: usize,
    word_start: usize,
    word_end: usize,
}

/// The same characters as mtag's tokenizer, plus typographic quotes.
fn is_punct(c: char) -> bool {
    matches!(
        c,
        '.' | ',' | '!' | '?' | ':' | ';' | '"' | '\'' | '(' | ')' | '[' | ']' | '{' | '}'
            | '«' | '»' | '“' | '”' | '„' | '…'
    )
}

fn pieces(sentence: &str) -> Vec<Piece> {
    let base = sentence.as_ptr() as usize;
    sentence
        .split_whitespace()
        .map(|p| {
            let start = p.as_ptr() as usize - base;
            let left = p.trim_start_matches(is_punct);
            let word = left.trim_end_matches(is_punct);
            let word_start = start + (p.len() - left.len());
            Piece { start, end: start + p.len(), word_start, word_end: word_start + word.len() }
        })
        .collect()
}

/// Which piece the token at `position` belongs to. Counts like mtag's
/// tokenizer: a word is one token, and a single `.`, `?` or `!` after it is
/// one more.
fn piece_at_token(sentence: &str, pieces: &[Piece], position: usize) -> Option<usize> {
    let mut token = 0;
    for (i, p) in pieces.iter().enumerate() {
        let has_word = p.word_end > p.word_start;
        let tail = &sentence[p.word_end..p.end];
        if has_word {
            if token == position {
                return Some(i);
            }
            token += 1;
        }
        if matches!(tail, "." | "?" | "!") {
            token += 1;
        }
    }
    None
}

fn starts_uppercase(s: &str) -> bool {
    s.chars().next().map_or(false, char::is_uppercase)
}

fn capitalize(s: &str) -> String {
    let mut chars = s.chars();
    match chars.next() {
        Some(c) => c.to_uppercase().chain(chars).collect(),
        None => String::new(),
    }
}

/// The sentence with the suggestion applied, or `None` when the word is not in
/// it. `suggestion` is one alternative (no `|`).
pub fn apply_suggestion(
    sentence: &str,
    rule_name: &str,
    word: &str,
    position: usize,
    suggestion: &str,
) -> Option<String> {
    if let Some(full) = suggestion.strip_prefix(FULL_SENTENCE_PREFIX) {
        return Some(full.to_string());
    }

    let pieces = pieces(sentence);
    let text = |i: usize| &sentence[pieces[i].word_start..pieces[i].word_end];
    let lower = |i: usize| text(i).to_lowercase();
    let target = word.to_lowercase();

    // The position decides which one when a word stands there twice. Fall back
    // to the first match if the position does not point at the word.
    let at = piece_at_token(sentence, &pieces, position)
        .filter(|&i| lower(i) == target)
        .or_else(|| (0..pieces.len()).find(|&i| lower(i) == target))?;

    if suggestion == DELETE_SENTINEL {
        return Some(remove_piece(sentence, &pieces, at));
    }

    let (first, last) = replaced_range(sentence, &pieces, at, rule_name, &target, suggestion);
    let original = &sentence[pieces[first].word_start..pieces[last].word_end];
    let replacement = if starts_uppercase(original) {
        capitalize(suggestion)
    } else {
        suggestion.to_string()
    };
    Some(format!(
        "{}{}{}",
        &sentence[..pieces[first].word_start],
        replacement,
        &sentence[pieces[last].word_end..]
    ))
}

/// The pieces the suggestion stands for: the word alone, or the word and the
/// one next to it when the suggestion already contains that word.
fn replaced_range(
    sentence: &str,
    pieces: &[Piece],
    at: usize,
    rule_name: &str,
    target: &str,
    suggestion: &str,
) -> (usize, usize) {
    let suggestion = suggestion.to_lowercase();
    let may_join = JOINING_RULES.contains(&rule_name);
    // Only whitespace may stand between the two words.
    let word_beside = |a: usize, b: usize, wanted: usize| {
        (pieces[a].word_end == pieces[a].end && pieces[b].word_start == pieces[b].start)
            .then(|| sentence[pieces[wanted].word_start..pieces[wanted].word_end].to_lowercase())
    };

    if at + 1 < pieces.len() {
        if let Some(next) = word_beside(at, at + 1, at + 1).filter(|w| !w.is_empty()) {
            // "fot ball" → "fotball", also with a joining s, e or hyphen
            let joined = may_join && suggestion
                .strip_prefix(target)
                .and_then(|rest| rest.strip_suffix(next.as_str()))
                .map_or(false, |glue| matches!(glue, "" | "s" | "e" | "-"));
            // "vi går" → "går vi"
            let swapped = suggestion == format!("{next} {target}");
            if joined || swapped {
                return (at, at + 1);
            }
        }
    }
    if at > 0 && may_join {
        if let Some(previous) = word_beside(at - 1, at, at - 1).filter(|w| !w.is_empty()) {
            // "hver andre" → "hverandre"
            if suggestion == format!("{previous}{target}") {
                return (at - 1, at);
            }
        }
    }
    (at, at)
}

/// Remove one word and the space beside it. Punctuation after it moves to the
/// word before, and a new first word gets the capital letter.
fn remove_piece(sentence: &str, pieces: &[Piece], at: usize) -> String {
    let p = &pieces[at];
    let was_capital = at == 0 && starts_uppercase(&sentence[p.word_start..p.word_end]);
    let lead = &sentence[p.start..p.word_start];
    let tail = &sentence[p.word_end..p.end];

    if at + 1 == pieces.len() {
        let before = if at == 0 { &sentence[..p.start] } else { &sentence[..pieces[at - 1].end] };
        return format!("{before}{lead}{tail}{}", &sentence[p.end..]);
    }
    let next = &sentence[pieces[at + 1].start..];
    let next = if was_capital { capitalize(next) } else { next.to_string() };
    if tail.is_empty() || at == 0 {
        format!("{}{lead}{next}", &sentence[..p.start])
    } else {
        let before_end = pieces[at - 1].end;
        format!(
            "{}{tail}{}{lead}{next}",
            &sentence[..before_end],
            &sentence[before_end..p.start]
        )
    }
}

/// Which part of the sentence a correction changes, for the preview.
#[derive(Debug, PartialEq)]
pub struct Change {
    pub before: String,
    pub removed: String,
    pub added: String,
    pub after: String,
}

/// The words that differ between the sentence and its correction, with the
/// equal text around them. `None` when nothing changes.
pub fn change_between(sentence: &str, corrected: &str) -> Option<Change> {
    let (old, new) = (pieces(sentence), pieces(corrected));
    let old_text = |i: usize| &sentence[old[i].start..old[i].end];
    let new_text = |i: usize| &corrected[new[i].start..new[i].end];
    let shorter = old.len().min(new.len());
    let first = (0..shorter).take_while(|&i| old_text(i) == new_text(i)).count();
    if first == old.len() && first == new.len() {
        return None;
    }
    let same_end = (0..shorter - first)
        .take_while(|&i| old_text(old.len() - 1 - i) == new_text(new.len() - 1 - i))
        .count();
    let part = |text: &str, p: &[Piece]| {
        let end = p.len() - same_end;
        if first == end { String::new() } else { text[p[first].start..p[end - 1].end].to_string() }
    };
    let mut removed = part(sentence, &old);
    let mut added = part(corrected, &new);
    let mut after = (old.len() - same_end..old.len()).map(old_text).collect::<Vec<_>>().join(" ");
    // The full stop is not a part of the change: "hver andre." → "hverandre."
    let mut end_punctuation = String::new();
    while let (Some(a), Some(b)) = (removed.chars().last(), added.chars().last()) {
        if a != b || !is_punct(a) {
            break;
        }
        removed.pop();
        added.pop();
        end_punctuation.insert(0, a);
    }
    if !end_punctuation.is_empty() {
        after = if after.is_empty() { end_punctuation } else { format!("{end_punctuation} {after}") };
    }
    Some(Change {
        before: (0..first).map(old_text).collect::<Vec<_>>().join(" "),
        removed,
        added,
        after,
    })
}

/// `adjusted` is `sentence` with adjective endings changed to fit the article
/// ("et fin hus" → "et fint hus"). It is made without a dictionary and also
/// changes other words ("et glass vegg" → "et glasst vegg"), so keep only the
/// changes from one adjective form to another in front of a noun.
pub fn keep_adjective_changes(
    sentence: &str,
    adjusted: &str,
    is_adjective: impl Fn(&str) -> bool,
    is_noun: impl Fn(&str) -> bool,
) -> String {
    let (old, new) = (pieces(sentence), pieces(adjusted));
    if old.len() != new.len() {
        return sentence.to_string();
    }
    let mut result = String::new();
    let mut copied = 0;
    for i in 0..old.len() {
        let was = &sentence[old[i].word_start..old[i].word_end];
        let now = &adjusted[new[i].word_start..new[i].word_end];
        let before_noun = old.get(i + 1)
            .map_or(false, |n| is_noun(&sentence[n.word_start..n.word_end]));
        if was.to_lowercase() != now.to_lowercase() && before_noun && is_adjective(was) && is_adjective(now) {
            result.push_str(&sentence[copied..old[i].word_start]);
            result.push_str(now);
            copied = old[i].word_end;
        }
    }
    result.push_str(&sentence[copied..]);
    result
}

/// "en glass vegg" is reported twice: "en" does not fit "glass", and "glass
/// vegg" is one word. Only the second is the real mistake, so the article comes
/// after a split word that stands right behind it (also with an adjective
/// between them).
pub fn article_waits_for_split_word(rule: &str, position: usize, others: &[(&str, usize)]) -> bool {
    rule == "artikkel_kjoenn"
        && others.iter().any(|&(other, at)| {
            other == "saerskrivingsfeil" && at > position && at <= position + 2
        })
}

/// The suggestion as shown to the pupil.
pub fn display_suggestion(suggestion: &str) -> &str {
    if suggestion == DELETE_SENTINEL {
        ""
    } else {
        suggestion.strip_prefix(FULL_SENTENCE_PREFIX).unwrap_or(suggestion)
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    fn fix(sentence: &str, word: &str, position: usize, suggestion: &str) -> String {
        fix_rule("", sentence, word, position, suggestion)
    }

    fn fix_rule(rule: &str, sentence: &str, word: &str, position: usize, suggestion: &str) -> String {
        apply_suggestion(sentence, rule, word, position, suggestion).expect("word is in the sentence")
    }

    #[test]
    fn replaces_one_word_and_keeps_punctuation_and_spacing() {
        assert_eq!(fix("Eg har eit bil.", "eit", 2, "ein"), "Eg har ein bil.");
        assert_eq!(fix("Hun så «hus», ja", "hus", 2, "huset"), "Hun så «huset», ja");
        assert_eq!(fix("Han  kan gikk.", "gikk", 2, "gå"), "Han  kan gå.");
    }

    #[test]
    fn joins_two_words() {
        assert_eq!(fix_rule("saerskrivingsfeil", "Eg spelar fot ball.", "fot", 2, "fotball"), "Eg spelar fotball.");
        assert_eq!(fix_rule("saerskrivingsfeil", "Et natur fag her", "natur", 1, "naturfag"), "Et naturfag her");
        assert_eq!(fix_rule("saerskrivingsfeil", "En arbeid dag.", "arbeid", 1, "arbeidsdag"), "En arbeidsdag.");
        assert_eq!(fix_rule("hverandre_feil", "Vi hjelper hver andre.", "andre", 3, "hverandre"), "Vi hjelper hverandre.");
        assert_eq!(fix_rule("hverandre_feil", "Dei liker kvar andre", "andre", 3, "kvarandre"), "Dei liker kvarandre");
    }

    #[test]
    fn does_not_join_across_punctuation() {
        assert_eq!(fix_rule("saerskrivingsfeil", "Eg har fot, ball", "fot", 2, "fotball"), "Eg har fotball, ball");
    }

    #[test]
    fn keeps_the_next_word_when_the_rule_is_not_about_joining() {
        assert_eq!(
            fix_rule("flertall_entall", "Mange tallerken er vasket", "tallerken", 1, "tallerkener"),
            "Mange tallerkener er vasket"
        );
    }

    #[test]
    fn swaps_subject_and_verb() {
        assert_eq!(fix("I går vi gikk på kino", "vi", 2, "gikk vi"), "I går gikk vi på kino");
        assert_eq!(fix("No vi skal.", "vi", 1, "skal vi"), "No skal vi.");
    }

    #[test]
    fn adds_a_word_after_the_word() {
        assert_eq!(fix("Vi prøver gjøre det", "prøver", 1, "prøver å"), "Vi prøver å gjøre det");
    }

    #[test]
    fn uses_the_position_when_the_word_stands_there_twice() {
        assert_eq!(fix("Han er så stor så han ser.", "så", 4, "at"), "Han er så stor at han ser.");
        // The full stop counts as a token of its own.
        assert_eq!(fix("Hun så. Hun så ut.", "så", 4, "ser"), "Hun så. Hun ser ut.");
        assert_eq!(
            fix("Ho sa at eg kom fordi at det regna.", "at", 6, DELETE_SENTINEL),
            "Ho sa at eg kom fordi det regna."
        );
    }

    #[test]
    fn falls_back_to_the_first_match() {
        assert_eq!(fix("Eg har eit bil.", "eit", 9, "ein"), "Eg har ein bil.");
        assert_eq!(apply_suggestion("Eg har bil.", "", "ble", 1, "blitt"), None);
    }

    #[test]
    fn keeps_the_capital_letter() {
        assert_eq!(fix("Denne bøkene er tunge.", "denne", 0, "desse"), "Desse bøkene er tunge.");
        assert_eq!(fix("Åt eg", "åt", 0, "et"), "Et eg");
        assert_eq!(fix_rule("saerskrivingsfeil", "Fot ball er gøy", "fot", 0, "fotball"), "Fotball er gøy");
        assert_eq!(fix("Er han går.", "er", 0, DELETE_SENTINEL), "Han går.");
    }

    #[test]
    fn removes_a_word() {
        assert_eq!(fix("Eg kan å symje.", "å", 2, DELETE_SENTINEL), "Eg kan symje.");
        assert_eq!(fix("Han gjekk heim heim.", "heim", 3, DELETE_SENTINEL), "Han gjekk heim.");
        assert_eq!(fix("Ja mer, takk", "mer", 1, DELETE_SENTINEL), "Ja, takk");
    }

    #[test]
    fn uses_a_whole_sentence() {
        assert_eq!(fix("Gjerne vi går.", "gjerne", 0, "FULL:Vi går gjerne."), "Vi går gjerne.");
        assert_eq!(display_suggestion("FULL:Vi går gjerne."), "Vi går gjerne.");
        assert_eq!(display_suggestion(DELETE_SENTINEL), "");
    }

    fn change(sentence: &str, corrected: &str) -> [String; 4] {
        let c = change_between(sentence, corrected).expect("something changes");
        [c.before, c.removed, c.added, c.after]
    }

    #[test]
    fn preview_shows_the_words_that_change() {
        assert_eq!(change("I går vi gikk på kino.", "I går gikk vi på kino."), ["I går", "vi gikk", "gikk vi", "på kino."]);
        assert_eq!(change("Det var så kaldt så vi frøs.", "Det var så kaldt at vi frøs."), ["Det var så kaldt", "så", "at", "vi frøs."]);
        assert_eq!(change("Vi hjelper hver andre.", "Vi hjelper hverandre."), ["Vi hjelper", "hver andre", "hverandre", "."]);
        assert_eq!(change("Hvilken barn er ditt?", "Hvilket barn er ditt?"), ["", "Hvilken", "Hvilket", "barn er ditt?"]);
        assert_eq!(change("Hun har en fin hus.", "Hun har et fint hus."), ["Hun har", "en fin", "et fint", "hus."]);
        assert_eq!(change("Eg kom fordi at det regna.", "Eg kom fordi det regna."), ["Eg kom fordi", "at", "", "det regna."]);
        assert_eq!(change("Vi prøver gjøre det", "Vi prøver å gjøre det"), ["Vi prøver", "", "å", "gjøre det"]);
        assert_eq!(change("Han kom kom.", "Han kom."), ["Han", "kom", "", "kom."]);
        assert_eq!(change_between("Likt.", "Likt."), None);
    }

    #[test]
    fn only_adjectives_get_a_new_ending() {
        let adjective = |w: &str| ["fin", "fint", "hel", "helt", "ny"].contains(&w.to_lowercase().as_str());
        let noun = |w: &str| ["hus", "vegg", "bil"].contains(&w);
        let keep = |a: &str, b: &str| keep_adjective_changes(a, b, adjective, noun);
        assert_eq!(keep("Hun har et  fin hus.", "Hun har et fint hus."), "Hun har et  fint hus.");
        assert_eq!(keep("Vi kjøpte et glass vegg i går.", "Vi kjøpte et glasst vegg i går."), "Vi kjøpte et glass vegg i går.");
        // "helt" stands to "ny" here.
        assert_eq!(keep("Han har en helt ny bil.", "Han har en hel ny bil."), "Han har en helt ny bil.");
    }

    #[test]
    fn split_word_comes_before_the_article() {
        let errors = [("artikkel_kjoenn", 2), ("saerskrivingsfeil", 3)];
        assert!(article_waits_for_split_word("artikkel_kjoenn", 2, &errors));
        assert!(!article_waits_for_split_word("saerskrivingsfeil", 3, &errors));
        assert!(!article_waits_for_split_word("artikkel_kjoenn", 5, &errors));
    }
}
