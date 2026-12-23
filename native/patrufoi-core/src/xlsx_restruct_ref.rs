//! Mutarea referințelor și a zonelor la inserări/ștergeri de rânduri și coloane și la modificări de foi.
//! Pentru formule, regulile sunt exact cele din `sheet-formula-refs.ts`; cazurile comune sunt în
//! `tests/fixtures/xlsx-structure-cases.json`.

use crate::xlsx_patch_formula::column_letters;

pub const MAX_ROWS: u32 = 1_048_576;
pub const MAX_COLS: u32 = 16_384;

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum Axis {
    Row,
    Col,
}

impl Axis {
    pub fn max(self) -> u32 {
        match self {
            Axis::Row => MAX_ROWS,
            Axis::Col => MAX_COLS,
        }
    }
}

#[derive(Debug, Clone, Copy)]
pub struct Op {
    pub axis: Axis,
    pub insert: bool,
    pub index: u32,
    pub count: u32,
}

impl Op {
    /// Unde ajunge poziția `v`; `None` = ștearsă sau împinsă în afara foii.
    pub fn point(&self, v: u32) -> Option<u32> {
        if self.insert {
            let next = if v >= self.index { v.saturating_add(self.count) } else { v };
            (next < self.axis.max()).then_some(next)
        } else if v < self.index {
            Some(v)
        } else if v < self.index + self.count {
            None
        } else {
            Some(v - self.count)
        }
    }

    /// Un interval (capete incluse, `lo <= hi`): se întinde sau se micșorează.
    pub fn span(&self, lo: u32, hi: u32) -> Option<(u32, u32)> {
        let last = self.index + self.count - 1;
        if self.insert {
            let next_lo = if lo >= self.index { lo.saturating_add(self.count) } else { lo };
            let next_hi = if hi >= self.index { hi.saturating_add(self.count) } else { hi };
            (next_lo < self.axis.max()).then(|| (next_lo, next_hi.min(self.axis.max() - 1)))
        } else {
            if lo >= self.index && hi <= last {
                return None;
            }
            let next_lo = if lo > last { lo - self.count } else { lo.min(self.index) };
            let next_hi = if hi > last {
                hi - self.count
            } else if hi >= self.index {
                self.index - 1
            } else {
                hi
            };
            Some((next_lo, next_hi))
        }
    }

    /// De unde a venit poziția `v`; `None` = rând sau coloană inserată.
    fn source(&self, v: u32) -> Option<u32> {
        if !self.insert {
            Some(if v >= self.index { v + self.count } else { v })
        } else if v < self.index {
            Some(v)
        } else if v < self.index + self.count {
            None
        } else {
            Some(v - self.count)
        }
    }
}

pub fn map_point(ops: &[Op], axis: Axis, mut v: u32) -> Option<u32> {
    for op in ops.iter().filter(|o| o.axis == axis) {
        v = op.point(v)?;
    }
    Some(v)
}

/// Ca `map_point`, pentru o zonă din foaie: cea care ține de la primul la ultimul rând rămâne așa.
pub fn map_span(ops: &[Op], axis: Axis, mut lo: u32, mut hi: u32) -> Option<(u32, u32)> {
    if lo == 0 && hi == axis.max() - 1 {
        return Some((lo, hi));
    }
    for op in ops.iter().filter(|o| o.axis == axis) {
        (lo, hi) = op.span(lo, hi)?;
    }
    Some((lo, hi))
}

pub fn source_point(ops: &[Op], axis: Axis, mut v: u32) -> Option<u32> {
    for op in ops.iter().rev().filter(|o| o.axis == axis) {
        v = op.source(v)?;
    }
    Some(v)
}

/// Ce se întâmplă cu o foaie de la deschidere.
#[derive(Debug, Clone, Default)]
pub struct SheetChange {
    pub name: String,
    pub new_name: Option<String>,
    pub ops: Vec<Op>,
    pub removed: bool,
}

#[derive(Debug, Default)]
pub struct Changes {
    /// În ordinea filelor din fișierul original.
    pub sheets: Vec<SheetChange>,
    /// Foi adăugate sau mutate: contează doar pentru referințele 3D.
    pub reordered: bool,
}

impl Changes {
    /// Se schimbă vreo formulă?
    pub fn touches_formulas(&self) -> bool {
        self.reordered || self.sheets.iter().any(|s| s.removed || s.new_name.is_some() || !s.ops.is_empty())
    }

    pub fn find(&self, name: &str) -> Option<usize> {
        let low = name.to_lowercase();
        self.sheets.iter().position(|s| s.name.to_lowercase() == low)
    }

    /// Formula (fără `=`) după toate modificările; `None` = neatinsă. `home` = foaia formulei.
    /// `keep_prefix`: `Foaie!#REF!` în loc de `#REF!` (nume definite, grafice, formatări).
    pub fn rewrite(&self, formula: &str, home: Option<usize>, keep_prefix: bool) -> Result<Option<String>, String> {
        if !self.touches_formulas() {
            return Ok(None);
        }
        let chars: Vec<char> = formula.chars().collect();
        let mut out = String::with_capacity(formula.len());
        let mut i = 0;
        let text = |a: usize, b: usize| chars[a..b].iter().collect::<String>();
        while i < chars.len() {
            let ch = chars[i];
            let copy_to;
            if ch == '"' {
                copy_to = quoted_end(&chars, i, '"');
            } else if ch == '#' {
                let len = error_len(&chars[i..]);
                let mut end = i + len.max(1);
                // `#REF!A1`: ce urmează unei erori nu mai e referință vie.
                if len == 5 && matches!(chars.get(i + 1), Some('R' | 'r')) {
                    end += read_ref(&chars[end..]).map_or(0, |r| r.len);
                }
                copy_to = end;
            } else if ch == '[' {
                let mut end = bracket_end(&chars, i);
                if let Some(tail) = external_tail(&chars[end..]) {
                    end += tail;
                    end += read_ref(&chars[end..]).map_or(0, |r| r.len);
                }
                copy_to = end;
            } else if ch == '\'' {
                let end = quoted_end(&chars, i, '\'');
                if chars.get(end) != Some(&'!') {
                    copy_to = end;
                } else {
                    let name = text(i + 1, end.saturating_sub(1).max(i + 1)).replace("''", "'");
                    let names: Vec<String> = if name.contains('[') {
                        Vec::new()
                    } else {
                        name.split(':').map(str::to_string).collect()
                    };
                    i = self.prefixed(&chars, i, end + 1, &names, keep_prefix, &mut out)?;
                    continue;
                }
            } else if let Some((first, second, len)) = span_prefix(&chars[i..]) {
                i = self.prefixed(&chars, i, i + len, &[first, second], keep_prefix, &mut out)?;
                continue;
            } else {
                let len = word_len(&chars[i..]);
                if len == 0 {
                    copy_to = i + 1;
                } else if chars.get(i + len) == Some(&'!') {
                    let name = text(i, i + len);
                    i = self.prefixed(&chars, i, i + len + 1, &[name], keep_prefix, &mut out)?;
                    continue;
                } else if let Some(r) = read_ref(&chars[i..]) {
                    match home.map(|h| &self.sheets[h]).and_then(|s| r.shifted(&s.ops)) {
                        Some(moved) => out.push_str(&moved),
                        None => out.push_str(&text(i, i + r.len)),
                    }
                    i += r.len;
                    continue;
                } else {
                    copy_to = i + len;
                }
            }
            let copy_to = copy_to.min(chars.len());
            out.extend(&chars[i..copy_to]);
            i = copy_to;
        }
        Ok((out != formula).then_some(out))
    }

    /// O referință cu prefix de foaie (`names` gol = alt registru); întoarce unde se reia.
    fn prefixed(
        &self,
        chars: &[char],
        start: usize,
        after: usize,
        names: &[String],
        keep_prefix: bool,
        out: &mut String,
    ) -> Result<usize, String> {
        let prefix: String = chars[start..after].iter().collect();
        let found = read_ref(&chars[after..]);
        let len = found.as_ref().map_or_else(|| word_len(&chars[after..]), |r| r.len);
        let end = after + len;
        let body: String = chars[after..end].iter().collect();
        let copy = |out: &mut String| {
            out.push_str(&prefix);
            out.push_str(&body);
        };
        let indexes: Vec<Option<usize>> = names.iter().map(|n| self.find(n)).collect();
        match names.len() {
            0 => copy(out),
            1 => {
                let Some(sheet) = indexes[0].map(|i| &self.sheets[i]) else {
                    copy(out);
                    return Ok(end);
                };
                if sheet.removed {
                    out.push_str("#REF!");
                    // `Foaie!#REF!`: eroarea de după prefix dispare și ea.
                    let extra = if len == 0 { error_len(&chars[end..]) } else { 0 };
                    return Ok(end + extra);
                }
                let prefix = sheet.new_name.as_deref().map_or_else(|| prefix.clone(), sheet_prefix);
                match found.and_then(|r| r.shifted(&sheet.ops)) {
                    Some(moved) if moved == "#REF!" => {
                        if keep_prefix {
                            out.push_str(&prefix);
                        }
                        out.push_str(&moved);
                    }
                    Some(moved) => {
                        out.push_str(&prefix);
                        out.push_str(&moved);
                    }
                    None => {
                        out.push_str(&prefix);
                        out.push_str(&body);
                    }
                }
            }
            _ => {
                // 3D: `Foaie1:Foaie3!A1`.
                if let [Some(a), Some(b)] = indexes[..] {
                    let range = &self.sheets[a.min(b)..=a.max(b)];
                    if self.reordered || range.iter().any(|s| s.removed || !s.ops.is_empty()) {
                        return Err("referință 3D peste o foaie modificată".into());
                    }
                } else if self.sheets.iter().any(|s| s.removed || !s.ops.is_empty()) {
                    return Err("referință 3D neclară".into());
                }
                let renamed: Vec<String> = names
                    .iter()
                    .zip(&indexes)
                    .map(|(n, i)| i.and_then(|i| self.sheets[i].new_name.clone()).unwrap_or_else(|| n.clone()))
                    .collect();
                if renamed == names {
                    copy(out);
                } else {
                    if renamed.iter().any(|n| sheet_prefix(n).starts_with('\'')) {
                        let joined: Vec<String> = renamed.iter().map(|n| n.replace('\'', "''")).collect();
                        out.push_str(&format!("'{}'!", joined.join(":")));
                    } else {
                        out.push_str(&format!("{}!", renamed.join(":")));
                    }
                    out.push_str(&body);
                }
            }
        }
        Ok(end)
    }
}

fn word_start(c: char) -> bool {
    c.is_alphabetic() || c == '_'
}

fn name_char(c: char) -> bool {
    c.is_alphanumeric() || matches!(c, '_' | '.')
}

fn word_char(c: char) -> bool {
    name_char(c) || matches!(c, '$' | '\\' | '?')
}

fn word_len(s: &[char]) -> usize {
    s.iter().take_while(|&&c| word_char(c)).count()
}

/// Ca `formatSheetPrefix` din aplicație.
pub fn sheet_prefix(name: &str) -> String {
    let letters = name.chars().take_while(char::is_ascii_alphabetic).count();
    let rest: String = name.chars().skip(letters).collect();
    let cell_like = (1..=3).contains(&letters) && !rest.is_empty() && rest.bytes().all(|b| b.is_ascii_digit());
    let upper = name.to_uppercase();
    let r1c1 = {
        let digits = |s: &str| s.trim_start_matches(|c: char| c.is_ascii_digit()).to_string();
        let mut rest = upper.clone();
        if let Some(r) = rest.strip_prefix('R') {
            rest = digits(r);
        }
        if let Some(c) = rest.strip_prefix('C') {
            rest = digits(c);
        }
        !name.is_empty() && rest.is_empty()
    };
    let plain = name.chars().next().is_some_and(word_start)
        && name.chars().all(name_char)
        && !cell_like
        && !r1c1
        && upper != "TRUE"
        && upper != "FALSE";
    if plain {
        format!("{name}!")
    } else {
        format!("'{}'!", name.replace('\'', "''"))
    }
}

fn quoted_end(s: &[char], start: usize, quote: char) -> usize {
    let mut i = start + 1;
    while i < s.len() {
        if s[i] != quote {
            i += 1;
        } else if s.get(i + 1) == Some(&quote) {
            i += 2;
        } else {
            return i + 1;
        }
    }
    s.len()
}

fn bracket_end(s: &[char], start: usize) -> usize {
    let mut depth = 0usize;
    let mut i = start;
    while i < s.len() {
        match s[i] {
            '\'' if depth > 0 => i += 1,
            '[' => depth += 1,
            ']' => {
                depth = depth.saturating_sub(1);
                if depth == 0 {
                    return i + 1;
                }
            }
            _ => {}
        }
        i += 1;
    }
    s.len()
}

const ERRORS: [&str; 9] =
    ["#REF!", "#N/A", "#NAME?", "#DIV/0!", "#VALUE!", "#NUM!", "#NULL!", "#SPILL!", "#CALC!"];

fn error_len(s: &[char]) -> usize {
    ERRORS
        .iter()
        .find(|e| s.len() >= e.len() && e.chars().zip(s).all(|(a, b)| a == b.to_ascii_uppercase()))
        .map_or(0, |e| e.len())
}

/// `[1]Foaie!`: ce urmează unei paranteze pătrate când e legătură în alt registru.
fn external_tail(s: &[char]) -> Option<usize> {
    let mut i = s.iter().take_while(|&&c| name_char(c)).count();
    if s.get(i) == Some(&':') {
        let n = s[i + 1..].iter().take_while(|&&c| name_char(c)).count();
        if n > 0 {
            i += n + 1;
        }
    }
    (s.get(i) == Some(&'!')).then_some(i + 1)
}

/// `Foaie1:Foaie3!`.
fn span_prefix(s: &[char]) -> Option<(String, String, usize)> {
    let name = |from: usize| {
        s.get(from).filter(|&&c| word_start(c))?;
        Some(from + s[from..].iter().take_while(|&&c| name_char(c)).count())
    };
    let a = name(0)?;
    if s.get(a) != Some(&':') {
        return None;
    }
    let b = name(a + 1)?;
    (s.get(b) == Some(&'!')).then(|| (s[..a].iter().collect(), s[a + 1..b].iter().collect(), b + 1))
}

/// Un capăt de referință; `col`/`row` lipsesc la rândurile, respectiv coloanele întregi.
#[derive(Clone, Copy)]
struct End {
    col: Option<(bool, u32)>,
    row: Option<(bool, u32)>,
}

impl End {
    fn text(&self) -> String {
        let dollar = |abs: bool| if abs { "$" } else { "" };
        let col = self.col.map(|(abs, c)| format!("{}{}", dollar(abs), column_letters(c))).unwrap_or_default();
        let row = self.row.map(|(abs, r)| format!("{}{}", dollar(abs), r + 1)).unwrap_or_default();
        col + &row
    }

    fn get(&self, axis: Axis) -> Option<u32> {
        match axis {
            Axis::Row => self.row.map(|r| r.1),
            Axis::Col => self.col.map(|c| c.1),
        }
    }

    fn set(&mut self, axis: Axis, v: u32) {
        let part = match axis {
            Axis::Row => &mut self.row,
            Axis::Col => &mut self.col,
        };
        if let Some(p) = part {
            p.1 = v;
        }
    }
}

struct Ref {
    len: usize,
    ends: [End; 2],
    count: usize,
}

impl Ref {
    /// Textul nou după operații, `#REF!`, sau `None` dacă nu se mișcă nimic.
    fn shifted(&self, ops: &[Op]) -> Option<String> {
        let mut ends = self.ends;
        let mut moved = false;
        for op in ops {
            let Some(a) = ends[0].get(op.axis) else { continue };
            if self.count == 1 {
                match op.point(a) {
                    Some(v) => {
                        moved |= v != a;
                        ends[0].set(op.axis, v);
                    }
                    None => return Some("#REF!".into()),
                }
                continue;
            }
            let Some(b) = ends[1].get(op.axis) else { continue };
            let low = usize::from(b < a);
            let (lo, hi) = (a.min(b), a.max(b));
            let Some((next_lo, next_hi)) = op.span(lo, hi) else { return Some("#REF!".into()) };
            moved |= (next_lo, next_hi) != (lo, hi);
            ends[low].set(op.axis, next_lo);
            ends[1 - low].set(op.axis, next_hi);
        }
        moved.then(|| ends[..self.count].iter().map(End::text).collect::<Vec<_>>().join(":"))
    }
}

/// `$?` + 1–3 litere; (absolut, coloană), lungimea. `None` în afara foii.
fn read_col(s: &[char]) -> Option<((bool, u32), usize)> {
    let abs = s.first() == Some(&'$');
    let at = usize::from(abs);
    let n = s.get(at..)?.iter().take_while(|c| c.is_ascii_alphabetic()).count();
    if !(1..=3).contains(&n) {
        return None;
    }
    let col = s[at..at + n].iter().fold(0u32, |v, c| v * 26 + (c.to_ascii_uppercase() as u32 - 'A' as u32 + 1));
    (col <= MAX_COLS).then(|| ((abs, col - 1), at + n))
}

fn read_row(s: &[char]) -> Option<((bool, u32), usize)> {
    let abs = s.first() == Some(&'$');
    let at = usize::from(abs);
    let n = s.get(at..)?.iter().take_while(|c| c.is_ascii_digit()).count();
    if !(1..=7).contains(&n) {
        return None;
    }
    let row = s[at..at + n].iter().fold(0u32, |v, c| v * 10 + (*c as u32 - '0' as u32));
    (1..=MAX_ROWS).contains(&row).then(|| ((abs, row - 1), at + n))
}

fn read_end(s: &[char], col: bool, row: bool) -> Option<(End, usize)> {
    let mut end = End { col: None, row: None };
    let mut at = 0;
    if col {
        let (c, n) = read_col(s)?;
        end.col = Some(c);
        at += n;
    }
    if row {
        let (r, n) = read_row(&s[at..])?;
        end.row = Some(r);
        at += n;
    }
    Some((end, at))
}

/// O referință la începutul lui `s`: `A1:B2`, `A:C`, `1:3` sau `A1`.
fn read_ref(s: &[char]) -> Option<Ref> {
    let bounded =
        |at: usize| !s.get(at).is_some_and(|&c| name_char(c) || matches!(c, '$' | '(' | '[' | '!'));
    for (col, row) in [(true, true), (true, false), (false, true)] {
        let Some((a, n)) = read_end(s, col, row) else { continue };
        if s.get(n) != Some(&':') {
            continue;
        }
        let Some((b, m)) = read_end(&s[n + 1..], col, row) else { continue };
        let len = n + 1 + m;
        if bounded(len) {
            return Some(Ref { len, ends: [a, b], count: 2 });
        }
    }
    let (a, len) = read_end(s, true, true)?;
    bounded(len).then_some(Ref { len, ends: [a, a], count: 1 })
}

#[cfg(test)]
mod tests {
    use super::*;
    use serde_json::Value;

    fn change(name: &str) -> SheetChange {
        SheetChange { name: name.into(), ..SheetChange::default() }
    }

    fn op(value: &Value) -> Op {
        Op {
            axis: if value["axis"] == "row" { Axis::Row } else { Axis::Col },
            insert: value["kind"] == "insert",
            index: value["index"].as_u64().unwrap() as u32,
            count: value["count"].as_u64().unwrap() as u32,
        }
    }

    /// Aceleași cazuri ca vitest; fișierul îl ține aplicația.
    #[test]
    fn shared_structure_cases_match_the_application() {
        let path = concat!(env!("CARGO_MANIFEST_DIR"), "/../../tests/fixtures/xlsx-structure-cases.json");
        let cases: Vec<Value> = serde_json::from_str(&std::fs::read_to_string(path).unwrap()).unwrap();
        assert!(cases.len() >= 60, "{}", cases.len());
        let mut wrong = Vec::new();
        for case in &cases {
            let text = |v: &Value| v.as_str().unwrap().to_string();
            let formula = text(&case["formula"]);
            let home = text(&case["formulaSheet"]);
            let target = case["changedSheet"]
                .as_str()
                .or_else(|| case["rename"]["old"].as_str())
                .or_else(|| case["remove"].as_str())
                .unwrap()
                .to_string();
            let mut sheets = vec![change(&home)];
            if !target.eq_ignore_ascii_case(&home) {
                sheets.push(change(&target));
            }
            let changed = sheets.len() - 1;
            if case["op"].is_object() {
                sheets[changed].ops = vec![op(&case["op"])];
            } else if case["rename"].is_object() {
                sheets[changed].new_name = Some(text(&case["rename"]["new"]));
            } else {
                sheets[changed].removed = true;
            }
            let changes = Changes { sheets, reordered: false };
            let got = changes.rewrite(&formula[1..], Some(0), false).unwrap();
            let got = got.map_or_else(|| formula.clone(), |g| format!("={g}"));
            if got != case["expected"].as_str().unwrap() {
                wrong.push(format!("{formula} -> {got}, așteptat {}", case["expected"]));
            }
        }
        assert!(wrong.is_empty(), "{}", wrong.join("\n"));
    }

    #[test]
    fn three_d_references_are_refused_only_when_in_play() {
        let mut changes = Changes {
            sheets: vec![change("S1"), change("S2"), change("S3"), change("Alta")],
            reordered: false,
        };
        let row = Op { axis: Axis::Row, insert: true, index: 0, count: 1 };
        changes.sheets[3].ops = vec![row];
        assert_eq!(changes.rewrite("SUM(S1:S3!A1)", Some(3), false), Ok(None));
        changes.sheets[1].ops = vec![row];
        assert!(changes.rewrite("SUM(S1:S3!A1)", Some(3), false).is_err());
        assert!(changes.rewrite("SUM('S1:S3'!A1)", Some(3), false).is_err());
    }

    #[test]
    fn removed_and_full_areas() {
        let row = Op { axis: Axis::Row, insert: false, index: 1, count: 2 };
        assert_eq!(map_span(&[row], Axis::Row, 0, MAX_ROWS - 1), Some((0, MAX_ROWS - 1)));
        assert_eq!(map_span(&[row], Axis::Row, 1, 2), None);
        assert_eq!(map_span(&[row], Axis::Row, 0, 5), Some((0, 3)));
        assert_eq!(source_point(&[row], Axis::Row, 1), Some(3));
        let mut changes = Changes { sheets: vec![change("A"), change("B")], reordered: false };
        changes.sheets[1].ops = vec![row];
        assert_eq!(changes.rewrite("B!A2", Some(0), true).unwrap().as_deref(), Some("B!#REF!"));
        assert_eq!(changes.rewrite("B!A2", Some(0), false).unwrap().as_deref(), Some("#REF!"));
    }
}
