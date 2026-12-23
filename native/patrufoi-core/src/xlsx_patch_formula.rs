//! Formulele la petic: transformările scriitorului, verificarea înainte de scriere și
//! mutarea referințelor relative când o formulă partajată se desface.

use crate::xlsx_formula_excel as excel;
use crate::xlsx_patch_xml::Doc;
use rust_xlsxwriter::Workbook;
use std::collections::HashMap;
use std::io::{Cursor, Read as _};
use zip::ZipArchive;

const MAX_ROWS: i64 = 1_048_576;
const MAX_COLS: i64 = 16_384;
const MAX_FORMULA_CHARS: usize = 8_192;

/// Forma din `<f>` (deja escapată XML) pentru fiecare formulă, scrisă chiar de `rust_xlsxwriter`,
/// ca `xlsx patch` și `xlsx write` să dea același lucru (`_xlfn.` etc.).
pub fn as_written(formulas: &[&str]) -> Result<Vec<String>, String> {
    written(formulas)?
        .into_iter()
        .map(|(text, array)| if array { Err("formulă matrice sau dinamică".into()) } else { Ok(text) })
        .collect()
}

/// Ce citește calamine după ce `xlsx write` scrie formulele (și pe cele dinamice), fără `=`.
pub fn as_read(formulas: &[&str]) -> Result<Vec<String>, String> {
    let entities = [("&lt;", "<"), ("&gt;", ">"), ("&quot;", "\""), ("&apos;", "'"), ("&amp;", "&")];
    Ok(written(formulas)?
        .into_iter()
        .map(|(text, _)| entities.iter().fold(text, |t, (from, to)| t.replace(from, to)))
        .collect())
}

/// Textul fiecărei formule și dacă a ieșit formulă matrice.
fn written(formulas: &[&str]) -> Result<Vec<(String, bool)>, String> {
    if formulas.is_empty() {
        return Ok(Vec::new());
    }
    let mut workbook = Workbook::new();
    let sheet = workbook.add_worksheet();
    for (row, formula) in formulas.iter().enumerate() {
        sheet
            .write_formula(row as u32, 0, crate::xlsx_ops::new_formula(formula))
            .map_err(|e| format!("formulă refuzată de scriitor: {e}"))?;
    }
    let bytes = workbook.save_to_buffer().map_err(|e| format!("formule nescrise: {e}"))?;
    let mut archive = ZipArchive::new(Cursor::new(bytes)).map_err(|e| e.to_string())?;
    let mut xml = Vec::new();
    archive
        .by_name("xl/worksheets/sheet1.xml")
        .map_err(|e| e.to_string())?
        .read_to_end(&mut xml)
        .map_err(|e| e.to_string())?;
    let doc = Doc::parse(&xml)?;
    let data = doc.root.child("sheetData").ok_or("foaie temporară fără date")?;
    let mut out = Vec::new();
    for row in data.all("row") {
        for cell in row.all("c") {
            let f = cell.child("f").ok_or("formulă temporară lipsă")?;
            out.push((doc.inner(f).trim_end().to_string(), doc.attr(f, "t").is_some()));
        }
    }
    if out.len() != formulas.len() {
        return Err("formule pierdute la scriere".into());
    }
    Ok(out)
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum Kind {
    Str,
    Error,
    Number,
    Word,
    Quoted,
    Bracket,
    Bang,
    Open,
    Close,
    BraceOpen,
    BraceClose,
    Comma,
    Semi,
    Op,
}

#[derive(Debug, Clone, Copy)]
pub(crate) struct Tok {
    pub(crate) kind: Kind,
    pub(crate) start: usize,
    pub(crate) end: usize,
    pub(crate) space_before: bool,
}

fn is_word_char(c: char) -> bool {
    c.is_alphanumeric() || matches!(c, '_' | '.' | '$' | '\\' | '?')
}

const ERRORS: [&str; 10] =
    ["#REF!", "#N/A", "#DIV/0!", "#VALUE!", "#NAME?", "#NUM!", "#NULL!", "#GETTING_DATA", "#SPILL!", "#CALC!"];

pub(crate) fn tokenize(f: &str) -> Result<Vec<Tok>, Fail> {
    let mut out = Vec::new();
    let mut i = 0;
    let mut space = false;
    while i < f.len() {
        let rest = &f[i..];
        let c = rest.chars().next().unwrap();
        let start = i;
        let kind = match c {
            ' ' | '\n' | '\r' | '\t' => {
                space = true;
                i += 1;
                continue;
            }
            '"' | '\'' => {
                i += 1;
                loop {
                    let at = f[i..].find(c).ok_or_else(|| broken("ghilimele neînchise"))?;
                    i += at + 1;
                    if f[i..].starts_with(c) {
                        i += 1;
                    } else {
                        break;
                    }
                }
                if c == '"' { Kind::Str } else { Kind::Quoted }
            }
            '[' => {
                let mut depth = 0;
                loop {
                    let ch = f[i..].chars().next().ok_or_else(|| broken("paranteză pătrată neînchisă"))?;
                    i += ch.len_utf8();
                    match ch {
                        '\'' => i += f[i..].chars().next().map_or(0, char::len_utf8),
                        '[' => depth += 1,
                        ']' => {
                            depth -= 1;
                            if depth == 0 {
                                break;
                            }
                        }
                        _ => {}
                    }
                }
                Kind::Bracket
            }
            '#' => match ERRORS.iter().find(|e| rest.get(..e.len()).is_some_and(|s| s.eq_ignore_ascii_case(e))) {
                Some(e) => {
                    i += e.len();
                    Kind::Error
                }
                None => {
                    i += 1;
                    Kind::Op
                }
            },
            '(' | ')' | '{' | '}' | ',' | ';' | '!' => {
                i += 1;
                match c {
                    '(' => Kind::Open,
                    ')' => Kind::Close,
                    '{' => Kind::BraceOpen,
                    '}' => Kind::BraceClose,
                    ',' => Kind::Comma,
                    ';' => Kind::Semi,
                    _ => Kind::Bang,
                }
            }
            '<' | '>' => {
                i += 1;
                if f[i..].starts_with('=') || (c == '<' && f[i..].starts_with('>')) {
                    i += 1;
                }
                Kind::Op
            }
            '+' | '-' | '*' | '/' | '^' | '&' | '=' | ':' | '%' | '@' => {
                i += 1;
                Kind::Op
            }
            _ if c.is_ascii_digit() || (c == '.' && rest[1..].starts_with(|d: char| d.is_ascii_digit())) => {
                let digits = |i: &mut usize| {
                    while f[*i..].starts_with(|d: char| d.is_ascii_digit()) {
                        *i += 1;
                    }
                };
                digits(&mut i);
                if f[i..].starts_with('.') {
                    i += 1;
                    digits(&mut i);
                }
                if f[i..].starts_with(['e', 'E']) {
                    let mut j = i + 1;
                    if f[j..].starts_with(['+', '-']) {
                        j += 1;
                    }
                    if f[j..].starts_with(|d: char| d.is_ascii_digit()) {
                        i = j;
                        digits(&mut i);
                    }
                }
                if f[i..].starts_with(is_word_char) {
                    // `1Trim!A1`: nume de foaie scris fără apostrofuri; restul formulei se verifică mai departe.
                    let glued = f[i..].trim_start_matches(is_word_char);
                    if !glued.starts_with('!') {
                        return Err(broken("număr lipit de litere"));
                    }
                    i = f.len() - glued.len();
                    Kind::Word
                } else {
                    Kind::Number
                }
            }
            _ if is_word_char(c) => {
                while let Some(ch) = f[i..].chars().next().filter(|&ch| is_word_char(ch)) {
                    i += ch.len_utf8();
                }
                Kind::Word
            }
            _ => return Err(format!("caracter neașteptat în formulă (U+{:04X})", c as u32).into()),
        };
        out.push(Tok { kind, start, end: i, space_before: space });
        space = false;
    }
    Ok(out)
}

/// Ce există în registru, pentru referințele din formulele noi.
#[derive(Default)]
pub struct Names {
    /// Nume de foi, cu litere mici.
    pub sheets: Vec<String>,
    /// Tabel (nume cu litere mici) → coloanele lui, cu litere mici.
    pub tables: HashMap<String, Vec<String>>,
    pub external_links: usize,
}

/// `$` și intervalele de rânduri sau coloane trebuie să fie referințe întregi.
fn check_refs(formula: &str, toks: &[Tok]) -> Result<(), Fail> {
    let text = |t: &Tok| &formula[t.start..t.end];
    let colon = |i: usize| toks.get(i).is_some_and(|t| t.kind == Kind::Op && text(t) == ":");
    // 1 = doar rând (`3`, `$3`), 2 = doar coloană scrisă cu `$`, 0 = altceva.
    let half = |i: usize| match toks.get(i) {
        Some(t) if t.kind == Kind::Number && text(t).bytes().all(|b| b.is_ascii_digit()) => 1,
        Some(t) if t.kind == Kind::Word && text(t).contains('$') => match split_ref(text(t)) {
            Some((_, None, _, Some(_))) => 1,
            Some((_, Some(_), _, None)) => 2,
            _ => 0,
        },
        _ => 0,
    };
    let column = |i: usize| {
        toks.get(i)
            .filter(|t| t.kind == Kind::Word)
            .and_then(|t| split_ref(text(t)))
            .is_some_and(|p| p.1.is_some() && p.3.is_none())
    };
    // Cu spații, Excel împarte altfel referințele (`A: 1:1` se deschide).
    let spaced = toks.iter().any(|t| t.space_before);
    let range = |why: &str| Fail { broken: !spaced, why: why.to_string() };
    for (i, t) in toks.iter().enumerate() {
        let next = toks.get(i + 1).map(|n| n.kind);
        if t.kind == Kind::Word && text(t).contains('$') && next != Some(Kind::Bang) && split_ref(text(t)).is_none() {
            return Err(broken("referință cu $ greșită"));
        }
        let row = half(i) == 1;
        let after = colon(i + 1);
        let before = i >= 2 && colon(i - 1);
        if after && before {
            if half(i) != 0 {
                return Err(range("interval înlănțuit"));
            }
            continue;
        }
        let other = if after { Some(i + 2) } else if before { Some(i - 2) } else { None };
        let bare_number = t.kind == Kind::Number && i > 0 && toks[i - 1].kind == Kind::Bang;
        match (half(i), other) {
            (1, Some(o)) if half(o) != 1 => return Err(range("interval de rânduri incomplet")),
            (2, Some(o)) if !column(o) => return Err(range("interval de coloane incomplet")),
            (2, None) => return Err(range("coloană fără interval")),
            (1, None) if !row || t.kind == Kind::Word || bare_number => return Err(range("rând fără interval")),
            _ => {}
        }
    }
    Ok(())
}

struct Parser<'a> {
    f: &'a str,
    toks: Vec<Tok>,
    at: usize,
    depth: usize,
    names: &'a Names,
    /// Prima îndoială (foaie necunoscută, LET…): parsarea merge mai departe după o greșeală sigură.
    doubt: Option<String>,
}

/// De ce o formulă nu trece: `broken` = sigur greșită (Excel refuză tot registrul care o conține);
/// altfel doar nu suntem siguri că e bună.
#[derive(Debug, PartialEq)]
pub struct Fail {
    pub broken: bool,
    pub why: String,
}

impl From<&str> for Fail {
    fn from(why: &str) -> Self {
        Fail { broken: false, why: why.to_string() }
    }
}

impl From<String> for Fail {
    fn from(why: String) -> Self {
        Fail { broken: false, why }
    }
}

impl From<Fail> for String {
    fn from(fail: Fail) -> Self {
        fail.why
    }
}

fn broken(why: &str) -> Fail {
    Fail { broken: true, why: why.to_string() }
}

/// Sigur greșită, orice ar fi în registru: se scrie ca text, nu ca formulă.
pub fn is_broken(formula: &str) -> bool {
    let file = excel::file_form(formula);
    let body = file.strip_prefix('=').unwrap_or(&file);
    if body.chars().count() > MAX_FORMULA_CHARS {
        return false;
    }
    matches!(validate(body, &Names::default()), Err(Fail { broken: true, .. })) || excel::refused(body)
}

/// Parantezele și acoladele se închid în ordine, în orice formulă.
fn check_balance(toks: &[Tok]) -> Result<(), Fail> {
    let mut open = Vec::new();
    for t in toks {
        match t.kind {
            Kind::Open | Kind::BraceOpen => open.push(t.kind),
            Kind::Close if open.pop() != Some(Kind::Open) => return Err(broken("paranteză în plus")),
            Kind::BraceClose if open.pop() != Some(Kind::BraceOpen) => return Err(broken("acoladă în plus")),
            _ => {}
        }
    }
    if open.is_empty() { Ok(()) } else { Err(broken("paranteză neînchisă")) }
}

/// Verifică sintaxa și referințele unei formule (fără `=`): o formulă stricată scrisă în fișier
/// îl face pe Excel să refuze tot registrul.
pub fn validate(formula: &str, names: &Names) -> Result<(), Fail> {
    if formula.chars().count() > MAX_FORMULA_CHARS {
        return Err("formulă prea lungă".into());
    }
    let toks = tokenize(formula)?;
    // `=` singur: Excel îl deschide (formulă goală).
    if toks.is_empty() {
        return Err("formulă goală".into());
    }
    check_balance(&toks)?;
    check_refs(formula, &toks)?;
    let mut p = Parser { f: formula, toks, at: 0, depth: 0, names, doubt: None };
    if formula.contains("[@") {
        p.doubt = Some("referință scurtă de tabel [@...]".into());
    }
    let parsed = p.expr().and_then(|()| p.leftover());
    // O greșeală sigură contează mai mult decât o îndoială întâlnită înaintea ei.
    match (parsed, p.doubt) {
        (Err(fail), Some(doubt)) if !fail.broken => Err(doubt.into()),
        (Err(fail), _) => Err(fail),
        (Ok(()), Some(doubt)) => Err(doubt.into()),
        (Ok(()), None) => Ok(()),
    }
}

impl Parser<'_> {
    fn peek(&self) -> Option<Tok> {
        self.toks.get(self.at).copied()
    }

    fn kind(&self) -> Option<Kind> {
        self.peek().map(|t| t.kind)
    }

    fn text(&self, t: Tok) -> &str {
        &self.f[t.start..t.end]
    }

    fn next_is(&mut self, kind: Kind) -> bool {
        let yes = self.kind() == Some(kind);
        if yes {
            self.at += 1;
        }
        yes
    }

    /// Ce rămâne după expresie: două valori lipite sunt sigur greșite, restul poate fi o intersecție.
    fn leftover(&self) -> Result<(), Fail> {
        if self.at == self.toks.len() {
            return Ok(());
        }
        // Virgula în afara oricărei paranteze, lângă un număr: `A1*1,19` (zecimala românească).
        let literal = |i: usize| self.toks.get(i).is_some_and(|t| matches!(t.kind, Kind::Number | Kind::Str));
        if self.kind() == Some(Kind::Comma) && (literal(self.at.wrapping_sub(1)) || literal(self.at + 1)) {
            return Err(broken("virgulă în afara unei funcții"));
        }
        Err(self.juxtaposed("formulă cu resturi după expresie"))
    }

    fn juxtaposed(&self, why: &str) -> Fail {
        let literal = |k: Kind| matches!(k, Kind::Str | Kind::Number);
        let before = self.at.checked_sub(1).map(|i| self.toks[i].kind);
        let sure = match self.kind() {
            Some(k) if literal(k) => before.is_some_and(|b| literal(b) || b == Kind::Word),
            Some(Kind::Open) => before.is_some_and(literal),
            _ => false,
        };
        Fail { broken: sure, why: why.to_string() }
    }

    fn doubt(&mut self, why: &str) {
        self.doubt.get_or_insert_with(|| why.to_string());
    }

    fn expr(&mut self) -> Result<(), Fail> {
        self.depth += 1;
        if self.depth > 64 {
            return Err("formulă prea adâncă".into());
        }
        self.unary()?;
        loop {
            let Some(t) = self.peek() else { break };
            match t.kind {
                // `#` (rezultat împrăștiat) e operator nou: nu știm cum îl citește Excel din fișier.
                Kind::Op if self.text(t) == "#" => {
                    self.at += 1;
                    self.doubt("operatorul #");
                }
                Kind::Op if !matches!(self.text(t), "%" | "@") => {
                    let range = self.text(t) == ":";
                    let before = self.toks[self.at - 1];
                    if range && self.text(before) == "%" {
                        self.doubt("procent într-un interval");
                    }
                    self.at += 1;
                    let after = self.peek();
                    // `A1:-B2`, `A1:"a"`, `A1:1.5`: un interval leagă doar referințe.
                    let value = |t: Tok| {
                        t.kind == Kind::Str
                            || (t.kind == Kind::Number && !self.text(t).bytes().all(|b| b.is_ascii_digit()))
                    };
                    if range && (value(before) || after.is_some_and(|n| value(n) || matches!(self.text(n), "+" | "-"))) {
                        return Err(broken("interval cu o valoare"));
                    }
                    self.unary()?;
                }
                // Intersecția, doar între două referințe: `A1:B2 B1:C3`.
                Kind::Word | Kind::Quoted
                    if t.space_before && self.toks[self.at - 1].kind == Kind::Word => self.unary()?,
                // `A:A 1:1`: rândurile încep cu un număr.
                Kind::Number
                    if t.space_before
                        && self.toks[self.at - 1].kind == Kind::Word
                        && self.toks.get(self.at + 1).is_some_and(|n| self.text(*n) == ":") =>
                {
                    self.unary()?
                }
                _ => break,
            }
        }
        self.depth -= 1;
        Ok(())
    }

    fn unary(&mut self) -> Result<(), Fail> {
        let mut prefixes = 0;
        while let Some(t) = self.peek().filter(|&t| t.kind == Kind::Op && matches!(self.text(t), "+" | "-" | "@")) {
            if self.text(t) == "@" {
                self.doubt("operatorul @");
            }
            self.at += 1;
            prefixes += 1;
            if prefixes > 64 {
                return Err("prea mulți operatori".into());
            }
        }
        self.primary()?;
        while self.peek().is_some_and(|t| t.kind == Kind::Op && self.text(t) == "%") {
            self.at += 1;
        }
        Ok(())
    }

    fn primary(&mut self) -> Result<(), Fail> {
        let Some(t) = self.peek() else {
            // După `@` (operator nou din Excel) nu suntem siguri.
            let new_operator = self.at.checked_sub(1).is_some_and(|i| self.text(self.toks[i]) == "@");
            return Err(Fail { broken: !new_operator, why: "formulă neterminată".to_string() });
        };
        self.at += 1;
        match t.kind {
            Kind::Str | Kind::Number | Kind::Error => Ok(()),
            Kind::Open => {
                self.expr()?;
                if self.next_is(Kind::Close) { Ok(()) } else { Err(self.juxtaposed("paranteză neînchisă")) }
            }
            Kind::BraceOpen => {
                let (mut width, mut first_width) = (1usize, None);
                loop {
                    let mut c = self.peek().ok_or_else(|| broken("constantă neterminată"))?;
                    let signed = c.kind == Kind::Op && matches!(self.text(c), "+" | "-");
                    if signed {
                        self.at += 1;
                        c = self.peek().ok_or_else(|| broken("constantă neterminată"))?;
                    }
                    let constant = matches!(c.kind, Kind::Str | Kind::Number | Kind::Error)
                        || (c.kind == Kind::Word
                            && (self.text(c).eq_ignore_ascii_case("TRUE") || self.text(c).eq_ignore_ascii_case("FALSE")));
                    if !constant || (signed && c.kind != Kind::Number) {
                        return Err(broken("constantă matrice invalidă"));
                    }
                    self.at += 1;
                    if self.next_is(Kind::Comma) {
                        width += 1;
                        continue;
                    }
                    if *first_width.get_or_insert(width) != width {
                        return Err(broken("matrice cu rânduri inegale"));
                    }
                    width = 1;
                    if !self.next_is(Kind::Semi) {
                        break;
                    }
                }
                if self.next_is(Kind::BraceClose) { Ok(()) } else { Err("constantă matrice invalidă".into()) }
            }
            Kind::Quoted => {
                let quoted = self.text(t);
                let name = quoted[1..quoted.len() - 1].replace("''", "'");
                self.check_sheet(&name);
                if !self.next_is(Kind::Bang) {
                    // `'a':'b'!A1` poate fi un interval de foi.
                    let range = self.peek().is_some_and(|n| n.kind == Kind::Op && self.text(n) == ":");
                    let fail = broken("nume de foaie fără !");
                    return Err(Fail { broken: !range, ..fail });
                }
                self.after_bang()
            }
            // `[1]Foaie!A1`.
            Kind::Bracket => {
                let index = self.text(t);
                let index: usize = index[1..index.len() - 1].parse().map_err(|_| "referință de tabel fără nume")?;
                if index == 0 || index > self.names.external_links {
                    return Err("legătură externă inexistentă".into());
                }
                if !(self.next_is(Kind::Word) || self.next_is(Kind::Quoted)) || !self.next_is(Kind::Bang) {
                    return Err("legătură externă fără foaie".into());
                }
                self.after_bang()
            }
            Kind::Word => {
                let word = self.text(t).to_string();
                match self.peek() {
                    Some(n) if n.kind == Kind::Bang => {
                        self.at += 1;
                        self.check_sheet(&word);
                        self.after_bang()
                    }
                    Some(n) if n.kind == Kind::Open => {
                        self.at += 1;
                        if impossible_name(&word) {
                            return Err(broken("nume imposibil"));
                        }
                        self.call(&word)
                    }
                    Some(n) if n.kind == Kind::Bracket && !n.space_before => {
                        self.at += 1;
                        let bracket = self.text(n).to_string();
                        self.check_table(&word, &bracket);
                        Ok(())
                    }
                    _ => {
                        // `C:C` și `A:C` sunt coloane; `C` singur sau în `B1:C` nu poate fi nimic.
                        let colon = |i: usize| self.toks.get(i).is_some_and(|t| self.text(*t) == ":");
                        let letters = |i: usize| {
                            self.toks.get(i).is_some_and(|t| {
                                self.text(*t).bytes().all(|b| b == b'$' || b.is_ascii_alphabetic())
                            })
                        };
                        let columns = (colon(self.at) && letters(self.at + 1))
                            || (self.at >= 3 && colon(self.at - 2) && letters(self.at - 3));
                        if impossible_name(&word) && (word.starts_with('.') || !columns) {
                            return Err(broken("nume imposibil"));
                        }
                        if ref_like_name(&word) {
                            self.doubt("nume care seamănă cu o referință");
                        }
                        Ok(())
                    }
                }
            }
            Kind::Close => Err(broken("operand lipsă")),
            // Excel deschide `1**2`.
            Kind::Op if self.text(t) == "*" && self.at >= 2 && self.text(self.toks[self.at - 2]) == "*" => {
                Err("operator dublat".into())
            }
            Kind::Op if matches!(self.text(t), "*" | "/" | "^" | "&" | "=" | "<" | ">" | "<=" | ">=" | "<>") => {
                Err(broken("operand lipsă"))
            }
            _ => Err("operand lipsă".into()),
        }
    }

    fn after_bang(&mut self) -> Result<(), Fail> {
        match self.peek().map(|t| t.kind) {
            Some(Kind::Word | Kind::Number | Kind::Error) => {
                let word = self.text(self.toks[self.at]);
                let range = self.toks.get(self.at + 1).is_some_and(|t| self.text(*t) == ":");
                if impossible_name(word) && !range {
                    return Err(broken("nume imposibil"));
                }
                self.at += 1;
                Ok(())
            }
            None => Err(broken("referință lipsă după !")),
            _ => Err("referință lipsă după !".into()),
        }
    }

    fn check_sheet(&mut self, name: &str) {
        let low = name.to_lowercase();
        // `[1]Foaie` între apostrofuri: foaia e în alt registru.
        if let Some((_, rest)) = low.split_once('[') {
            let index = rest.split_once(']').and_then(|(n, _)| n.parse::<usize>().ok());
            if !matches!(index, Some(i) if i >= 1 && i <= self.names.external_links && low.starts_with('[')) {
                self.doubt("legătură externă inexistentă");
            }
        } else if !self.names.sheets.contains(&low) {
            self.doubt("referință la o foaie care nu există");
        }
    }

    fn check_table(&mut self, table: &str, bracket: &str) {
        let Some(columns) = self.names.tables.get(&table.to_lowercase()) else {
            return self.doubt("tabel inexistent");
        };
        for item in bracket_items(bracket) {
            let low = item.to_lowercase();
            let known = matches!(low.as_str(), "#all" | "#data" | "#headers" | "#totals" | "#this row")
                || columns.contains(&low);
            if !known {
                return self.doubt("coloană de tabel inexistentă");
            }
        }
    }

    fn call(&mut self, name: &str) -> Result<(), Fail> {
        let upper = name.to_uppercase();
        let lambda = upper.ends_with("LET") || upper.ends_with("LAMBDA");
        if lambda && !self.f.contains("_xlpm.") {
            self.doubt("LET/LAMBDA");
        }
        let mut args = 0usize;
        if !self.next_is(Kind::Close) {
            loop {
                args += 1;
                if !matches!(self.kind(), Some(Kind::Comma | Kind::Close)) {
                    self.expr()?;
                }
                if self.next_is(Kind::Comma) {
                    continue;
                }
                if self.next_is(Kind::Close) {
                    break;
                }
                return Err(self.juxtaposed("apel de funcție neînchis"));
            }
        }
        let base = upper.trim_start_matches("_XLFN.").trim_start_matches("_XLWS.");
        match arg_limits(base) {
            Some((min, max, step)) if args >= min && args <= max && (args - min) % step == 0 => Ok(()),
            Some(_) => Err(broken("număr greșit de argumente")),
            // O funcție pe care nu o are nici Excel (#NAME?) se deschide cu orice argumente.
            None if args <= 255 && unknown_to_excel(&upper) => Ok(()),
            None => {
                self.doubt("funcție necunoscută");
                Ok(())
            }
        }
    }
}

/// O funcție pe care o are Excel (numele fără prefixe, cu majuscule).
pub(crate) fn is_known_function(name: &str) -> bool {
    arg_limits(name).is_some() || UNCHECKED_FUNCTIONS.split_whitespace().any(|f| f == name)
        || matches!(name, "ACOSH" | "TYPE" | "VALUETOTEXT")
}

/// (minim, maxim, pas) de argumente. Excel refuză tot fișierul când numărul nu se potrivește,
/// deci o funcție care lipsește de aici nu se peticește.
const FUNCTIONS: &[(usize, usize, usize, &str)] = &[
    (0, 0, 1, "PI TODAY NOW RAND TRUE FALSE NA"),
    (0, 1, 1, "ROW COLUMN"),
    (1, 1, 1, "ABS INT SQRT LEN UPPER LOWER TRIM PROPER NOT YEAR MONTH DAY HOUR MINUTE SECOND EXP LN LOG10 SIGN \
        ISBLANK ISNUMBER ISTEXT ISERROR ISERR ISNA ISEVEN ISODD ISLOGICAL ISNONTEXT ISREF N T VALUE FACT EVEN ODD \
        DEGREES RADIANS SIN COS TAN ASIN ACOS ATAN SINH COSH TANH CODE CHAR CLEAN DATEVALUE TIMEVALUE ROWS COLUMNS \
        COUNTBLANK ISOWEEKNUM"),
    (2, 2, 1, "ROUND ROUNDUP ROUNDDOWN MOD POWER IFERROR IFNA EXACT REPT RANDBETWEEN ATAN2 MROUND QUOTIENT COMBIN \
        PERMUT LARGE SMALL COUNTIF TEXT EDATE EOMONTH CEILING FLOOR DAYS PERCENTILE QUARTILE"),
    (3, 3, 1, "DATE MID TIME DATEDIF"),
    (4, 4, 1, "REPLACE"),
    (1, 2, 1, "LEFT RIGHT LOG TRUNC WEEKDAY WEEKNUM INDIRECT IRR"),
    (1, 3, 1, "FIXED NUMBERVALUE"),
    (2, 3, 1, "IF SUMIF AVERAGEIF FIND SEARCH MATCH RANK LOOKUP DAYS360 NETWORKDAYS WORKDAY"),
    (3, 4, 1, "VLOOKUP HLOOKUP SUBSTITUTE"),
    (2, 4, 1, "INDEX"),
    (3, 5, 1, "OFFSET PMT PV FV NPER"),
    (3, 6, 1, "RATE"),
    (2, 5, 1, "ADDRESS"),
    (1, 255, 1, "SUM AVERAGE AVERAGEA MIN MAX MINA MAXA COUNT COUNTA PRODUCT AND OR CONCATENATE MEDIAN MODE STDEV \
        STDEVP VAR VARP SUMSQ GCD LCM SUMPRODUCT"),
    // Funcțiile mai noi (`_xlfn.`) primesc cu un argument mai puțin.
    (1, 254, 1, "XOR CONCAT STDEV.S STDEV.P VAR.S VAR.P"),
    (2, 255, 1, "CHOOSE SUBTOTAL NPV"),
    (3, 254, 1, "TEXTJOIN"),
    (2, 254, 2, "COUNTIFS IFS"),
    (3, 255, 2, "SUMIFS AVERAGEIFS"),
    (3, 253, 2, "MAXIFS MINIFS"),
];

pub(crate) fn arg_limits(name: &str) -> Option<(usize, usize, usize)> {
    FUNCTIONS
        .iter()
        .find(|(.., names)| names.split_whitespace().any(|n| n == name))
        .map(|&(min, max, step, _)| (min, max, step))
}

/// Funcțiile Excel fără număr de argumente verificat în `FUNCTIONS`: cu număr greșit Excel refuză
/// fișierul, deci nu trec drept „necunoscute”.
const UNCHECKED_FUNCTIONS: &str = "ACCRINT ACCRINTM ACOT ACOTH AGGREGATE AMORDEGRC AMORLINC ARABIC ARRAYTOTEXT \
    AREAS ASC ASINH ATANH AVEDEV BAHTTEXT BASE BESSELI BESSELJ BESSELK BESSELY BETA.DIST BETA.INV BETADIST BETAINV \
    BIN2DEC BIN2HEX BIN2OCT BINOM.DIST BINOM.DIST.RANGE BINOM.INV BINOMDIST BITAND BITLSHIFT BITOR BITRSHIFT \
    BITXOR BYCOL BYROW CALL CEILING.MATH CEILING.PRECISE CELL CHIDIST CHIINV CHISQ.DIST CHISQ.DIST.RT CHISQ.INV \
    CHISQ.INV.RT CHISQ.TEST CHITEST CHOOSECOLS CHOOSEROWS COMBINA COMPLEX CONFIDENCE CONFIDENCE.NORM CONFIDENCE.T \
    CONVERT CORREL COT COTH COUPDAYBS COUPDAYS COUPDAYSNC COUPNCD COUPNUM COUPPCD COVAR COVARIANCE.P COVARIANCE.S \
    CRITBINOM CSC CSCH CUBEKPIMEMBER CUBEMEMBER CUBEMEMBERPROPERTY CUBERANKEDMEMBER CUBESET CUBESETCOUNT CUBEVALUE \
    CUMIPMT CUMPRINC DATESTRING DAVERAGE DB DBCS DCOUNT DCOUNTA DDB DEC2BIN DEC2HEX DEC2OCT DECIMAL DELTA DETECTLANGUAGE \
    DEVSQ DGET DISC DMAX DMIN DOLLAR DOLLARDE DOLLARFR DPRODUCT DROP DSTDEV DSTDEVP DSUM DURATION DVAR DVARP \
    ECMA.CEILING EFFECT ENCODEURL ERF ERF.PRECISE ERFC ERFC.PRECISE ERROR.TYPE EUROCONVERT EXPAND EXPON.DIST \
    EXPONDIST F.DIST F.DIST.RT F.INV F.INV.RT F.TEST FACTDOUBLE FDIST FIELDVALUE FILTER FILTERXML FINDB FINV \
    FISHER FISHERINV FLOOR.MATH FLOOR.PRECISE FORECAST FORECAST.ETS FORECAST.ETS.CONFINT FORECAST.ETS.SEASONALITY \
    FORECAST.ETS.STAT FORECAST.LINEAR FORMULATEXT FREQUENCY FTEST FVSCHEDULE GAMMA GAMMA.DIST GAMMA.INV GAMMADIST \
    GAMMAINV GAMMALN GAMMALN.PRECISE GAUSS GEOMEAN GESTEP GETPIVOTDATA GROUPBY GROWTH HARMEAN HEX2BIN HEX2DEC \
    HEX2OCT HSTACK HYPERLINK HYPGEOM.DIST HYPGEOMDIST IMABS IMAGE IMAGINARY IMARGUMENT IMCONJUGATE IMCOS IMCOSH \
    IMCOT IMCSC IMCSCH IMDIV IMEXP IMLN IMLOG10 IMLOG2 IMPOWER IMPRODUCT IMREAL IMSEC IMSECH IMSIN IMSINH IMSQRT \
    IMSUB IMSUM IMTAN INFO INTERCEPT INTRATE IPMT ISFORMULA ISO.CEILING ISOMITTED ISPMT ISTHAIDIGIT JIS KURT \
    LAMBDA LEFTB LENB LET LINEST LOGEST LOGINV LOGNORM.DIST LOGNORM.INV LOGNORMDIST MAKEARRAY MAP MDETERM MDURATION \
    MIDB MINVERSE MIRR MMULT MODE.MULT MODE.SNGL MULTINOMIAL MUNIT NEGBINOM.DIST NEGBINOMDIST NETWORKDAYS.INTL \
    NOMINAL NORM.DIST NORM.INV NORM.S.DIST NORM.S.INV NORMDIST NORMINV NORMSDIST NORMSINV NUMBERSTRING OCT2BIN \
    OCT2DEC OCT2HEX ODDFPRICE ODDFYIELD ODDLPRICE ODDLYIELD PDURATION PEARSON PERCENTILE.EXC PERCENTILE.INC \
    PERCENTOF PERCENTRANK PERCENTRANK.EXC PERCENTRANK.INC PERMUTATIONA PHI PHONETIC PIVOTBY POISSON POISSON.DIST \
    PPMT PRICE PRICEDISC PRICEMAT PROB PY QUARTILE.EXC QUARTILE.INC RANDARRAY RANK.AVG RANK.EQ RECEIVED REDUCE \
    REGEXEXTRACT REGEXREPLACE REGEXTEST REGISTER.ID REPLACEB RIGHTB ROMAN ROUNDBAHTDOWN ROUNDBAHTUP RRI RSQ RTD \
    SCAN SEARCHB SEC SECH SEQUENCE SERIESSUM SHEET SHEETS SINGLE SKEW SKEW.P SLN SLOPE SORT SORTBY SQRTPI \
    STANDARDIZE STDEVA STDEVPA STEYX STOCKHISTORY SUMX2MY2 SUMX2PY2 SUMXMY2 SWITCH SYD T.DIST T.DIST.2T \
    T.DIST.RT T.INV T.INV.2T T.TEST TAKE TBILLEQ TBILLPRICE TBILLYIELD TDIST TEXTAFTER TEXTBEFORE TEXTSPLIT \
    THAIDAYOFWEEK THAIDIGIT THAIMONTHOFYEAR THAINUMSOUND THAINUMSTRING THAISTRINGLENGTH THAIYEAR TINV TOCOL \
    TOROW TRANSLATE TRANSPOSE TREND TRIMMEAN TRIMRANGE TTEST UNICHAR UNICODE UNIQUE USDOLLAR VARA VARPA VDB \
    VSTACK WEBSERVICE WEIBULL WEIBULL.DIST WORKDAY.INTL WRAPCOLS WRAPROWS XIRR XLOOKUP XMATCH XNPV YEARFRAC \
    YEN YIELD YIELDDISC YIELDMAT Z.TEST ZTEST ANCHORARRAY EVALUATE COPILOT";

/// Cuvinte pe care Excel nu le acceptă nici ca referință, nici ca nume: `C`, `R`, `R1C1`, `.a`.
fn impossible_name(word: &str) -> bool {
    let upper = word.to_ascii_uppercase();
    let digits = |s: &str| s.bytes().all(|b| b.is_ascii_digit());
    let r1c1 = upper.strip_prefix('R').and_then(|rest| rest.split_once('C')).is_some_and(|(row, col)| {
        !row.is_empty() && digits(row) && digits(col)
    });
    word.starts_with('.') || upper == "C" || upper == "R" || r1c1
}

/// `C1A`, `R2x`, `A2.5`: seamănă cu o referință și Excel refuză unele dintre ele.
fn ref_like_name(word: &str) -> bool {
    let letters = word.find(|c: char| !c.is_ascii_alphabetic()).unwrap_or(word.len());
    let rest = &word[letters..];
    let digits = rest.find(|c: char| !c.is_ascii_digit()).unwrap_or(rest.len());
    let tail = &rest[digits..];
    split_ref(word).is_none()
        && (1..=3).contains(&letters)
        && digits > 0
        && (tail.starts_with('.') || (!tail.is_empty() && matches!(word.as_bytes()[0], b'C' | b'c' | b'R' | b'r') && letters == 1))
}

/// Un nume simplu care nu e funcție Excel (`FUNCTIEMEA`); `name` e deja cu majuscule.
fn unknown_to_excel(name: &str) -> bool {
    name.starts_with(|c: char| c.is_alphabetic() || c == '_')
        && name.chars().all(|c| c.is_alphanumeric() || matches!(c, '_' | '.'))
        && !name.starts_with("_XL")
        && split_ref(name).is_none()
        && !UNCHECKED_FUNCTIONS.split_whitespace().any(|f| f == name)
}

/// Elementele unei referințe structurate: `[Col]`, `[[#This Row],[Col]]`, `[[A]:[B]]`.
pub fn bracket_items(bracket: &str) -> Vec<String> {
    let inner = &bracket[1..bracket.len() - 1];
    let unescape = |s: &str| {
        let mut out = String::new();
        let mut chars = s.chars();
        while let Some(c) = chars.next() {
            match c {
                '\'' => out.extend(chars.next()),
                _ => out.push(c),
            }
        }
        out
    };
    if !inner.trim_start().starts_with('[') {
        return vec![unescape(inner)];
    }
    let mut out = Vec::new();
    let mut current: Option<String> = None;
    let mut chars = inner.chars();
    while let Some(c) = chars.next() {
        match (c, current.as_mut()) {
            ('[', None) => current = Some(String::new()),
            (']', Some(_)) => out.push(unescape(&current.take().unwrap_or_default())),
            ('\'', Some(item)) => {
                item.push('\'');
                item.extend(chars.next());
            }
            (c, Some(item)) => item.push(c),
            _ => {}
        }
    }
    out
}

fn column_number(letters: &str) -> Option<i64> {
    if letters.is_empty() || letters.len() > 3 || !letters.bytes().all(|b| b.is_ascii_alphabetic()) {
        return None;
    }
    let n = letters.bytes().fold(0i64, |n, b| n * 26 + i64::from(b.to_ascii_uppercase() - b'A') + 1);
    (n <= MAX_COLS).then_some(n)
}

pub fn column_letters(mut col: u32) -> String {
    let mut out = Vec::new();
    loop {
        out.push(b'A' + (col % 26) as u8);
        if col < 26 {
            break;
        }
        col = col / 26 - 1;
    }
    out.reverse();
    String::from_utf8(out).unwrap_or_default()
}

/// `$A$1` în părți: (coloană absolută, coloană, rând absolut, rând).
type Part = (bool, Option<i64>, bool, Option<i64>);

pub(crate) fn split_ref(word: &str) -> Option<Part> {
    let (col_abs, rest) = match word.strip_prefix('$') {
        Some(r) => (true, r),
        None => (false, word),
    };
    let letters_end = rest.find(|c: char| !c.is_ascii_alphabetic()).unwrap_or(rest.len());
    let (letters, rest) = rest.split_at(letters_end);
    let (row_abs, digits) = match rest.strip_prefix('$') {
        Some(r) => (true, r),
        None => (false, rest),
    };
    let row = if digits.is_empty() {
        None
    } else if digits.len() <= 7 && digits.bytes().all(|b| b.is_ascii_digit()) {
        Some(digits.parse::<i64>().ok().filter(|r| (1..=MAX_ROWS).contains(r))?)
    } else {
        return None;
    };
    let col = if letters.is_empty() { None } else { Some(column_number(letters)?) };
    match (col, row) {
        (None, None) => None,
        // `$1` (doar rândul): `$` de la început ține de rând.
        (None, Some(r)) if !row_abs => Some((false, None, col_abs, Some(r))),
        (None, Some(_)) => None,
        (Some(_), None) if row_abs => None,
        (c, r) => Some((col_abs, c, row_abs, r)),
    }
}

fn write_ref((col_abs, col, row_abs, row): Part, dr: i64, dc: i64) -> Result<String, String> {
    let mut out = String::new();
    if let Some(mut c) = col {
        if col_abs {
            out.push('$');
        } else {
            c += dc;
        }
        if !(1..=MAX_COLS).contains(&c) {
            return Err("referință în afara foii".into());
        }
        out.push_str(&column_letters(c as u32 - 1));
    }
    if let Some(mut r) = row {
        if row_abs {
            out.push('$');
        } else {
            r += dr;
        }
        if !(1..=MAX_ROWS).contains(&r) {
            return Err("referință în afara foii".into());
        }
        out.push_str(&r.to_string());
    }
    Ok(out)
}

/// Formula șefei unui grup partajat, mutată cu `dr` rânduri și `dc` coloane.
pub fn shift(formula: &str, dr: i64, dc: i64) -> Result<String, String> {
    let toks = tokenize(formula)?;
    let text = |t: &Tok| &formula[t.start..t.end];
    let colon = |i: usize| toks.get(i).is_some_and(|t| t.kind == Kind::Op && text(t) == ":");
    let part = |i: usize| {
        toks.get(i)
            .filter(|t| matches!(t.kind, Kind::Word | Kind::Number))
            .and_then(|t| split_ref(text(t)))
    };
    let mut out = String::with_capacity(formula.len());
    let mut at = 0;
    for (i, t) in toks.iter().enumerate() {
        let Some(p) = part(i) else { continue };
        // Nume de funcție sau de foaie (`LOG10(`, `AB1!`).
        if toks.get(i + 1).is_some_and(|n| matches!(n.kind, Kind::Open | Kind::Bang | Kind::Bracket)) {
            continue;
        }
        // O coloană sau un rând singur e referință doar într-un interval (`A:C`, `1:3`).
        if p.1.is_none() || p.3.is_none() {
            let same = |q: Option<Part>| q.is_some_and(|q| q.1.is_some() == p.1.is_some() && q.3.is_some() == p.3.is_some());
            let paired = (colon(i + 1) && same(part(i + 2))) || (i >= 2 && colon(i - 1) && same(part(i - 2)));
            if !paired {
                continue;
            }
        }
        out.push_str(&formula[at..t.start]);
        out.push_str(&write_ref(p, dr, dc)?);
        at = t.end;
    }
    out.push_str(&formula[at..]);
    Ok(out)
}

#[cfg(test)]
mod tests {
    use super::*;

    fn names() -> Names {
        Names {
            sheets: vec!["foaia 1".into(), "date".into(), "d'arte".into()],
            tables: HashMap::from([("tbl".to_string(), vec!["preț".to_string(), "valuea".to_string()])]),
            external_links: 1,
        }
    }

    #[test]
    fn shared_formula_moves_only_relative_references() {
        let cases = [
            ("A1+$B$2+C$3+$D4", "B3+$B$2+D$3+$D6"),
            ("SUM(A:C)+SUM(1:3)+SUM($A:B)", "SUM(B:D)+SUM(3:5)+SUM($A:C)"),
            ("LOG10(A1)&\"A1\"&'d''arte'!A1", "LOG10(B3)&\"A1\"&'d''arte'!B3"),
            ("tbl[[#This Row],[A1]]*Date!A1:B2", "tbl[[#This Row],[A1]]*Date!B3:C4"),
            ("cota+AB1!A1+1.5E3+TRUE+2", "cota+AB1!B3+1.5E3+TRUE+2"),
        ];
        for (from, to) in cases {
            assert_eq!(shift(from, 2, 1).unwrap(), to, "{from}");
        }
        assert!(shift("A1", -1, 0).is_err());
        assert!(shift("XFD1", 0, 1).is_err());
    }

    #[test]
    fn broken_formulas_are_refused() {
        for good in [
            "1+2", "SUM(A1:B2,3)", "-A1%", "IF(A1>=1,\"da\",\"nu\")", "'Foaia 1'!A1+Date!B2", "SUM({1,2;3,-4})",
            "tbl[[#This Row],[Preț]]", "SUM(tbl[valueA])", "[1]Foaie!A1", "'[1]Foaie 1'!A1", "A1 B1", "PI ()*2",
            "_xlfn.CONCAT(A1,B1)", "#N/A", "IF(A1,,2)", "cota*2", "gresit+1", "SUM(1:3)+SUM($A:B)+SUM($1:$3)",
            "Date!$1:$1", "COUNTIFS(A1,1)", "SUMIFS(A1,B1,1)", "gresit(1)", "FUNCTIEMEA(A1)", "FUNCTIEMEA()",
            "SUM(FUNCTIEMEA(A1,,),2)", "cota_x(A1)+1", "SUM(C:C)", "SUM(R:R)+SUM(C : D)", "SUM(A:C)", "STDEV(A1,A2)+cota2025x", "a.b*2", "RC1+CR1",
        ] {
            assert_eq!(validate(good, &names()), Ok(()), "{good}");
        }
        // Sigur greșite: Excel refuză fișierul care le conține.
        for bad in [
            "1+", "1-", "A1&", "A1>=", "SUM(", "SUM(A1", "SUM(A1))", "(A1", "A1)", "{1,2", "1+*2", "*1", "()",
            "==1", "1//2", "\"abc", "'abc", "A1&\"x", "A[1", "3A", "1 2", "1 (2)", "A1 1", "A1 \"a\"", "SUM(A1 1)", "\"a\" \"b\"", "1,5",
            "A1*1,19", "$A", "A$", "$$A$1", "SUM(A:1)", "SUM(1:B)", "1:2:3", "F!1", "Date!1", "Date!", "ROUND(1)",
            "ABS(1,2,3)", "IF()", "COUNTIFS(A1)", "SUMIFS(A1,B1)", "{A1}", "{1,2;3}", "{-\"a\"}", "(A1+B1)/C",
            "R1C1", "R(1)", ".a", "A1:\"a\"", "\"a\":A1", "A1:-B2", "SUM(1)}", "SUM(1:.3)", "A1:1.5", "B1:C", "..1:C3", "Lipsa!A1+", "LET(x,1,x)+",
        ] {
            assert!(is_broken(&format!("={bad}")), "{bad}: {:?}", validate(bad, &names()));
        }
        // Nesigure: nici formule bune, nici sigur greșite.
        for unsure in [
            "", "A1;B1", "SUM(A1;B1)", "Lipsa!A1", "[2]Foaie!A1", "[Buget.xlsx]Foaie!A1", "[Preț]*2",
            "tbl[[#This Row],[alta]]", "altul[Preț]", "tbl[@Preț]", "LET(x,1,x)", "A1#", "SUM(A1#)", "@A1",
            "1@5", "1#5", "(1,2)", "SUM((A1,B2))", "A1,B1", "A1 (2)", "1**2", "A: 1:1", "XLOOKUP(1)",
            "HYPERLINK()", "_xlfn.ALTA(1)", "C1A", "A2.512", "A1(1)", "A1%:B2", "2024!A1",
        ] {
            assert!(validate(unsure, &names()).is_err_and(|f| !f.broken), "{unsure}: {:?}", validate(unsure, &names()));
        }
    }
}
