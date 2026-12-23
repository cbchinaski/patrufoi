//! Cum arată în fișier o formulă tastată și ce formule refuză Excel la deschidere (cu tot registrul).
//! Tabelele de mai jos sunt scoase din Excel (atribuire de formule prin COM), nu din documentație.

use crate::xlsx_patch_formula::{arg_limits, is_known_function, tokenize, Kind, Tok};

/// Erorile care pot fi scrise într-o formulă din fișier; `#SPILL!`, `#CALC!` etc. nu pot.
const FILE_ERRORS: [&str; 8] =
    ["#REF!", "#N/A", "#DIV/0!", "#VALUE!", "#NAME?", "#NUM!", "#NULL!", "#GETTING_DATA"];

fn text<'a>(f: &'a str, t: &Tok) -> &'a str {
    &f[t.start..t.end]
}

fn is_op(f: &str, t: Option<&Tok>, op: &str) -> bool {
    t.is_some_and(|t| t.kind == Kind::Op && text(f, t) == op)
}

fn kind_at(toks: &[Tok], i: usize) -> Option<Kind> {
    toks.get(i).map(|t| t.kind)
}

/// Numele funcției fără prefixele din fișier, cu majuscule.
fn base_name(word: &str) -> String {
    let upper = word.to_uppercase();
    upper.trim_start_matches("_XLFN.").trim_start_matches("_XLWS.").to_string()
}

/// Paranteza (sau acolada) care o închide pe cea de la `open`.
fn closing(toks: &[Tok], open: usize) -> Option<usize> {
    let mut depth = 0usize;
    for (i, t) in toks.iter().enumerate().skip(open) {
        match t.kind {
            Kind::Open | Kind::BraceOpen => depth += 1,
            Kind::Close | Kind::BraceClose => {
                depth = depth.checked_sub(1)?;
                if depth == 0 {
                    return Some(i);
                }
            }
            _ => {}
        }
    }
    None
}

fn opening(toks: &[Tok], close: usize) -> Option<usize> {
    let mut depth = 0usize;
    for i in (0..=close).rev() {
        match toks[i].kind {
            Kind::Close => depth += 1,
            Kind::Open => {
                depth = depth.checked_sub(1)?;
                if depth == 0 {
                    return Some(i);
                }
            }
            _ => {}
        }
    }
    None
}

/// Unde începe referința dinaintea unui `#`: `A1#`, `nume#`, `Foaie!A1#`, `INDIRECT("A1")#`.
fn anchor_start(f: &str, toks: &[Tok], hash: usize) -> Option<usize> {
    let last = hash.checked_sub(1)?;
    if toks[hash].space_before {
        return None;
    }
    match toks[last].kind {
        Kind::Word => {
            let word = text(f, &toks[last]);
            if word.eq_ignore_ascii_case("TRUE") || word.eq_ignore_ascii_case("FALSE") {
                return None;
            }
            if last >= 2 && toks[last - 1].kind == Kind::Bang && matches!(toks[last - 2].kind, Kind::Word | Kind::Quoted) {
                Some(last - 2)
            } else {
                (kind_at(toks, last.wrapping_sub(1)) != Some(Kind::Bang)).then_some(last)
            }
        }
        Kind::Close => {
            let open = opening(toks, last)?;
            match open.checked_sub(1).filter(|&n| toks[n].kind == Kind::Word) {
                Some(name) => matches!(
                    base_name(text(f, &toks[name])).as_str(),
                    "INDIRECT" | "OFFSET" | "INDEX" | "ANCHORARRAY"
                )
                .then_some(name),
                // `(A1)#`.
                None => (last == open + 2 && toks[open + 1].kind == Kind::Word).then_some(open),
            }
        }
        _ => None,
    }
}

/// Ultimul token al unui operand simplu care începe la `i`.
fn primary_end(toks: &[Tok], i: usize) -> Option<usize> {
    match toks.get(i)?.kind {
        Kind::Str | Kind::Number | Kind::Error | Kind::Bracket => Some(i),
        Kind::Open | Kind::BraceOpen => closing(toks, i),
        Kind::Quoted if kind_at(toks, i + 1) == Some(Kind::Bang) => primary_end(toks, i + 2),
        Kind::Word => match kind_at(toks, i + 1) {
            Some(Kind::Bang) => primary_end(toks, i + 2),
            Some(Kind::Open) => closing(toks, i + 1),
            Some(Kind::Bracket) if !toks[i + 1].space_before => Some(i + 1),
            _ => Some(i),
        },
        _ => None,
    }
}

/// Operandul lui `@`: cu semnele din față și cu intervalele și intersecțiile lipite de el.
fn operand_end(f: &str, toks: &[Tok], mut i: usize) -> Option<usize> {
    while ["+", "-", "@"].iter().any(|op| is_op(f, toks.get(i), op)) {
        i += 1;
    }
    let mut end = primary_end(toks, i)?;
    loop {
        if is_op(f, toks.get(end + 1), "#") {
            end += 1;
        } else if is_op(f, toks.get(end + 1), ":") {
            end = primary_end(toks, end + 2)?;
        } else if toks.get(end + 1).is_some_and(|t| t.space_before && matches!(t.kind, Kind::Word | Kind::Quoted))
            && toks[end].kind == Kind::Word
        {
            end = primary_end(toks, end + 1)?;
        } else {
            return Some(end);
        }
    }
}

/// `@x` e operator doar la începutul unui operand.
fn prefix_position(f: &str, toks: &[Tok], i: usize) -> bool {
    let Some(before) = i.checked_sub(1).map(|p| &toks[p]) else { return true };
    match before.kind {
        Kind::Open | Kind::Comma | Kind::Semi => true,
        Kind::Op => !matches!(text(f, before), "%" | "#" | ":"),
        _ => false,
    }
}

/// `#` și `@` devin funcțiile din fișier. Ce nu se poate traduce rămâne (și face formula refuzată).
fn operators(body: &str, prefix: &str) -> String {
    let mut f = body.to_string();
    // Fiecare trecere scoate un operator; limita ține recursivitatea sub control.
    for _ in 0..64 {
        let Ok(toks) = tokenize(&f) else { break };
        let hash = (0..toks.len())
            .filter(|&i| is_op(&f, toks.get(i), "#"))
            .find_map(|i| anchor_start(&f, &toks, i).map(|start| (start, i)));
        if let Some((start, i)) = hash {
            let (a, b) = (toks[start].start, toks[i].start);
            f = format!("{}{prefix}ANCHORARRAY({}){}", &f[..a], &f[a..b], &f[toks[i].end..]);
            continue;
        }
        let at = (0..toks.len())
            .rev()
            .filter(|&i| is_op(&f, toks.get(i), "@") && prefix_position(&f, &toks, i))
            .find_map(|i| operand_end(&f, &toks, i + 1).map(|end| (i, end)));
        let Some((i, end)) = at else { break };
        let (a, b) = (toks[i + 1].start, toks[end].end);
        f = format!("{}{prefix}SINGLE({}){}", &f[..toks[i].start], &f[a..b], &f[b..]);
    }
    f
}

/// Argumentele unui apel (intervale de tokeni), despărțite la virgulele de pe primul nivel.
fn arguments(toks: &[Tok], open: usize, close: usize) -> Vec<(usize, usize)> {
    let (mut out, mut from, mut depth) = (Vec::new(), open + 1, 0i32);
    for (i, t) in toks.iter().enumerate().take(close).skip(open + 1) {
        match t.kind {
            Kind::Open | Kind::BraceOpen => depth += 1,
            Kind::Close | Kind::BraceClose => depth -= 1,
            Kind::Comma | Kind::Semi if depth == 0 => {
                out.push((from, i));
                from = i + 1;
            }
            _ => {}
        }
    }
    out.push((from, close));
    out
}

/// Numele lui LET/LAMBDA, dacă apelul e scris corect: tokenii care le declară.
fn declared(f: &str, toks: &[Tok], function: &str, args: &[(usize, usize)]) -> Option<Vec<usize>> {
    let n = args.len();
    let slots: Vec<usize> = if function == "LET" {
        if n < 3 || n % 2 == 0 {
            return None;
        }
        (0..n - 1).step_by(2).collect()
    } else {
        (0..n.saturating_sub(1)).collect()
    };
    let mut seen = Vec::new();
    let mut out = Vec::new();
    for slot in slots {
        let (a, b) = args[slot];
        if b != a + 1 || toks[a].kind != Kind::Word {
            return None;
        }
        let name = text(f, &toks[a]).to_lowercase();
        let name = name.trim_start_matches("_xlpm.").to_string();
        // Excel primește și nume ca `c` sau `A1` când sunt marcate `_xlpm.`.
        let letter = name.starts_with(|c: char| c.is_alphabetic() || c == '_' || c == '\\');
        if !letter || matches!(name.as_str(), "true" | "false") || seen.contains(&name) {
            return None;
        }
        seen.push(name);
        out.push(a);
    }
    Some(out)
}

/// `_xlpm.` pe numele lui LET/LAMBDA și majuscule pe numele funcțiilor (scriitorul pune `_xlfn.` doar așa).
fn parameters(body: &str, prefix: &str) -> String {
    let Ok(toks) = tokenize(body) else { return body.to_string() };
    let mut edits: Vec<(usize, usize, String)> = Vec::new();
    let mut marked = vec![false; toks.len()];
    for i in 0..toks.len() {
        if toks[i].kind != Kind::Word || kind_at(&toks, i + 1) != Some(Kind::Open) {
            continue;
        }
        let function = base_name(text(body, &toks[i]));
        if function != "LET" && function != "LAMBDA" {
            continue;
        }
        let Some(close) = closing(&toks, i + 1) else { continue };
        let Some(names) = declared(body, &toks, &function, &arguments(&toks, i + 1, close)) else { continue };
        let word = text(body, &toks[i]);
        if !word.to_uppercase().starts_with("_XL") {
            edits.push((toks[i].start, toks[i].end, format!("{prefix}{function}")));
        }
        for &slot in &names {
            let name = text(body, &toks[slot]).to_lowercase();
            let name = name.trim_start_matches("_xlpm.");
            for j in slot..close {
                let used = text(body, &toks[j]).to_lowercase();
                if marked[j] || toks[j].kind != Kind::Word || used != name {
                    continue;
                }
                let qualified = kind_at(&toks, j + 1) == Some(Kind::Bang) || kind_at(&toks, j - 1) == Some(Kind::Bang);
                if !qualified {
                    marked[j] = true;
                    edits.push((toks[j].start, toks[j].start, "_xlpm.".to_string()));
                }
            }
        }
    }
    edits.sort_by_key(|e| e.0);
    let mut out = body.to_string();
    for (a, b, new) in edits.into_iter().rev() {
        out.replace_range(a..b, &new);
    }
    out
}

/// Formula tastată (cu sau fără `=`) în forma care poate sta în fișier: `A1#` → `ANCHORARRAY(A1)`,
/// `@A1` → `SINGLE(A1)`, numele din LET/LAMBDA cu `_xlpm.`. Restul rămâne literă cu literă.
pub fn file_form(formula: &str) -> String {
    let (equals, body) = match formula.strip_prefix('=') {
        Some(body) => ("=", body),
        None => ("", formula),
    };
    let upper = body.to_uppercase();
    if !body.contains(['#', '@']) && !upper.contains("LET") && !upper.contains("LAMBDA") {
        return formula.to_string();
    }
    // Scriitorul nu mai adaugă prefixe într-o formulă care are deja `_xlfn.`.
    let prefix = if body.contains("_xlfn.") { "_xlfn." } else { "" };
    format!("{equals}{}", parameters(&operators(body, prefix), prefix))
}

/// Are o formă de fișier diferită de cea tastată: la citire trebuie întoarsă.
pub fn needs_typed_form(file: &str) -> bool {
    file.contains("_xlpm.") || file.contains("_xlfn.SINGLE(") || file.contains("_xlfn.ANCHORARRAY(")
}

/// Inversul lui `file_form` plus prefixele puse de scriitor. Cine o folosește verifică dus-întors.
pub fn typed_form(file: &str) -> String {
    let mut f = file.to_string();
    let Ok(toks) = tokenize(&f) else { return f };
    for t in toks.iter().rev().filter(|t| t.kind == Kind::Word) {
        let mut word = text(&f, t);
        for prefix in ["_xlfn.", "_xlws.", "_xlpm."] {
            word = word.strip_prefix(prefix).unwrap_or(word);
        }
        let word = word.to_string();
        f.replace_range(t.start..t.end, &word);
    }
    // Din dreapta: apelul dinăuntru începe după cel de afară.
    let mut limit = usize::MAX;
    loop {
        let Ok(toks) = tokenize(&f) else { return f };
        let Some(i) = (0..toks.len()).rev().find(|&i| {
            toks[i].start < limit
                && toks[i].kind == Kind::Word
                && kind_at(&toks, i + 1) == Some(Kind::Open)
                && matches!(text(&f, &toks[i]), "SINGLE" | "ANCHORARRAY")
        }) else {
            return f;
        };
        limit = toks[i].start;
        let Some(close) = closing(&toks, i + 1) else { continue };
        if close <= i + 2 || arguments(&toks, i + 1, close).len() != 1 {
            continue;
        }
        let inner = f[toks[i + 2].start..toks[close - 1].end].to_string();
        let new = if text(&f, &toks[i]) == "SINGLE" {
            (operand_end(&f, &toks, i + 2) == Some(close - 1)).then(|| format!("@{inner}"))
        } else {
            let single = format!("{inner}#");
            tokenize(&single)
                .ok()
                .filter(|t| anchor_start(&single, t, t.len() - 1) == Some(0))
                .map(|_| single)
        };
        if let Some(new) = new {
            f.replace_range(toks[i].start..toks[close].end, &new);
        }
    }
}

// ---------------------------------------------------------------- ce refuză Excel

/// Ce fel de valoare e o expresie, cum o vede Excel când încarcă fișierul.
#[derive(Debug, Clone, Copy, PartialEq)]
enum Class {
    /// Poate fi o referință: celulă, nume, interval, uniune, `INDEX(…)`.
    Ref,
    /// Sigur o valoare: constantă, operație, `SUM(…)`.
    Value,
}

struct Refused;

struct Strict<'a> {
    f: &'a str,
    toks: Vec<Tok>,
    at: usize,
    depth: usize,
}

/// Funcțiile al căror rezultat poate fi o referință (`(INDEX(…),B1)` se deschide, `(SUM(…),B1)` nu).
const REF_FUNCTIONS: &str = "BYCOL BYROW CHOOSE CHOOSECOLS CHOOSEROWS COPILOT DETECTLANGUAGE DROP EUROCONVERT \
    EXPAND GROUPBY HSTACK IF IFS IMAGE INDEX INDIRECT ISOMITTED JIS LAMBDA LET MAKEARRAY MAP OFFSET PERCENTOF \
    PIVOTBY REDUCE REGEXEXTRACT REGEXREPLACE REGEXTEST SCAN SINGLE SWITCH TAKE TEXTAFTER TEXTBEFORE TEXTSPLIT \
    TOCOL TOROW TRANSLATE TRIMRANGE VSTACK WRAPCOLS WRAPROWS XLOOKUP YEN ANCHORARRAY";

/// Argumentul `i` trebuie să fie referință: cu o constantă acolo Excel refuză fișierul.
fn wants_reference(function: &str, i: usize) -> bool {
    match function {
        "ROW" | "COLUMN" | "AREAS" | "COUNTBLANK" | "FORMULATEXT" | "ISFORMULA" | "PHONETIC" | "OFFSET"
        | "COUNTIF" | "ANCHORARRAY" => i == 0,
        "SUMIF" | "AVERAGEIF" => i == 0 || i == 2,
        "COUNTIFS" => i % 2 == 0,
        "SUMIFS" | "AVERAGEIFS" | "MAXIFS" | "MINIFS" => i == 0 || i % 2 == 1,
        "CELL" | "RANK" | "RANK.AVG" | "RANK.EQ" => i == 1,
        "SUBTOTAL" => i >= 1,
        "AGGREGATE" => i >= 4,
        "DAVERAGE" | "DCOUNT" | "DCOUNTA" | "DGET" | "DMAX" | "DMIN" | "DPRODUCT" | "DSTDEV" | "DSTDEVP"
        | "DSUM" | "DVAR" | "DVARP" => i == 0,
        _ => false,
    }
}

/// (minim, maxim, pas) de argumente, pentru funcțiile care lipsesc din tabelul verificatorului.
const ARITY: &[(usize, usize, usize, &str)] = &[
    (0, 1, 1, "SHEET SHEETS"),
    (0, 5, 1, "RANDARRAY"),
    (1, 1, 1, "ACOT ACOTH ARABIC AREAS ASC ASINH ATANH BAHTTEXT BIN2DEC COT COTH CSC CSCH CUBESETCOUNT \
        DATESTRING DBCS ENCODEURL ERF.PRECISE ERFC ERFC.PRECISE ERROR.TYPE FACTDOUBLE FISHER \
        FISHERINV FORMULATEXT GAMMA GAMMALN GAMMALN.PRECISE GAUSS HEX2DEC IMABS IMAGINARY \
        IMARGUMENT IMCONJUGATE IMCOS IMCOSH IMCOT IMCSC IMCSCH IMEXP IMLN IMLOG10 IMLOG2 IMREAL \
        IMSEC IMSECH IMSIN IMSINH IMSQRT IMTAN INFO ISFORMULA ISTHAIDIGIT LENB MDETERM MINVERSE \
        MUNIT NORM.S.INV NORMSDIST NORMSINV OCT2DEC PHI PHONETIC ROUNDBAHTDOWN ROUNDBAHTUP SEC SECH \
        SINGLE SQRTPI THAIDAYOFWEEK THAIDIGIT THAIMONTHOFYEAR THAINUMSOUND THAINUMSTRING \
        THAISTRINGLENGTH THAIYEAR TRANSPOSE UNICHAR UNICODE WEBSERVICE ACOSH TYPE"),
    (1, 2, 1, "ARRAYTOTEXT BIN2HEX BIN2OCT CEILING.PRECISE CELL DEC2BIN DEC2HEX DEC2OCT DELTA DOLLAR ERF \
        FLOOR.PRECISE GESTEP HEX2BIN HEX2OCT HYPERLINK ISO.CEILING LEFTB OCT2BIN OCT2HEX RIGHTB \
        ROMAN USDOLLAR VALUETOTEXT"),
    (1, 3, 1, "CEILING.MATH FLOOR.MATH UNIQUE"),
    (1, 4, 1, "GROWTH LINEST LOGEST SEQUENCE SORT TREND"),
    (1, 254, 1, "MODE.MULT MODE.SNGL SKEW.P"),
    (1, 255, 1, "AVEDEV CUBEVALUE DEVSQ GEOMEAN HARMEAN IMPRODUCT IMSUM KURT MULTINOMIAL SKEW STDEVA STDEVPA \
        VARA VARPA"),
    (2, 2, 1, "BESSELI BESSELJ BESSELK BESSELY BITAND BITLSHIFT BITOR BITRSHIFT BITXOR CHIDIST CHIINV \
        CHISQ.DIST.RT CHISQ.INV CHISQ.INV.RT CHISQ.TEST CHITEST COMBINA CORREL COVAR COVARIANCE.P \
        COVARIANCE.S DECIMAL DOLLARDE DOLLARFR ECMA.CEILING EFFECT F.TEST FIELDVALUE FILTERXML \
        FREQUENCY FTEST FVSCHEDULE IMDIV IMPOWER IMSUB INTERCEPT MMULT NOMINAL NORM.S.DIST \
        NUMBERSTRING PEARSON PERCENTILE.EXC PERCENTILE.INC PERMUTATIONA QUARTILE.EXC QUARTILE.INC \
        RSQ SLOPE STEYX SUMX2MY2 SUMX2PY2 SUMXMY2 T.DIST.2T T.DIST.RT T.INV T.INV.2T TINV TRIMMEAN"),
    (2, 3, 1, "BASE COMPLEX CUBEMEMBER FILTER FINDB PERCENTRANK PERCENTRANK.EXC PERCENTRANK.INC RANK.AVG \
        RANK.EQ SEARCHB XIRR YEARFRAC Z.TEST ZTEST"),
    (2, 4, 1, "FORECAST.ETS.SEASONALITY NETWORKDAYS.INTL WORKDAY.INTL XMATCH"),
    (2, 5, 1, "CUBESET"),
    (2, 254, 1, "GETPIVOTDATA SORTBY STOCKHISTORY"),
    (3, 3, 1, "BINOM.INV CHISQ.DIST CONFIDENCE CONFIDENCE.NORM CONFIDENCE.T CONVERT CRITBINOM \
        CUBEMEMBERPROPERTY DAVERAGE DCOUNT DCOUNTA DGET DMAX DMIN DPRODUCT DSTDEV DSTDEVP DSUM DVAR \
        DVARP EXPON.DIST EXPONDIST F.DIST.RT F.INV F.INV.RT FDIST FINV FORECAST FORECAST.LINEAR \
        GAMMA.INV GAMMAINV LOGINV LOGNORM.INV LOGNORMDIST MIDB MIRR NEGBINOMDIST NORM.INV NORMINV \
        PDURATION POISSON POISSON.DIST RRI SLN STANDARDIZE T.DIST TBILLEQ TBILLPRICE TBILLYIELD \
        TDIST XNPV"),
    (3, 4, 1, "BINOM.DIST.RANGE COUPDAYBS COUPDAYS COUPDAYSNC COUPNCD COUPNUM COUPPCD CUBEKPIMEMBER \
        CUBERANKEDMEMBER PROB"),
    (3, 5, 1, "BETA.INV BETADIST BETAINV"),
    (3, 6, 1, "FORECAST.ETS FORECAST.ETS.STAT XLOOKUP"),
    (3, 7, 1, "FORECAST.ETS.CONFINT"),
    (3, 253, 2, "LET"),
    (3, 254, 1, "AGGREGATE SWITCH"),
    (3, 255, 1, "RTD"),
    (4, 4, 1, "BINOM.DIST BINOMDIST F.DIST GAMMA.DIST GAMMADIST HYPGEOMDIST ISPMT LOGNORM.DIST \
        NEGBINOM.DIST NORM.DIST NORMDIST REPLACEB SERIESSUM SYD T.TEST TTEST WEIBULL WEIBULL.DIST"),
    (4, 5, 1, "ACCRINTM DB DDB DISC INTRATE PRICEDISC RECEIVED YIELDDISC"),
    (4, 6, 1, "BETA.DIST IPMT PPMT"),
    (5, 5, 1, "HYPGEOM.DIST"),
    (5, 6, 1, "DURATION MDURATION PRICEMAT YIELDMAT"),
    (5, 7, 1, "VDB"),
    (6, 6, 1, "CUMIPMT CUMPRINC"),
    (6, 7, 1, "AMORDEGRC AMORLINC PRICE YIELD"),
    (6, 8, 1, "ACCRINT"),
    (7, 8, 1, "ODDLPRICE ODDLYIELD"),
    (8, 9, 1, "ODDFPRICE ODDFYIELD"),
];

impl Strict<'_> {
    fn tok(&self, i: usize) -> Option<Tok> {
        self.toks.get(i).copied()
    }

    fn peek(&self) -> Option<Tok> {
        self.tok(self.at)
    }

    fn op(&self) -> Option<&str> {
        self.peek().filter(|t| t.kind == Kind::Op).map(|t| text(self.f, &t))
    }

    fn take(&mut self, kind: Kind) -> bool {
        let yes = self.peek().is_some_and(|t| t.kind == kind);
        if yes {
            self.at += 1;
        }
        yes
    }

    fn expect(&mut self, kind: Kind) -> Result<(), Refused> {
        if self.take(kind) { Ok(()) } else { Err(Refused) }
    }

    /// `1:3`: numerele lipite de `:` sunt rânduri, nu valori.
    fn row(&self, i: usize) -> bool {
        let colon = |j: usize| is_op(self.f, self.toks.get(j), ":");
        self.tok(i).is_some_and(|t| text(self.f, &t).bytes().all(|b| b.is_ascii_digit()))
            && (colon(i + 1) || i.checked_sub(1).is_some_and(colon))
    }

    /// Termeni legați prin operatori aritmetici sau de comparație; cu vreun operator, e o valoare.
    fn expr(&mut self) -> Result<Class, Refused> {
        self.depth += 1;
        if self.depth > 64 {
            // Prea adâncă pentru verificare: o lăsăm cum e.
            self.at = self.toks.len();
            return Ok(Class::Ref);
        }
        let mut class = self.term()?;
        loop {
            match self.op() {
                Some(op @ ("+" | "-" | "*" | "/" | "^" | "&" | "=" | "<>" | "<" | ">" | "<=" | ">=")) => {
                    let times = op == "*";
                    self.at += 1;
                    // Excel deschide `1**2`.
                    if times && self.op() == Some("*") {
                        self.at += 1;
                    }
                    self.term()?;
                    class = Class::Value;
                }
                _ => break,
            }
        }
        if self.peek().is_some_and(|t| !matches!(t.kind, Kind::Close | Kind::Comma | Kind::Semi)) {
            return Err(Refused);
        }
        self.depth -= 1;
        Ok(class)
    }

    /// Semnele, apoi operandul cu intervalele, intersecțiile și `%`: `-A1:B2`, `A:A 1:1`, `A1:B2%`.
    fn term(&mut self) -> Result<Class, Refused> {
        let mut signs = 0;
        while matches!(self.op(), Some("+" | "-")) {
            // `+1:1` nu se deschide, deși `-1:1` și `+A:A` da.
            let plus = self.op() == Some("+");
            self.at += 1;
            signs += 1;
            if plus && self.row(self.at) {
                return Err(Refused);
            }
            if signs > 64 {
                return Ok(Class::Ref);
            }
        }
        let mut class = self.primary()?;
        while let Some(t) = self.peek() {
            let joins = match t.kind {
                Kind::Op if text(self.f, &t) == ":" => {
                    self.at += 1;
                    // `A1:B2.` (punct rămas la sfârșit) nu se deschide.
                    if self.peek().is_some_and(|n| n.kind == Kind::Word && text(self.f, &n).ends_with('.')) {
                        return Err(Refused);
                    }
                    true
                }
                Kind::Op if text(self.f, &t) == "%" => {
                    self.at += 1;
                    class = Class::Value;
                    continue;
                }
                // Intersecția: doar între referințe, despărțite prin spațiu.
                Kind::Word | Kind::Quoted | Kind::Open | Kind::Bracket => t.space_before,
                // `A:A 1:1`.
                Kind::Number => t.space_before && is_op(self.f, self.toks.get(self.at + 1), ":"),
                _ => false,
            };
            if !joins {
                break;
            }
            if class == Class::Value || self.primary()? == Class::Value {
                return Err(Refused);
            }
        }
        Ok(if signs > 0 { Class::Value } else { class })
    }

    /// `a,b,c` între paranteze: cu mai multe elemente e uniune, deci toate trebuie să fie referințe.
    fn union(&mut self) -> Result<Class, Refused> {
        let start = self.at;
        let mut first = self.expr()?;
        let end = self.at;
        if !matches!(self.peek().map(|t| t.kind), Some(Kind::Comma | Kind::Semi)) {
            return Ok(first);
        }
        // Semnul e îngăduit doar la primul element: `(-A1,B1)` se deschide, `(A1,-B1)` nu.
        self.at = start;
        while matches!(self.op(), Some("+" | "-")) {
            self.at += 1;
        }
        if self.at > start {
            first = self.expr()?;
        }
        self.at = end;
        let mut refused = first == Class::Value;
        while self.take(Kind::Comma) || self.take(Kind::Semi) {
            refused |= self.expr()? == Class::Value;
        }
        if refused { Err(Refused) } else { Ok(Class::Ref) }
    }

    fn primary(&mut self) -> Result<Class, Refused> {
        let at = self.at;
        let t = self.peek().ok_or(Refused)?;
        self.at += 1;
        match t.kind {
            Kind::Number if kind_at(&self.toks, self.at) == Some(Kind::Bang) => self.after_bang(),
            Kind::Number => {
                if !text(self.f, &t).parse::<f64>().is_ok_and(f64::is_finite) {
                    return Err(Refused);
                }
                Ok(if self.row(at) { Class::Ref } else { Class::Value })
            }
            Kind::Str => Ok(Class::Value),
            Kind::Error => {
                let error = text(self.f, &t);
                if !FILE_ERRORS.iter().any(|e| e.eq_ignore_ascii_case(error)) {
                    return Err(Refused);
                }
                Ok(if error.eq_ignore_ascii_case("#REF!") { Class::Ref } else { Class::Value })
            }
            Kind::Open => {
                let class = self.union()?;
                self.expect(Kind::Close)?;
                Ok(class)
            }
            Kind::BraceOpen => self.array(),
            Kind::Quoted => {
                // `'a':'b'!A1`.
                if self.op() == Some(":") {
                    self.at += 1;
                    if !(self.take(Kind::Quoted) || self.take(Kind::Word)) {
                        return Err(Refused);
                    }
                }
                self.after_bang()
            }
            Kind::Bracket => {
                let inner = text(self.f, &t);
                // `[1]Foaie!A1`, `[Buget.xlsx]Foaie!A1`: legătură externă (scriitorul păstrează doar valoarea).
                let glued = self.peek().is_some_and(|n| !n.space_before && matches!(n.kind, Kind::Word | Kind::Quoted));
                if inner[1..inner.len() - 1].parse::<usize>().is_ok() || glued {
                    if !(self.take(Kind::Word) || self.take(Kind::Quoted)) {
                        return Err(Refused);
                    }
                    return self.after_bang();
                }
                Ok(Class::Ref)
            }
            Kind::Word => self.word(t),
            _ => Err(Refused),
        }
    }

    fn word(&mut self, t: Tok) -> Result<Class, Refused> {
        let word = text(self.f, &t);
        // Un nume nu începe cu `?` sau `.`.
        if word.starts_with(['?', '.']) {
            return Err(Refused);
        }
        match self.peek() {
            // Un nume de foaie fără apostrofuri nu poate avea `$`.
            Some(n) if n.kind == Kind::Bang
                && (word.contains('$') || word.eq_ignore_ascii_case("TRUE") || word.eq_ignore_ascii_case("FALSE")) =>
            {
                Err(Refused)
            }
            Some(n) if n.kind == Kind::Bang => self.after_bang(),
            // Cu spațiu, `A1 (B1)` e intersecție, iar `SUM (A1)` apel.
            Some(n) if n.kind == Kind::Open && (!n.space_before || is_known_function(&base_name(word))) => {
                self.call(word)
            }
            Some(n) if n.kind == Kind::Bracket && !n.space_before => {
                self.at += 1;
                Ok(Class::Ref)
            }
            _ if word.eq_ignore_ascii_case("TRUE") || word.eq_ignore_ascii_case("FALSE") => Ok(Class::Value),
            _ => Ok(Class::Ref),
        }
    }

    /// Lista de argumente, de la `(` încolo.
    fn args(&mut self) -> Result<Vec<Option<Class>>, Refused> {
        self.expect(Kind::Open)?;
        let mut out = Vec::new();
        if self.take(Kind::Close) {
            return Ok(out);
        }
        loop {
            let empty = self.peek().is_some_and(|t| matches!(t.kind, Kind::Comma | Kind::Semi | Kind::Close));
            out.push(if empty { None } else { Some(self.expr()?) });
            if !(self.take(Kind::Comma) || self.take(Kind::Semi)) {
                self.expect(Kind::Close)?;
                return Ok(out);
            }
        }
    }

    /// `LET`/`LAMBDA` se deschid doar cu nume diferite, toate marcate `_xlpm.` (`(` e la `self.at`).
    fn bad_names(&self, function: &str) -> bool {
        if function != "LET" && function != "LAMBDA" {
            return false;
        }
        let Some(close) = closing(&self.toks, self.at) else { return false };
        let args = arguments(&self.toks, self.at, close);
        declared(self.f, &self.toks, function, &args)
            .is_none_or(|names| names.iter().any(|&n| !text(self.f, &self.toks[n]).starts_with("_xlpm.")))
    }

    fn call(&mut self, name: &str) -> Result<Class, Refused> {
        let function = base_name(name);
        let bad_names = self.bad_names(&function);
        let args = self.args()?;
        let limits = arg_limits(&function).or_else(|| {
            let row = ARITY.iter().find(|(.., names)| names.split_whitespace().any(|n| n == function));
            row.map(|&(min, max, step, _)| (min, max, step))
        });
        let wrong_count = limits
            .is_some_and(|(min, max, step)| args.len() < min || args.len() > max || (args.len() - min) % step != 0);
        // Și un argument lăsat gol ține loc de valoare: `COUNTIF(,1)`.
        let not_reference =
            args.iter().enumerate().any(|(i, c)| *c != Some(Class::Ref) && wants_reference(&function, i));
        if wrong_count || not_reference || bad_names {
            return Err(Refused);
        }
        if function == "SINGLE" {
            return Ok(args.first().copied().flatten().unwrap_or(Class::Ref));
        }
        let mut class = if !is_known_function(&function) || REF_FUNCTIONS.split_whitespace().any(|n| n == function) {
            Class::Ref
        } else {
            Class::Value
        };
        // `LAMBDA(x,x)(1)`.
        while function == "LAMBDA" && self.peek().is_some_and(|t| t.kind == Kind::Open && !t.space_before) {
            self.args()?;
            class = Class::Ref;
        }
        Ok(class)
    }

    /// Constantă matrice: doar constante, rânduri egale.
    fn array(&mut self) -> Result<Class, Refused> {
        let (mut width, mut first) = (1usize, None);
        loop {
            let signed = matches!(self.op(), Some("+" | "-"));
            if signed {
                self.at += 1;
            }
            let t = self.peek().ok_or(Refused)?;
            let constant = match t.kind {
                Kind::Number => true,
                Kind::Str | Kind::Error => !signed,
                Kind::Word => !signed && ["TRUE", "FALSE"].iter().any(|b| text(self.f, &t).eq_ignore_ascii_case(b)),
                _ => false,
            };
            if !constant {
                return Err(Refused);
            }
            self.at += 1;
            if self.take(Kind::Comma) {
                width += 1;
                continue;
            }
            if *first.get_or_insert(width) != width {
                return Err(Refused);
            }
            width = 1;
            if !self.take(Kind::Semi) {
                self.expect(Kind::BraceClose)?;
                return Ok(Class::Value);
            }
        }
    }

    fn after_bang(&mut self) -> Result<Class, Refused> {
        self.expect(Kind::Bang)?;
        let t = self.peek().ok_or(Refused)?;
        self.at += 1;
        match t.kind {
            Kind::Word if self.peek().is_some_and(|n| n.kind == Kind::Open && !n.space_before) => {
                self.args()?;
                Ok(Class::Ref)
            }
            Kind::Word | Kind::Number | Kind::Error => Ok(Class::Ref),
            _ => Err(Refused),
        }
    }
}

/// Verificatorul s-a oprit la un semn ASCII (`(U+007C)`), nu la o literă sau un emoji.
fn unknown_ascii(why: &str) -> bool {
    let code = why.split_once("(U+").and_then(|(_, rest)| rest.split_once(')'));
    code.and_then(|(hex, _)| u32::from_str_radix(hex, 16).ok()).is_some_and(|c| c < 0x80)
}

/// Excel refuză sigur fișierul cu această formulă (fără `=`, deja în forma de fișier).
pub fn refused(body: &str) -> bool {
    let toks = match tokenize(body) {
        Ok(toks) => toks,
        // `~`, `|`, `]`: semne pe care Excel nu le are deloc.
        Err(fail) => return fail.broken || unknown_ascii(&fail.why),
    };
    if toks.is_empty() {
        return true;
    }
    let mut p = Strict { f: body, toks, at: 0, depth: 0 };
    p.union().is_err() || p.at != p.toks.len()
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::xlsx_patch_formula::is_broken;

    #[test]
    fn typed_operators_get_their_file_form_and_come_back() {
        let cases = [
            ("A1#", "ANCHORARRAY(A1)"),
            ("SUM('Foaia 1'!$A$1#)+1", "SUM(ANCHORARRAY('Foaia 1'!$A$1))+1"),
            ("@A1", "SINGLE(A1)"),
            ("@A:A", "SINGLE(A:A)"),
            ("-@A1:A3", "-SINGLE(A1:A3)"),
            ("@@A1", "SINGLE(SINGLE(A1))"),
            ("@SUM(A1,@B1)", "SINGLE(SUM(A1,SINGLE(B1)))"),
            ("@A1#", "SINGLE(ANCHORARRAY(A1))"),
            ("\"a@b#\"&A1", "\"a@b#\"&A1"),
            ("LET(x,1,x+1)", "LET(_xlpm.x,1,_xlpm.x+1)"),
            ("LAMBDA(a_,b_,a_+b_)(1,2)", "LAMBDA(_xlpm.a_,_xlpm.b_,_xlpm.a_+_xlpm.b_)(1,2)"),
            ("Tabel1[@Preț]", "Tabel1[@Preț]"),
        ];
        for (typed, file) in cases {
            assert_eq!(file_form(typed), file, "{typed}");
            let written = crate::xlsx_patch_formula::as_read(&[&format!("={typed}")]).unwrap();
            if needs_typed_form(&written[0]) {
                assert_eq!(typed_form(&written[0]), typed, "{}", written[0]);
            }
        }
        // Ce nu se poate traduce rămâne neatins.
        for typed in ["1#", "A1@", "@", "LET(x,1)", "LET(x,1,x,2,x)"] {
            assert_eq!(file_form(typed), typed, "{typed}");
        }
    }

    /// Verdictul fiecăreia e cel dat de Excel la deschiderea fișierului.
    #[test]
    fn formulas_excel_refuses_become_text() {
        for bad in [
            "(1,2)", "(A1+1,B1)", "(A1,)", "(,A1)", "(\"a\",A1)", "(SUM(A1),2)", "(A1%,B1)", "((1),A1)", "({1},A1)",
            "{1+1}", "{1,2}(1)", "1#", "A#1", "#", "SUM(A:A)#", "@", "A1@", "1@5", "Date!@A1", "!A1",
            "#REF!A1", "#SPILL!", "#CALC!", "#FIELD!", "#BOGUS!", "1E+400", "1!=2", "1 || 2", "1|2", "~1", "%A1",
            "A1%:B2", "XLOOKUP(1)", "LET(x,1)", "LET(1,2,3)", "LET(x,1,x,2,x)", "ROW(1)",
            "COLUMN(\"a\")", "OFFSET(1,1,1)", "AREAS(1)", "SUMIF(1,1)", "COUNTIF({1,2},1)", "RANK(1,2)",
            "SUBTOTAL(9,1)", "COUNTBLANK(1)", "CELL(\"row\",1)", "AVERAGEIF(1,1)", "SUMIFS({1},A1,1)", "ROW(A1+1)",
            "ISFORMULA(1)", "FORMULATEXT(1)", "MAXIFS(1,A1,1)", "TRUE FALSE", "A1 {1}", "{1}:A1", "A1::B1", ":A1",
            "SUM(:)", "A1]", "A1 ,", ",A1", "A1,,B1", "(1)(2)", "SUM(A1)(1)", "SUM(A1) SUM(B1)", "SUM(A1)A1", "(A1)A1",
            "\"a\"A1", "%", "", "ANCHORARRAY(1)", "(A1,-B1)", "((-A1),B1)", "+1:1", "A1:B2.", "TRUE!A1", "SUM(1Trim!A1", "1Trim!A1+", "COUNTIF(,1)", "SUMIF(A1,1,)", "?a", "_xlfn.LET(_xlpm.x,1,_xlpm.x,2,_xlpm.x)",
        ] {
            assert!(is_broken(&format!("={bad}")), "{bad}");
        }
        for good in [
            "A1#", "@A1", "@A:A", "@(A1:A3)", "-@A1", "LET(x,1,x+1)", "LAMBDA(x,x+1)(2)", "(A1,B1)", "A1,B1",
            "(INDEX(A1:A3,1),B1)", "((A1,B1),C1)", "(A1,B1):C1", "-(A1,B1)", "(cota,B1)", "(-A1,B1)", "((A1),B1)",
            "(#REF!,A1)", "(A1 B1,C1)", "SUM((A1:A2,B1:B2))", "ISREF(1)", "ROWS(1)", "INDEX(1,1)", "SHEET(1)",
            "SUM(,)", "1 -2", "A1!B1", "A1(1)", "(A1):(B1)", "A:A:A", "Date!A1:Date!B2", "5!A1", "2024!A1",
            "IF(,,)", "A1 (B1:C3)", "SUM (A1)", "PI ()*2", "1**2", "{1,2;3,4}", "{-1,\"a\";TRUE,#N/A}",
            "SUM(1:3)+SUM($1:$2)+SUM(A:C)", "'Foaia 1'!#REF!", "tbl[[#This Row],[Preț]]", "[@Preț]*2", "[1]Foaie!A1",
            "ROW(INDIRECT(\"A1\"))", "COUNTIF(A1:A3,\">1\")", "SUMIF(A:A,1,B:B)", "#GETTING_DATA",
            "_xlfn.ANCHORARRAY(A1)", "_xlfn.LET(_xlpm.x,1,_xlpm.x)", "1.5E3+.5+5.+00012", "A1##", "(A1)#", "SUM(1Trim!A1)", "2024a!A1+1", "(-A1,B1)", "-A1:B2", "SUM(A1)+B1:B2", "1+A1:B2", "-1:1", "+A:A", "COUNTIF(A1,)", "LET(c,1,c)", "LET(A1,1,A1)", "A1:B2%", "SUM(A:A 1:1)",
        ] {
            assert!(!is_broken(&format!("={good}")), "{good}");
        }
    }

    /// `write` → citire → `write`: în fișier forma Excel, la citire forma tastată, a doua oară la fel.
    #[test]
    fn written_operators_read_back_as_typed_and_stay_the_same() {
        let typed = ["=A1#", "=@A1:A3", "=LET(x,1,x+1)", "=SUM(A1#)+@B1", "={1;2}", "=SUM({1;2},3)", "=(1,2)"];
        let dir = std::env::temp_dir().join(format!("pf-formule-tastate-{}", std::process::id()));
        std::fs::create_dir_all(&dir).unwrap();
        let path = |name: &str| dir.join(name).to_str().unwrap().to_string();
        let cells: serde_json::Map<String, serde_json::Value> =
            typed.iter().enumerate().map(|(i, f)| (format!("{i},0"), serde_json::json!({ "raw": f }))).collect();
        let model = serde_json::json!({ "title": "t", "sheets": [{ "id": "sheet-1", "name": "Foaia 1", "cells": cells }] });
        std::fs::write(path("1.json"), model.to_string()).unwrap();
        let save = |json: &str, out: &str| crate::xlsx_ops::xlsx_write(&path(json), &path(out)).unwrap().broken.count;
        let sheet_xml = |name: &str| {
            let mut zip = zip::ZipArchive::new(std::fs::File::open(path(name)).unwrap()).unwrap();
            let mut xml = String::new();
            std::io::Read::read_to_string(&mut zip.by_name("xl/worksheets/sheet1.xml").unwrap(), &mut xml).unwrap();
            xml
        };
        assert_eq!(save("1.json", "1.xlsx"), 1);
        let xml = sheet_xml("1.xlsx");
        for file_form in [
            ">_xlfn.ANCHORARRAY(A1)</f>",
            ">_xlfn.SINGLE(A1:A3)</f>",
            "<f>_xlfn.LET(_xlpm.x,1,_xlpm.x+1)</f>",
            ">SUM(_xlfn.ANCHORARRAY(A1))+_xlfn.SINGLE(B1)</f>",
            "<f>{1;2} </f>",
        ] {
            assert!(xml.contains(file_form), "{file_form}: {xml}");
        }
        assert!(!xml.contains("<f>(1,2)</f>"));

        let mut read = crate::xlsx_ops::xlsx_read(&path("1.xlsx")).unwrap();
        for (i, f) in typed.iter().enumerate() {
            let cell = &read.sheets[0].cells[&format!("{i},0")];
            assert_eq!((cell.raw.as_str(), cell.is_text), (*f, i == typed.len() - 1));
        }
        // Fără valorile memorate implicite ale scriitorului.
        read.sheets[0].cells.values_mut().for_each(|c| c.value = None);
        std::fs::write(path("2.json"), serde_json::to_string(&read).unwrap()).unwrap();
        save("2.json", "2.xlsx");
        assert_eq!(sheet_xml("2.xlsx"), xml);
        let _ = std::fs::remove_dir_all(&dir);
    }
}
