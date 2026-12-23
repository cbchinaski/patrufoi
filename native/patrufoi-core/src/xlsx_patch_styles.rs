//! `styles.xml` la petic: se clonează `<xf>`-ul celulei și se schimbă doar câmpurile diferite.

use crate::xlsx_ops::{self, SheetBorderEdge, SheetBorders, SheetCellStyle};
use crate::xlsx_patch_xml::{escape_attr, open_tag, set_attr, Doc, Edit, Node};

/// Stilul adus la o singură formă, ca două scrieri ale aceluiași lucru să fie egale.
/// `num_fmt_code` ajunge codul efectiv; categoria nu se mai compară separat.
pub fn normalize(style: Option<&SheetCellStyle>) -> SheetCellStyle {
    let mut s = style.cloned().unwrap_or_default();
    for flag in [&mut s.bold, &mut s.wrap, &mut s.italic, &mut s.underline, &mut s.strike] {
        *flag = flag.filter(|&on| on);
    }
    s.num_fmt_code = s
        .num_fmt_code
        .take()
        .or_else(|| s.num_fmt.as_deref().and_then(xlsx_ops::category_num_fmt_code).map(str::to_string))
        .filter(|c| !c.is_empty() && !c.eq_ignore_ascii_case("general"));
    s.num_fmt = None;
    let lower = |c: Option<String>| c.filter(|c| !c.is_empty()).map(|c| c.to_ascii_lowercase());
    s.color = lower(s.color.take());
    s.bg = lower(s.bg.take());
    s.font_name = s.font_name.take().filter(|n| !n.is_empty() && n != "Calibri");
    s.font_size = s.font_size.filter(|&v| v > 0.0 && v != 11.0);
    s.align = s.align.take().filter(|a| matches!(a.as_str(), "left" | "center" | "right"));
    s.valign = s.valign.take().filter(|a| matches!(a.as_str(), "top" | "center" | "bottom"));
    s.borders = s.borders.take().map(|mut b| {
        for edge in [&mut b.top, &mut b.right, &mut b.bottom, &mut b.left] {
            if let Some(e) = edge.as_mut() {
                e.color = lower(e.color.take());
            }
        }
        b
    });
    s.borders = s.borders.take().filter(|b| *b != SheetBorders::default());
    s
}

/// `base` cu câmpurile care diferă între `from` și `to` luate din `to`. Toate sunt normalizate.
pub fn overlay(base: &SheetCellStyle, from: &SheetCellStyle, to: &SheetCellStyle) -> SheetCellStyle {
    let mut out = base.clone();
    macro_rules! take {
        ($($field:ident),+) => {$(
            if from.$field != to.$field {
                out.$field = to.$field.clone();
            }
        )+};
    }
    take!(bold, align, bg, num_fmt_code, wrap, valign, color, font_name, font_size, italic, underline, strike);
    let edges = |s: &SheetCellStyle| s.borders.clone().unwrap_or_default();
    let (f, t, mut o) = (edges(from), edges(to), edges(base));
    if f.top != t.top {
        o.top = t.top;
    }
    if f.right != t.right {
        o.right = t.right;
    }
    if f.bottom != t.bottom {
        o.bottom = t.bottom;
    }
    if f.left != t.left {
        o.left = t.left;
    }
    out.borders = (o != SheetBorders::default()).then_some(o);
    out
}

fn argb(color: &str) -> Result<String, String> {
    let hex = color.trim_start_matches('#');
    if hex.len() == 6 && hex.bytes().all(|b| b.is_ascii_hexdigit()) {
        Ok(format!("FF{}", hex.to_ascii_uppercase()))
    } else {
        Err("culoare necunoscută".into())
    }
}

struct List {
    /// Poziția în `styleSheet`.
    index: usize,
    items: Vec<String>,
    original: usize,
}

impl List {
    fn load(doc: &Doc, prefix: &str, name: &str, item: &str) -> Result<List, String> {
        let full = format!("{prefix}{name}");
        let item = format!("{prefix}{item}");
        let index = doc
            .root
            .children
            .iter()
            .position(|c| c.name == full)
            .ok_or_else(|| format!("styles.xml fără {name}"))?;
        let node = &doc.root.children[index];
        if node.children.iter().any(|c| c.name != item) {
            return Err(format!("elemente necunoscute în {name}"));
        }
        let items: Vec<String> = node.children.iter().map(|c| doc.raw(c).to_string()).collect();
        let original = items.len();
        Ok(List { index, items, original })
    }

    /// Indicele unui element identic de la `from` încolo, altfel îl adaugă la coadă.
    fn intern(&mut self, item: String, from: usize) -> usize {
        match self.items.iter().skip(from).position(|i| *i == item) {
            Some(at) => at + from,
            None => {
                self.items.push(item);
                self.items.len() - 1
            }
        }
    }

    fn edits(&self, doc: &Doc, edits: &mut Vec<Edit>) {
        if self.items.len() == self.original {
            return;
        }
        let node = &doc.root.children[self.index];
        let tag = set_attr(doc.start_tag(node), "count", Some(&self.items.len().to_string()));
        let added = self.items[self.original..].concat();
        if node.is_empty_tag() {
            edits.push(Edit::replace(node, format!("{}{added}</{}>", open_tag(&tag), node.name)));
        } else {
            edits.push(Edit::start_tag(node, tag));
            edits.push(Edit::insert(node.inner_end, added));
        }
    }
}

pub struct Stylesheet {
    doc: Doc,
    prefix: String,
    fonts: List,
    fills: List,
    borders: List,
    xfs: List,
    /// (id, cod) din `<numFmts>`, apoi cele adăugate.
    num_fmts: Vec<(u32, String)>,
    original_num_fmts: usize,
}

impl Stylesheet {
    pub fn parse(bytes: &[u8]) -> Result<Stylesheet, String> {
        let doc = Doc::parse(bytes)?;
        let prefix = crate::xlsx_patch::main_prefix(&doc, "styleSheet")?;
        let fonts = List::load(&doc, &prefix, "fonts", "font")?;
        let fills = List::load(&doc, &prefix, "fills", "fill")?;
        let borders = List::load(&doc, &prefix, "borders", "border")?;
        let xfs = List::load(&doc, &prefix, "cellXfs", "xf")?;
        if xfs.items.is_empty() || fills.items.len() < 2 || fonts.items.is_empty() || borders.items.is_empty() {
            return Err("styles.xml incomplet".into());
        }
        let mut num_fmts = Vec::new();
        if let Some(list) = doc.root.child(&format!("{prefix}numFmts")) {
            for node in &list.children {
                let id = doc.attr(node, "numFmtId").and_then(|v| v.parse().ok());
                if let (Some(id), Some(code)) = (id, doc.attr(node, "formatCode")) {
                    num_fmts.push((id, code));
                }
            }
        }
        let original_num_fmts = num_fmts.len();
        Ok(Stylesheet { doc, prefix, fonts, fills, borders, xfs, num_fmts, original_num_fmts })
    }

    pub fn xf_count(&self) -> usize {
        self.xfs.items.len()
    }

    /// Indicele unui `<xf>` ca `old`, cu câmpurile care diferă între `from` și `to` luate din `to`.
    /// `drop_quote` scoate `quotePrefix` când celula nu mai e text.
    pub fn derive(
        &mut self,
        old: usize,
        from: &SheetCellStyle,
        to: &SheetCellStyle,
        drop_quote: bool,
    ) -> Result<usize, String> {
        let source = self.xfs.items.get(old).ok_or("indice de stil inexistent")?.clone();
        let xf = Doc::parse(source.as_bytes())?;
        let quoted = drop_quote && xf.attr(&xf.root, "quotePrefix").is_some_and(|v| v == "1" || v == "true");
        if from == to && !quoted {
            return Ok(old);
        }
        let id = |name: &str| xf.attr(&xf.root, name).and_then(|v| v.parse::<usize>().ok()).unwrap_or(0);
        let mut tag = xf.start_tag(&xf.root).to_string();
        if quoted {
            tag = set_attr(&tag, "quotePrefix", None);
        }

        if from.bold != to.bold
            || from.italic != to.italic
            || from.underline != to.underline
            || from.strike != to.strike
            || from.color != to.color
            || from.font_name != to.font_name
            || from.font_size != to.font_size
        {
            let font = self.font(id("fontId"), from, to)?;
            tag = set_attr(&tag, "fontId", Some(&font.to_string()));
            tag = set_attr(&tag, "applyFont", Some("1"));
        }
        if from.bg != to.bg {
            let p = &self.prefix;
            let fill = match &to.bg {
                Some(color) => {
                    let item = format!(
                        "<{p}fill><{p}patternFill patternType=\"solid\"><{p}fgColor rgb=\"{}\"/><{p}bgColor indexed=\"64\"/></{p}patternFill></{p}fill>",
                        argb(color)?
                    );
                    // Primele două umpleri sunt rezervate.
                    self.fills.intern(item, 2)
                }
                None => 0,
            };
            tag = set_attr(&tag, "fillId", Some(&fill.to_string()));
            tag = set_attr(&tag, "applyFill", Some("1"));
        }
        if from.borders != to.borders {
            let border = self.border(id("borderId"), from, to)?;
            tag = set_attr(&tag, "borderId", Some(&border.to_string()));
            tag = set_attr(&tag, "applyBorder", Some("1"));
        }
        if from.num_fmt_code != to.num_fmt_code {
            let num_fmt = self.num_fmt(to.num_fmt_code.as_deref());
            tag = set_attr(&tag, "numFmtId", Some(&num_fmt.to_string()));
            tag = set_attr(&tag, "applyNumberFormat", Some("1"));
        }

        let mut children: Vec<String> = xf.root.children.iter().map(|c| xf.raw(c).to_string()).collect();
        if from.align != to.align || from.valign != to.valign || from.wrap != to.wrap {
            let name = format!("{}alignment", self.prefix);
            let at = xf.root.children.iter().position(|c| c.name == name);
            let mut alignment = match at {
                Some(i) => children[i].clone(),
                None => format!("<{name}/>"),
            };
            let parsed = Doc::parse(alignment.as_bytes())?;
            let mut start = parsed.start_tag(&parsed.root).to_string();
            let rest = alignment[start.len()..].to_string();
            if from.align != to.align {
                start = set_attr(&start, "horizontal", to.align.as_deref());
            }
            if from.valign != to.valign {
                start = set_attr(&start, "vertical", to.valign.as_deref());
            }
            if from.wrap != to.wrap {
                start = set_attr(&start, "wrapText", to.wrap.map(|_| "1"));
            }
            alignment = start + &rest;
            let empty = crate::xlsx_patch_xml::attr_spans(&alignment).is_empty();
            match (at, empty) {
                (Some(i), true) => {
                    children.remove(i);
                }
                (Some(i), false) => children[i] = alignment,
                (None, false) => children.insert(0, alignment),
                (None, true) => {}
            }
            tag = set_attr(&tag, "applyAlignment", Some("1"));
        }

        let item = if children.is_empty() {
            match tag.strip_suffix("/>") {
                Some(_) => tag,
                None => format!("{}/>", tag.trim_end_matches('>')),
            }
        } else {
            format!("{}{}</{}>", open_tag(&tag), children.concat(), xf.root.name)
        };
        Ok(self.xfs.intern(item, 0))
    }

    fn font(&mut self, old: usize, from: &SheetCellStyle, to: &SheetCellStyle) -> Result<usize, String> {
        const ORDER: [&str; 15] = [
            "b", "i", "strike", "condense", "extend", "outline", "shadow", "u", "vertAlign", "sz", "color", "name",
            "family", "charset", "scheme",
        ];
        let source = self.fonts.items.get(old).ok_or("indice de font inexistent")?.clone();
        let doc = Doc::parse(source.as_bytes())?;
        let p = self.prefix.clone();
        let mut parts: Vec<(usize, String)> = Vec::new();
        for child in &doc.root.children {
            let local = child.name.strip_prefix(&p).unwrap_or(&child.name);
            let rank = ORDER.iter().position(|o| *o == local).ok_or("font cu elemente necunoscute")?;
            parts.push((rank, doc.raw(child).to_string()));
        }
        let mut set = |names: &[&str], new: Option<(&str, String)>| {
            parts.retain(|(rank, _)| !names.contains(&ORDER[*rank]));
            if let Some((name, attrs)) = new {
                let rank = ORDER.iter().position(|o| *o == name).unwrap_or(ORDER.len());
                parts.push((rank, format!("<{p}{name}{attrs}/>")));
            }
        };
        let flag = |on: Option<bool>, name: &'static str| on.map(|_| (name, String::new()));
        if from.bold != to.bold {
            set(&["b"], flag(to.bold, "b"));
        }
        if from.italic != to.italic {
            set(&["i"], flag(to.italic, "i"));
        }
        if from.strike != to.strike {
            set(&["strike"], flag(to.strike, "strike"));
        }
        if from.underline != to.underline {
            set(&["u"], flag(to.underline, "u"));
        }
        if from.font_size != to.font_size {
            set(&["sz"], Some(("sz", format!(" val=\"{}\"", to.font_size.unwrap_or(11.0)))));
        }
        if from.color != to.color {
            let color = match &to.color {
                Some(c) => Some(("color", format!(" rgb=\"{}\"", argb(c)?))),
                None => None,
            };
            set(&["color"], color);
        }
        if from.font_name != to.font_name {
            // `scheme` ar face Excel să ia fontul temei în locul numelui ales.
            let name = escape_attr(to.font_name.as_deref().unwrap_or("Calibri"));
            set(&["name", "family", "charset", "scheme"], Some(("name", format!(" val=\"{name}\""))));
        }
        parts.sort_by_key(|(rank, _)| *rank);
        let inner: String = parts.into_iter().map(|(_, xml)| xml).collect();
        Ok(self.fonts.intern(format!("<{p}font>{inner}</{p}font>"), 0))
    }

    fn border(&mut self, old: usize, from: &SheetCellStyle, to: &SheetCellStyle) -> Result<usize, String> {
        let source = self.borders.items.get(old).ok_or("indice de chenar inexistent")?.clone();
        let doc = Doc::parse(source.as_bytes())?;
        let p = self.prefix.clone();
        const ORDER: [&[&str]; 7] =
            [&["left", "start"], &["right", "end"], &["top"], &["bottom"], &["diagonal"], &["vertical"], &["horizontal"]];
        let mut parts: Vec<(usize, String, String)> = Vec::new();
        for child in &doc.root.children {
            let local = child.name.strip_prefix(&p).unwrap_or(&child.name);
            let rank = ORDER.iter().position(|names| names.contains(&local)).ok_or("chenar necunoscut")?;
            parts.push((rank, local.to_string(), doc.raw(child).to_string()));
        }
        let f = from.borders.clone().unwrap_or_default();
        let t = to.borders.clone().unwrap_or_default();
        let sides: [(usize, &Option<SheetBorderEdge>, &Option<SheetBorderEdge>); 4] =
            [(0, &f.left, &t.left), (1, &f.right, &t.right), (2, &f.top, &t.top), (3, &f.bottom, &t.bottom)];
        for (rank, was, now) in sides {
            if was == now {
                continue;
            }
            let name = parts
                .iter()
                .find(|(r, ..)| *r == rank)
                .map_or_else(|| ORDER[rank][0].to_string(), |(_, n, _)| n.clone());
            let xml = match now {
                None => format!("<{p}{name}/>"),
                Some(edge) => {
                    let color = match &edge.color {
                        Some(c) => format!("<{p}color rgb=\"{}\"/>", argb(c)?),
                        None => format!("<{p}color auto=\"1\"/>"),
                    };
                    format!("<{p}{name} style=\"{}\">{color}</{p}{name}>", escape_attr(&edge.style))
                }
            };
            parts.retain(|(r, ..)| *r != rank);
            parts.push((rank, name, xml));
        }
        parts.sort_by_key(|(rank, ..)| *rank);
        let inner: String = parts.into_iter().map(|(.., xml)| xml).collect();
        let item = format!("{}{inner}</{}>", open_tag(doc.start_tag(&doc.root)), doc.root.name);
        Ok(self.borders.intern(item, 0))
    }

    fn num_fmt(&mut self, code: Option<&str>) -> u32 {
        let Some(code) = code else { return 0 };
        // 14 și 22 urmează data regională, ca la scriitor.
        match code {
            "mm-dd-yy" => return 14,
            "m/d/yy h:mm" => return 22,
            _ => {}
        }
        if let Some((id, _)) = self.num_fmts.iter().find(|(_, c)| c == code) {
            return *id;
        }
        let builtin = [1, 2, 3, 4, 9, 10, 11, 12, 13, 45, 46, 47, 48, 49]
            .into_iter()
            .find(|&id| {
                xlsx_ops::builtin_num_fmt_code(id) == Some(code) && !self.num_fmts.iter().any(|(i, _)| *i == id)
            });
        if let Some(id) = builtin {
            return id;
        }
        let id = self.num_fmts.iter().map(|(id, _)| *id).max().unwrap_or(0).max(163) + 1;
        self.num_fmts.push((id, code.to_string()));
        id
    }

    /// `styles.xml` nou, sau `None` dacă nu s-a adăugat nimic.
    pub fn finish(&self) -> Result<Option<Vec<u8>>, String> {
        let mut edits = Vec::new();
        for list in [&self.fonts, &self.fills, &self.borders, &self.xfs] {
            list.edits(&self.doc, &mut edits);
        }
        if self.num_fmts.len() > self.original_num_fmts {
            let p = &self.prefix;
            let added: String = self.num_fmts[self.original_num_fmts..]
                .iter()
                .map(|(id, code)| format!("<{p}numFmt numFmtId=\"{id}\" formatCode=\"{}\"/>", escape_attr(code)))
                .collect();
            let name = format!("{p}numFmts");
            let root: &Node = &self.doc.root;
            match root.child(&name) {
                Some(node) => {
                    let count = node.children.len() + self.num_fmts.len() - self.original_num_fmts;
                    let tag = set_attr(self.doc.start_tag(node), "count", Some(&count.to_string()));
                    if node.is_empty_tag() {
                        edits.push(Edit::replace(node, format!("{}{added}</{name}>", open_tag(&tag))));
                    } else {
                        edits.push(Edit::start_tag(node, tag));
                        edits.push(Edit::insert(node.inner_end, added));
                    }
                }
                None => {
                    let count = self.num_fmts.len() - self.original_num_fmts;
                    edits.push(Edit::insert(root.inner_start, format!("<{name} count=\"{count}\">{added}</{name}>")));
                }
            }
        }
        if edits.is_empty() {
            return Ok(None);
        }
        self.doc.apply(edits).map(Some)
    }
}

/// Stilul fiecărui `<xf>` din original, cum îl vede citirea.
pub fn parsed_styles(styles: &str, theme: &str) -> Vec<SheetCellStyle> {
    xlsx_ops::parse_styles_with_theme(styles, theme)
}
