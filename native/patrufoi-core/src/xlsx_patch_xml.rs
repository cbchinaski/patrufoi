//! XML citit ca arbore de intervale peste textul original: ce nu se schimbă rămâne octet cu octet.

use quick_xml::events::Event;
use quick_xml::Reader;

#[derive(Debug)]
pub struct Node {
    pub start: usize,
    pub inner_start: usize,
    pub inner_end: usize,
    pub end: usize,
    /// Numele întreg, cu prefix.
    pub name: String,
    pub children: Vec<Node>,
}

#[derive(Debug)]
pub struct Doc {
    pub text: String,
    pub root: Node,
    bom: bool,
}

impl Doc {
    pub fn parse(bytes: &[u8]) -> Result<Doc, String> {
        let full = std::str::from_utf8(bytes).map_err(|_| "XML care nu e UTF-8".to_string())?;
        let (bom, text) = match full.strip_prefix('\u{feff}') {
            Some(rest) => (true, rest),
            None => (false, full),
        };
        let root = parse_tree(text)?;
        Ok(Doc { text: text.to_string(), root, bom })
    }

    pub fn raw(&self, node: &Node) -> &str {
        &self.text[node.start..node.end]
    }

    pub fn inner(&self, node: &Node) -> &str {
        &self.text[node.inner_start..node.inner_end]
    }

    pub fn start_tag(&self, node: &Node) -> &str {
        &self.text[node.start..node.inner_start]
    }

    pub fn attr(&self, node: &Node, name: &str) -> Option<String> {
        tag_attr(self.start_tag(node), name)
    }

    /// Textul unui element fără copii, cu entitățile rezolvate.
    pub fn text_of(&self, node: &Node) -> String {
        let inner = self.inner(node);
        match inner.strip_prefix("<![CDATA[").and_then(|s| s.strip_suffix("]]>")) {
            Some(data) => data.to_string(),
            None => unescape(&inner.replace("\r\n", "\n")),
        }
    }

    /// Între copii sunt doar spații (niciun comentariu, text sau instrucțiune care s-ar pierde).
    pub fn only_elements(&self, node: &Node) -> bool {
        let mut at = node.inner_start;
        for child in &node.children {
            if !self.text[at..child.start].trim().is_empty() {
                return false;
            }
            at = child.end;
        }
        self.text[at..node.inner_end].trim().is_empty()
    }

    /// Aplică înlocuirile; la aceeași poziție, inserările rămân în ordinea adăugării.
    pub fn apply(&self, mut edits: Vec<Edit>) -> Result<Vec<u8>, String> {
        edits.sort_by_key(|e| (e.start, e.end));
        let mut out = String::with_capacity(self.text.len() + 1024);
        if self.bom {
            out.push('\u{feff}');
        }
        let mut at = 0;
        for edit in &edits {
            if edit.start < at || edit.end > self.text.len() {
                return Err("editări XML suprapuse".into());
            }
            out.push_str(&self.text[at..edit.start]);
            out.push_str(&edit.text);
            at = edit.end;
        }
        out.push_str(&self.text[at..]);
        Ok(out.into_bytes())
    }
}

#[derive(Debug)]
pub struct Edit {
    pub start: usize,
    pub end: usize,
    pub text: String,
}

impl Edit {
    pub fn replace(node: &Node, text: String) -> Edit {
        Edit { start: node.start, end: node.end, text }
    }

    pub fn insert(at: usize, text: String) -> Edit {
        Edit { start: at, end: at, text }
    }

    pub fn start_tag(node: &Node, text: String) -> Edit {
        Edit { start: node.start, end: node.inner_start, text }
    }
}

impl Node {
    pub fn child(&self, name: &str) -> Option<&Node> {
        self.children.iter().find(|c| c.name == name)
    }

    pub fn all<'a>(&'a self, name: &'a str) -> impl Iterator<Item = &'a Node> + 'a {
        self.children.iter().filter(move |c| c.name == name)
    }

    pub fn is_empty_tag(&self) -> bool {
        self.inner_start == self.end
    }
}

fn parse_tree(text: &str) -> Result<Node, String> {
    let mut reader = Reader::from_str(text);
    let mut stack: Vec<Node> = Vec::new();
    let mut root: Option<Node> = None;
    let mut before = 0usize;
    loop {
        let event = reader.read_event().map_err(|e| format!("XML invalid: {e}"))?;
        let after = reader.buffer_position() as usize;
        match event {
            Event::Start(e) => {
                if stack.len() > 200 {
                    return Err("XML prea adânc".into());
                }
                let name = e.name().as_ref().to_string();
                stack.push(Node { start: before, inner_start: after, inner_end: after, end: after, name, children: Vec::new() });
            }
            Event::Empty(e) => {
                let name = e.name().as_ref().to_string();
                let node = Node { start: before, inner_start: after, inner_end: after, end: after, name, children: Vec::new() };
                attach(&mut stack, &mut root, node)?;
            }
            Event::End(_) => {
                let mut node = stack.pop().ok_or("XML invalid: închidere în plus")?;
                node.inner_end = before;
                node.end = after;
                attach(&mut stack, &mut root, node)?;
            }
            Event::DocType(_) => return Err("XML cu DTD".into()),
            Event::Eof => break,
            _ => {}
        }
        before = after;
    }
    if !stack.is_empty() {
        return Err("XML trunchiat".into());
    }
    let root = root.ok_or("XML fără element rădăcină")?;
    // Pozițiile trebuie să fie exacte: orice abatere ar tăia greșit fișierul.
    let tag = &text[root.start..root.inner_start];
    if !tag.starts_with('<') || !tag.ends_with('>') {
        return Err("poziții XML inconsistente".into());
    }
    Ok(root)
}

fn attach(stack: &mut [Node], root: &mut Option<Node>, node: Node) -> Result<(), String> {
    match stack.last_mut() {
        Some(parent) => parent.children.push(node),
        None if root.is_none() => *root = Some(node),
        None => return Err("XML cu două rădăcini".into()),
    }
    Ok(())
}

/// Un prefix folosit fără să fie declarat (XML-ul se citește, dar Office refuză fișierul).
pub fn undeclared_prefix(bytes: &[u8]) -> Result<Option<String>, String> {
    fn walk(doc: &Doc, node: &Node, known: &mut Vec<String>) -> Option<String> {
        let depth = known.len();
        let tag = doc.start_tag(node);
        let mut used = Vec::new();
        if tag.contains(':') {
            for attr in attr_spans(tag) {
                match attr.name.split_once(':') {
                    Some(("xmlns", prefix)) => known.push(prefix.to_string()),
                    Some((prefix, _)) => used.push(prefix),
                    None => {}
                }
            }
            used.extend(node.name.split_once(':').map(|n| n.0));
        }
        let bad = used
            .into_iter()
            .find(|p| *p != "xml" && !known.iter().any(|k| k == p))
            .map(str::to_string)
            .or_else(|| node.children.iter().find_map(|c| walk(doc, c, known)));
        known.truncate(depth);
        bad
    }
    let doc = Doc::parse(bytes)?;
    Ok(walk(&doc, &doc.root, &mut Vec::new()))
}

/// Aceeași verificare pe părțile schimbate dintr-un pachet.
pub fn check_prefixes<'a>(parts: impl IntoIterator<Item = (&'a String, &'a Vec<u8>)>) -> Result<(), String> {
    for (name, data) in parts {
        let xml = [".xml", ".rels", ".vml"].iter().any(|end| name.ends_with(end));
        if let Some(prefix) = if xml { undeclared_prefix(data)? } else { None } {
            return Err(format!("{name}: prefixul {prefix} nu e declarat"));
        }
    }
    Ok(())
}

pub struct AttrSpan<'a> {
    pub name: &'a str,
    /// Valoarea, fără ghilimele.
    pub value: (usize, usize),
    /// De la spațiul dinaintea numelui până după ghilimeaua de închidere.
    pub whole: (usize, usize),
}

/// Atributele unui tag de deschidere (`<c r="A1" s='2'/>`).
pub fn attr_spans(tag: &str) -> Vec<AttrSpan<'_>> {
    let mut out = Vec::new();
    each_attr(tag, |span| {
        out.push(span);
        true
    });
    out
}

/// Trece prin atribute, în ordine, cât timp `visit` întoarce `true`.
fn each_attr<'a>(tag: &'a str, mut visit: impl FnMut(AttrSpan<'a>) -> bool) {
    let b = tag.as_bytes();
    let space = |c: u8| matches!(c, b' ' | b'\t' | b'\r' | b'\n');
    let mut i = 1;
    while i < b.len() && !space(b[i]) && !matches!(b[i], b'/' | b'>') {
        i += 1;
    }
    loop {
        let whole_start = i;
        while i < b.len() && space(b[i]) {
            i += 1;
        }
        let name_start = i;
        while i < b.len() && !space(b[i]) && !matches!(b[i], b'=' | b'/' | b'>') {
            i += 1;
        }
        let name_end = i;
        if name_end == name_start {
            break;
        }
        while i < b.len() && space(b[i]) {
            i += 1;
        }
        if b.get(i) != Some(&b'=') {
            break;
        }
        i += 1;
        while i < b.len() && space(b[i]) {
            i += 1;
        }
        let Some(&quote @ (b'"' | b'\'')) = b.get(i) else { break };
        i += 1;
        let value_start = i;
        while i < b.len() && b[i] != quote {
            i += 1;
        }
        if i >= b.len() {
            break;
        }
        let span = AttrSpan { name: &tag[name_start..name_end], value: (value_start, i), whole: (whole_start, i + 1) };
        if !visit(span) {
            break;
        }
        i += 1;
    }
}

pub fn tag_attr(tag: &str, name: &str) -> Option<String> {
    let mut found = None;
    each_attr(tag, |a| {
        if a.name == name {
            found = Some(a.value);
        }
        found.is_none()
    });
    found.map(|(from, to)| {
        let value = &tag[from..to];
        if value.contains('&') { unescape(value) } else { value.to_string() }
    })
}

/// Pune, schimbă sau scoate (`None`) un atribut, fără să atingă restul tagului.
pub fn set_attr(tag: &str, name: &str, value: Option<&str>) -> String {
    let found = attr_spans(tag).into_iter().find(|a| a.name == name).map(|a| (a.value, a.whole));
    let mut out = tag.to_string();
    match (found, value) {
        (Some((v, _)), Some(new)) => {
            // Ghilimeaua existentă poate fi apostrof; `escape` acoperă ambele.
            out.replace_range(v.0..v.1, &escape_attr(new));
        }
        (Some((_, whole)), None) => out.replace_range(whole.0..whole.1, ""),
        (None, Some(new)) => {
            let at = if tag.ends_with("/>") { tag.len() - 2 } else { tag.len() - 1 };
            let at = tag[..at].trim_end().len();
            out.insert_str(at, &format!(" {name}=\"{}\"", escape_attr(new)));
        }
        (None, None) => {}
    }
    out
}

/// `<a .../>` devine `<a ...>`, ca să primească copii.
pub fn open_tag(tag: &str) -> String {
    match tag.strip_suffix("/>") {
        Some(head) => format!("{}>", head.trim_end()),
        None => tag.to_string(),
    }
}

pub fn escape_text(s: &str) -> String {
    let mut out = String::with_capacity(s.len());
    for c in s.chars() {
        match c {
            '&' => out.push_str("&amp;"),
            '<' => out.push_str("&lt;"),
            '>' => out.push_str("&gt;"),
            '\r' => out.push_str("&#13;"),
            _ => out.push(c),
        }
    }
    out
}

pub fn escape_attr(s: &str) -> String {
    escape_text(s)
        .replace('"', "&quot;")
        .replace('\'', "&apos;")
        .replace('\n', "&#10;")
        .replace('\t', "&#9;")
}

pub fn unescape(s: &str) -> String {
    quick_xml::escape::unescape(s).map_or_else(|_| s.to_string(), |v| v.into_owned())
}
