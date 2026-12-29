//! A small XML tree that can be written back as it was read. What nobody touched keeps its
//! names, its attributes and their order.

/// The name spaces of drawings and charts, with the prefixes the tree gives them.
pub const SPACES: [(&str, &str); 4] = [
    ("http://schemas.openxmlformats.org/drawingml/2006/main", "a"),
    (
        "http://schemas.openxmlformats.org/drawingml/2006/chart",
        "c",
    ),
    (
        "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing",
        "xdr",
    ),
    (
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
        "r",
    ),
];

#[derive(Debug, Clone, PartialEq, Eq)]
pub enum Kid {
    El(Tree),
    /// Letters as they stand in the file, `&amp;` and all.
    Text(String),
}

#[derive(Debug, Clone, PartialEq, Eq, Default)]
pub struct Tree {
    /// Name with its prefix.
    pub name: String,
    /// Values as they stand in the file.
    pub keys: Vec<(String, String)>,
    pub kids: Vec<Kid>,
}

pub fn escape(s: &str) -> String {
    let mut out = String::with_capacity(s.len());
    for c in s.chars() {
        match c {
            '&' => out.push_str("&amp;"),
            '<' => out.push_str("&lt;"),
            '>' => out.push_str("&gt;"),
            '"' => out.push_str("&quot;"),
            '\n' | '\r' | '\t' => out.push_str(&format!("&#{};", c as u32)),
            c if (c as u32) < 32 => {}
            c => out.push(c),
        }
    }
    out
}

pub fn unescape(s: &str) -> String {
    let mut out = String::with_capacity(s.len());
    let mut rest = s;
    while let Some(i) = rest.find('&') {
        out.push_str(&rest[..i]);
        rest = &rest[i..];
        let Some(end) = rest.find(';').filter(|e| *e < 12) else {
            out.push('&');
            rest = &rest[1..];
            continue;
        };
        let name = &rest[1..end];
        let sign = match name {
            "amp" => Some('&'),
            "lt" => Some('<'),
            "gt" => Some('>'),
            "quot" => Some('"'),
            "apos" => Some('\''),
            _ => name
                .strip_prefix("#x")
                .and_then(|h| u32::from_str_radix(h, 16).ok())
                .or_else(|| name.strip_prefix('#').and_then(|d| d.parse().ok()))
                .and_then(char::from_u32),
        };
        match sign {
            Some(c) => out.push(c),
            None => out.push_str(&rest[..=end]),
        }
        rest = &rest[end + 1..];
    }
    out.push_str(rest);
    out
}

/// Name without its prefix.
pub fn local(name: &str) -> &str {
    name.rsplit_once(':').map_or(name, |n| n.1)
}

struct Reader<'a> {
    rest: &'a str,
}

impl<'a> Reader<'a> {
    fn until(&mut self, end: &str) -> Option<&'a str> {
        let i = self.rest.find(end)?;
        let got = &self.rest[..i];
        self.rest = &self.rest[i + end.len()..];
        Some(got)
    }

    /// What stands between elements and means nothing.
    fn skip(&mut self) -> Option<()> {
        loop {
            self.rest = self.rest.trim_start();
            if self.rest.starts_with("<?") {
                self.until("?>")?;
            } else if self.rest.starts_with("<!--") {
                self.until("-->")?;
            } else {
                return Some(());
            }
        }
    }

    /// The inside of a tag up to `>`, which may stand in the value of an attribute.
    fn tag(&mut self) -> Option<&'a str> {
        let mut quote = None;
        for (i, b) in self.rest.bytes().enumerate() {
            match (quote, b) {
                (None, b'"' | b'\'') => quote = Some(b),
                (Some(q), b) if q == b => quote = None,
                (None, b'>') => {
                    let got = &self.rest[1..i];
                    self.rest = &self.rest[i + 1..];
                    return Some(got);
                }
                _ => {}
            }
        }
        None
    }

    fn element(&mut self, depth: usize) -> Option<Tree> {
        // `<!DOCTYPE` and the like have no place in these files.
        if depth > 200 || !self.rest.starts_with('<') || self.rest.starts_with("<!") {
            return None;
        }
        let tag = self.tag()?;
        let (tag, closed) = tag.strip_suffix('/').map_or((tag, false), |t| (t, true));
        let end = tag.find(char::is_whitespace).unwrap_or(tag.len());
        let mut node = Tree {
            name: tag[..end].to_string(),
            ..Default::default()
        };
        if node.name.is_empty() {
            return None;
        }
        let mut keys = tag[end..].trim();
        while !keys.is_empty() {
            let (key, after) = keys.split_once('=')?;
            let after = after.trim_start();
            let quote = after.chars().next().filter(|c| matches!(c, '"' | '\''))?;
            let (value, more) = after[1..].split_once(quote)?;
            let value = if quote == '\'' {
                value.replace('"', "&quot;")
            } else {
                value.to_string()
            };
            node.keys.push((key.trim().to_string(), value));
            keys = more.trim_start();
        }
        if closed {
            return Some(node);
        }
        loop {
            if self.rest.starts_with("</") {
                let name = self.tag()?;
                if name[1..].trim() != node.name {
                    return None;
                }
                break;
            } else if self.rest.starts_with("<!--") {
                self.until("-->")?;
            } else if let Some(r) = self.rest.strip_prefix("<![CDATA[") {
                self.rest = r;
                let text = escape(self.until("]]>")?);
                node.kids.push(Kid::Text(text));
            } else if self.rest.starts_with("<?") {
                self.until("?>")?;
            } else if self.rest.starts_with('<') {
                let kid = self.element(depth + 1)?;
                node.kids.push(Kid::El(kid));
            } else {
                let i = self.rest.find('<')?;
                node.kids.push(Kid::Text(self.rest[..i].to_string()));
                self.rest = &self.rest[i..];
            }
        }
        // Spaces between elements are the look of the file, not letters.
        if node.kids.iter().any(|k| matches!(k, Kid::El(_))) {
            node.kids
                .retain(|k| !matches!(k, Kid::Text(t) if t.trim().is_empty()));
        }
        Some(node)
    }
}

impl Tree {
    pub fn new(name: &str) -> Self {
        Self {
            name: name.to_string(),
            ..Default::default()
        }
    }

    /// Element with attributes: `Tree::with("a:off", &[("x", "0")])`.
    pub fn with(name: &str, keys: &[(&str, &str)]) -> Self {
        let mut t = Self::new(name);
        for (k, v) in keys {
            t.set(k, v);
        }
        t
    }

    /// Element with one other in it.
    pub fn around(name: &str, kid: Tree) -> Self {
        let mut t = Self::new(name);
        t.push(kid);
        t
    }

    pub fn read(text: &str) -> Option<Self> {
        let mut r = Reader {
            rest: text.trim_start_matches('\u{feff}'),
        };
        r.skip()?;
        r.element(0)
    }

    /// Reads and gives the elements of [`SPACES`] the prefixes this program writes, whatever the
    /// file calls them. The prefixes are declared at the root.
    pub fn read_known(text: &str) -> Option<Self> {
        let mut t = Self::read(text)?;
        t.rename(&[]);
        for (uri, prefix) in SPACES {
            if t.uses(prefix) {
                t.keys.push((format!("xmlns:{prefix}"), uri.to_string()));
            }
        }
        // Declarations come first, as programs that write these files do it.
        t.keys.sort_by_key(|k| !k.0.starts_with("xmlns"));
        Some(t)
    }

    fn uses(&self, prefix: &str) -> bool {
        let mine = |n: &str| {
            n.strip_prefix(prefix)
                .is_some_and(|rest| rest.starts_with(':'))
        };
        mine(&self.name)
            || self.keys.iter().any(|k| mine(&k.0))
            || self.elements().any(|k| k.uses(prefix))
    }

    /// `known`: prefixes in force around the element, with the ones they get.
    fn rename(&mut self, known: &[(String, Option<&'static str>)]) {
        let mut mine = known.to_vec();
        self.keys.retain(|(k, v)| {
            let prefix = match k.strip_prefix("xmlns") {
                Some("") => "",
                Some(p) if p.starts_with(':') => &p[1..],
                _ => return true,
            };
            let new = SPACES.iter().find(|s| s.0 == v).map(|s| s.1);
            mine.retain(|m| m.0 != prefix);
            mine.push((prefix.to_string(), new));
            new.is_none()
        });
        let named = |name: &str, plain: bool| {
            let (p, n) = match name.split_once(':') {
                Some(n) => n,
                None if plain => ("", name),
                None => return None,
            };
            mine.iter()
                .find(|m| m.0 == p)
                .and_then(|m| m.1)
                .map(|new| format!("{new}:{n}"))
        };
        if let Some(n) = named(&self.name, true) {
            self.name = n;
        }
        for (k, _) in &mut self.keys {
            if let Some(n) = named(k, false) {
                *k = n;
            }
        }
        for k in self.elements_mut() {
            k.rename(&mine);
        }
    }

    pub fn tag(&self) -> &str {
        local(&self.name)
    }

    pub fn elements(&self) -> impl DoubleEndedIterator<Item = &Tree> {
        self.kids.iter().filter_map(|k| match k {
            Kid::El(t) => Some(t),
            Kid::Text(_) => None,
        })
    }
    pub fn elements_mut(&mut self) -> impl DoubleEndedIterator<Item = &mut Tree> {
        self.kids.iter_mut().filter_map(|k| match k {
            Kid::El(t) => Some(t),
            Kid::Text(_) => None,
        })
    }

    /// First element in this one with that name, its prefix left out.
    pub fn child(&self, tag: &str) -> Option<&Tree> {
        self.elements().find(|k| k.tag() == tag)
    }
    pub fn child_mut(&mut self, tag: &str) -> Option<&mut Tree> {
        self.elements_mut().find(|k| k.tag() == tag)
    }
    /// The element at the end of a way through the tree.
    pub fn at(&self, way: &[&str]) -> Option<&Tree> {
        way.iter().try_fold(self, |t, tag| t.child(tag))
    }
    pub fn at_mut(&mut self, way: &[&str]) -> Option<&mut Tree> {
        way.iter().try_fold(self, |t, tag| t.child_mut(tag))
    }
    pub fn position(&self, tag: &str) -> Option<usize> {
        self.kids
            .iter()
            .position(|k| matches!(k, Kid::El(t) if t.tag() == tag))
    }

    pub fn get(&self, key: &str) -> Option<String> {
        self.keys
            .iter()
            .find(|k| k.0 == key)
            .map(|k| unescape(&k.1))
    }
    pub fn num(&self, key: &str) -> Option<f64> {
        self.get(key)?.trim_end_matches('%').parse().ok()
    }
    pub fn on(&self, key: &str) -> bool {
        matches!(self.get(key).as_deref(), Some("1" | "true"))
    }
    pub fn set(&mut self, key: &str, value: &str) {
        let value = escape(value);
        match self.keys.iter_mut().find(|k| k.0 == key) {
            Some(k) => k.1 = value,
            None => self.keys.push((key.to_string(), value)),
        }
    }
    pub fn unset(&mut self, key: &str) {
        self.keys.retain(|k| k.0 != key);
    }

    /// The letters straight in this element.
    pub fn text(&self) -> String {
        self.kids
            .iter()
            .filter_map(|k| match k {
                Kid::Text(t) => Some(unescape(t)),
                Kid::El(_) => None,
            })
            .collect()
    }
    pub fn set_text(&mut self, text: &str) {
        self.kids = vec![Kid::Text(
            // Line ends stay as they are between tags.
            text.chars()
                .map(|c| match c {
                    '&' => "&amp;".into(),
                    '<' => "&lt;".into(),
                    '>' => "&gt;".into(),
                    c => c.to_string(),
                })
                .collect(),
        )];
    }

    pub fn push(&mut self, kid: Tree) {
        self.kids.push(Kid::El(kid));
    }
    pub fn drop(&mut self, tags: &[&str]) {
        self.kids
            .retain(|k| !matches!(k, Kid::El(t) if tags.contains(&t.tag())));
    }

    /// Puts an element where `order` wants it: behind the last one that comes before it.
    pub fn put(&mut self, kid: Tree, order: &[&str]) -> &mut Tree {
        let rank = |tag: &str| order.iter().position(|o| *o == tag);
        let i = match rank(kid.tag()) {
            Some(mine) => self
                .kids
                .iter()
                .rposition(|k| matches!(k, Kid::El(t) if rank(t.tag()).is_some_and(|r| r <= mine)))
                .map_or(0, |i| i + 1),
            None => self.kids.len(),
        };
        self.kids.insert(i, Kid::El(kid));
        match &mut self.kids[i] {
            Kid::El(t) => t,
            Kid::Text(_) => unreachable!("an element was put there"),
        }
    }

    /// The element of that name, made in its place if there is none.
    pub fn need(&mut self, name: &str, order: &[&str]) -> &mut Tree {
        match self.position(local(name)) {
            Some(i) => match &mut self.kids[i] {
                Kid::El(t) => t,
                Kid::Text(_) => unreachable!("position gives elements"),
            },
            None => self.put(Tree::new(name), order),
        }
    }

    /// Visits this element and all in it.
    pub fn each_mut(&mut self, f: &mut dyn FnMut(&mut Tree)) {
        f(self);
        for k in self.elements_mut() {
            k.each_mut(f);
        }
    }
    pub fn each<'a>(&'a self, f: &mut dyn FnMut(&'a Tree)) {
        f(self);
        for k in self.elements() {
            k.each(f);
        }
    }

    pub fn write(&self, out: &mut String) {
        out.push('<');
        out.push_str(&self.name);
        for (k, v) in &self.keys {
            out.push(' ');
            out.push_str(k);
            out.push_str("=\"");
            out.push_str(v);
            out.push('"');
        }
        if self.kids.is_empty() {
            out.push_str("/>");
            return;
        }
        out.push('>');
        for k in &self.kids {
            match k {
                Kid::El(t) => t.write(out),
                Kid::Text(t) => out.push_str(t),
            }
        }
        out.push_str("</");
        out.push_str(&self.name);
        out.push('>');
    }
}

impl std::fmt::Display for Tree {
    fn fmt(&self, f: &mut std::fmt::Formatter) -> std::fmt::Result {
        let mut s = String::new();
        self.write(&mut s);
        f.write_str(&s)
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn what_is_read_is_written_back() {
        let x = r#"<a:p xmlns:a="u" k="1 &gt; 0"><a:t xml:space="preserve"> x &amp; y </a:t><a:e/></a:p>"#;
        let t = Tree::read(&format!("\u{feff}<?xml version=\"1.0\"?>\n<!-- hm -->{x}")).unwrap();
        assert_eq!(t.to_string(), x);
        assert_eq!(t.get("k").unwrap(), "1 > 0");
        assert_eq!(t.child("t").unwrap().text(), " x & y ");
        assert_eq!(
            Tree::read("<a>\n  <b>\n</b>\n</a>").unwrap().to_string(),
            "<a><b>\n</b></a>"
        );
        assert_eq!(
            Tree::read("<a b='say \"x\"'><![CDATA[1<2]]></a>")
                .unwrap()
                .to_string(),
            "<a b=\"say &quot;x&quot;\">1&lt;2</a>"
        );
        for bad in ["", "<a>", "<a></b>", "<a b=c/>", "<!DOCTYPE a><a/>"] {
            assert!(Tree::read(bad).is_none(), "{bad}");
        }
    }

    #[test]
    fn prefixes_become_the_known_ones() {
        let main = SPACES[0].0;
        let rel = SPACES[3].0;
        let t = Tree::read_known(&format!(
            r#"<sp k="1"><spPr xmlns="{main}"><ln/><x q:id="7" xmlns:q="{rel}"/></spPr><z:w xmlns:z="other"/></sp>"#
        ))
        .unwrap();
        assert_eq!(
            t.to_string(),
            format!(
                r#"<sp xmlns:a="{main}" xmlns:r="{rel}" k="1"><a:spPr><a:ln/><a:x r:id="7"/></a:spPr><z:w xmlns:z="other"/></sp>"#
            )
        );
    }

    #[test]
    fn elements_go_to_their_place() {
        let mut t = Tree::read("<a><one/><three/></a>").unwrap();
        let order = ["one", "two", "three"];
        t.need("two", &order).set("k", "a<b\n");
        t.need("two", &order).set("m", "2");
        t.put(Tree::new("zero"), &["zero", "one"]);
        t.drop(&["three"]);
        assert_eq!(
            t.to_string(),
            "<a><zero/><one/><two k=\"a&lt;b&#10;\" m=\"2\"/></a>"
        );
    }
}
