//! XML helpers shared by the Word and PowerPoint readers.

use quick_xml::escape::{resolve_predefined_entity, unescape};
use quick_xml::events::{BytesStart, BytesText, Event};

/// A `quick_xml` reader that returns each run of text as one event, with entities resolved.
///
/// `quick_xml` reports `A &amp; B` as three events. Handling only `Text` would drop the `&`.
pub struct Reader<'a> {
    inner: quick_xml::Reader<&'a [u8]>,
    pending: Option<Event<'a>>,
}

impl<'a> Reader<'a> {
    pub fn from_str(xml: &'a str) -> Self {
        Self {
            inner: quick_xml::Reader::from_str(xml),
            pending: None,
        }
    }

    pub fn error_position(&self) -> u64 {
        self.inner.error_position()
    }

    pub fn read_event(&mut self) -> Result<Event<'a>, quick_xml::Error> {
        if let Some(ev) = self.pending.take() {
            return Ok(ev);
        }
        let mut text = String::new();
        loop {
            let ev = self.inner.read_event()?;
            match &ev {
                Event::Text(t) => text.push_str(t.as_ref()),
                Event::CData(t) => text.push_str(t.as_ref()),
                Event::GeneralRef(r) => match r.resolve_char_ref() {
                    Ok(Some(c)) => text.push(c),
                    _ => text.push_str(resolve_predefined_entity(r.as_ref()).unwrap_or("")),
                },
                _ if text.is_empty() => return Ok(ev),
                _ => {
                    self.pending = Some(ev);
                    return Ok(Event::Text(BytesText::from_escaped(text)));
                }
            }
        }
    }
}

/// Return the value of the attribute called `suffix`, with or without a namespace prefix.
pub fn parse_attr(e: &BytesStart<'_>, suffix: &str) -> Option<String> {
    e.attributes().flatten().find_map(|attr| {
        let key: &str = attr.key.as_ref();
        let matches = key == suffix || key.rsplit_once(':').is_some_and(|(_, k)| k == suffix);
        matches.then(|| unescape_attr(&attr.value))
    })
}

fn unescape_attr(raw: &str) -> String {
    unescape(raw).map_or_else(|_| raw.to_string(), |v| v.into_owned())
}

/// `<Default>` entries of `[Content_Types].xml` for the extensions of `files` that are not in
/// `known`. Office refuses a file that has a part without a type.
pub fn media_types<'a>(files: impl Iterator<Item = &'a String>, known: &[&str]) -> String {
    let mut all: Vec<String> = files
        .filter_map(|f| Some(f.rsplit_once('.')?.1.to_ascii_lowercase()))
        .filter(|ext| !known.contains(&ext.as_str()))
        .collect();
    all.sort();
    all.dedup();
    all.iter()
        .map(|ext| {
            let kind = match ext.as_str() {
                "png" => "image/png",
                "jpg" | "jpeg" | "jfif" => "image/jpeg",
                "gif" => "image/gif",
                "bmp" | "dib" => "image/bmp",
                "tif" | "tiff" => "image/tiff",
                "svg" => "image/svg+xml",
                "emf" => "image/x-emf",
                "wmf" => "image/x-wmf",
                "webp" => "image/webp",
                "wdp" | "hdp" | "jxr" => "image/vnd.ms-photo",
                "ico" => "image/x-icon",
                "wav" => "audio/x-wav",
                "mp3" => "audio/mpeg",
                "m4a" => "audio/mp4",
                "wma" => "audio/x-ms-wma",
                "mp4" | "m4v" => "video/mp4",
                "mov" => "video/quicktime",
                "avi" => "video/x-msvideo",
                "wmv" => "video/x-ms-wmv",
                "mpg" | "mpeg" => "video/mpeg",
                _ => "application/octet-stream",
            };
            format!(
                r#"<Default Extension="{}" ContentType="{kind}"/>"#,
                escape(ext)
            )
        })
        .collect()
}

pub fn escape(s: &str) -> String {
    let mut out = String::with_capacity(s.len());
    for c in s.chars() {
        match c {
            '&' => out.push_str("&amp;"),
            '<' => out.push_str("&lt;"),
            '>' => out.push_str("&gt;"),
            '"' => out.push_str("&quot;"),
            '\n' => out.push_str("&#10;"),
            '\r' => out.push_str("&#13;"),
            '\t' => out.push_str("&#9;"),
            _ => out.push(c),
        }
    }
    out
}

/// An XML element. Names keep their prefix, as in `a:solidFill`.
#[derive(Clone, Debug, Default, PartialEq)]
pub struct Node {
    pub name: String,
    pub attrs: Vec<(String, String)>,
    pub kids: Vec<Item>,
}

#[derive(Clone, Debug, PartialEq)]
pub enum Item {
    Node(Node),
    Text(String),
}

impl Node {
    pub fn new(name: &str, attrs: &[(&str, &str)]) -> Self {
        Self {
            name: name.into(),
            attrs: attrs
                .iter()
                .map(|(k, v)| (k.to_string(), v.to_string()))
                .collect(),
            kids: Vec::new(),
        }
    }

    pub fn with(mut self, kid: Node) -> Self {
        self.kids.push(Item::Node(kid));
        self
    }

    /// Parse the root element of `xml`.
    pub fn parse(xml: &str) -> Option<Self> {
        let mut r = Reader::from_str(xml);
        let mut stack: Vec<Node> = Vec::new();
        loop {
            let (done, open) = match r.read_event().ok()? {
                Event::Start(e) => (from_start(&e), true),
                Event::Empty(e) => (from_start(&e), false),
                Event::End(_) => (stack.pop()?, false),
                Event::Text(t) => {
                    if let Some(top) = stack.last_mut() {
                        top.kids.push(Item::Text(t.as_ref().to_string()));
                    }
                    continue;
                }
                Event::Eof => return None,
                _ => continue,
            };
            if open {
                stack.push(done);
            } else if let Some(top) = stack.last_mut() {
                top.kids.push(Item::Node(done));
            } else {
                return Some(done);
            }
        }
    }

    pub fn to_xml(&self) -> String {
        let mut out = String::new();
        self.write(&mut out);
        out
    }

    fn write(&self, out: &mut String) {
        out.push('<');
        out.push_str(&self.name);
        for (k, v) in &self.attrs {
            out.push_str(&format!(" {k}=\"{}\"", escape(v)));
        }
        // The readers only store these when they see an end tag
        let needs_end = matches!(self.name.as_str(), "w:p" | "w:tc" | "a:p" | "a:tc" | "p:sp");
        if self.kids.is_empty() && !needs_end {
            out.push_str("/>");
            return;
        }
        out.push('>');
        for kid in &self.kids {
            match kid {
                Item::Node(n) => n.write(out),
                Item::Text(t) => {
                    for c in t.chars() {
                        match c {
                            '&' => out.push_str("&amp;"),
                            '<' => out.push_str("&lt;"),
                            '>' => out.push_str("&gt;"),
                            _ => out.push(c),
                        }
                    }
                }
            }
        }
        out.push_str(&format!("</{}>", self.name));
    }

    pub fn attr(&self, name: &str) -> Option<&str> {
        self.attrs
            .iter()
            .find(|(k, _)| k == name)
            .map(|(_, v)| v.as_str())
    }

    pub fn set_attr(&mut self, name: &str, value: &str) {
        match self.attrs.iter_mut().find(|(k, _)| k == name) {
            Some((_, v)) => *v = value.into(),
            None => self.attrs.push((name.into(), value.into())),
        }
    }

    pub fn nodes(&self) -> impl Iterator<Item = &Node> {
        self.kids.iter().filter_map(|k| match k {
            Item::Node(n) => Some(n),
            Item::Text(_) => None,
        })
    }

    pub fn nodes_mut(&mut self) -> impl Iterator<Item = &mut Node> {
        self.kids.iter_mut().filter_map(|k| match k {
            Item::Node(n) => Some(n),
            Item::Text(_) => None,
        })
    }

    pub fn child(&self, name: &str) -> Option<&Node> {
        self.nodes().find(|n| n.name == name)
    }

    pub fn child_mut(&mut self, name: &str) -> Option<&mut Node> {
        self.nodes_mut().find(|n| n.name == name)
    }

    /// Follow `path` down from this element.
    pub fn at(&self, path: &[&str]) -> Option<&Node> {
        path.iter().try_fold(self, |n, name| n.child(name))
    }

    /// Return the child called `name`, adding it as the first child if it is missing.
    pub fn child_or_first(&mut self, name: &str) -> &mut Node {
        if self.child(name).is_none() {
            self.kids.insert(0, Item::Node(Node::new(name, &[])));
        }
        self.child_mut(name).expect("child was just added")
    }

    pub fn remove(&mut self, name: &str) {
        self.kids
            .retain(|k| !matches!(k, Item::Node(n) if n.name == name));
    }

    /// Call `f` on this element and everything below it, parents first.
    pub fn visit_mut(&mut self, f: &mut dyn FnMut(&mut Node)) {
        f(self);
        for kid in self.nodes_mut() {
            kid.visit_mut(f);
        }
    }
}

fn from_start(e: &BytesStart<'_>) -> Node {
    Node {
        name: e.name().as_ref().to_string(),
        attrs: e
            .attributes()
            .flatten()
            .map(|a| (a.key.as_ref().to_string(), unescape_attr(&a.value)))
            .collect(),
        kids: Vec::new(),
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn text_keeps_entities_and_cdata() {
        let mut r = Reader::from_str("<a>x &amp; y &lt;&#233;&#x41;<![CDATA[<z>]]></a>");
        assert!(matches!(r.read_event(), Ok(Event::Start(_))));
        match r.read_event() {
            Ok(Event::Text(t)) => assert_eq!(t.as_ref() as &str, "x & y <éA<z>"),
            other => panic!("{other:?}"),
        }
        assert!(matches!(r.read_event(), Ok(Event::End(_))));
        assert!(matches!(r.read_event(), Ok(Event::Eof)));
    }

    #[test]
    fn tree_survives_a_round_trip() {
        let xml = r#"<a:b c="1 &amp; &quot;2&quot;"><d/>t &lt; u<e f="g">h</e></a:b>"#;
        let node = Node::parse(&format!("<?xml version=\"1.0\"?>\n{xml}")).unwrap();
        assert_eq!(node.attr("c"), Some("1 & \"2\""));
        assert_eq!(node.to_xml(), xml);
    }
}
