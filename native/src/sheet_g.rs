//! Grammar G validator for worksheet XML (design memo v4, section 3.2).
//!
//! A worksheet is "inside G" only if every rule W0-W9 and S1-S5 holds; otherwise the
//! answer is NOT_SURE with a rule code and the Python oracle runs instead. quick-xml is
//! used only to find token boundaries: every token's raw bytes are re-checked here
//! against the exact grammar, so nothing relies on validation that quick-xml may or may
//! not do (memo 3.2). Anything not explicitly allowed is NOT_SURE (W9).
//!
//! The walker reports every cell of the one root-level main:sheetData to a Sink, which
//! the ports (N1, N2, N3) use. No diagnostics leave this module: only NotSure codes.
use quick_xml::events::Event;
use quick_xml::reader::Reader;

pub const MAIN_NS: &[u8] = b"http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const XML_NS: &[u8] = b"http://www.w3.org/XML/1998/namespace";
const XMLNS_NS: &[u8] = b"http://www.w3.org/2000/xmlns/";

pub const MAX_NCNAME: usize = 64;
pub const MAX_QNAME: usize = 129;
pub const MAX_COMMENT: usize = 64 * 1024;
pub const MAX_VALUE: usize = 1024 * 1024;
pub const MAX_DEPTH: usize = 64;
pub const MAX_ATTRS: usize = 64;
pub const MAX_REF_DIGITS: usize = 8;
pub const MAX_NS_VALUE: usize = 2048;
pub const MAX_ROW: u32 = 1_048_576;

/// The only negative answer: "not sure, let Python decide", with a rule code.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct NotSure(pub &'static str);
pub type G<T> = Result<T, NotSure>;

#[inline]
fn ns<T>(code: &'static str) -> G<T> {
    Err(NotSure(code))
}

/// Formula facts of one cell (its only direct main:f; S5 allows at most one).
/// Attribute values are raw = decoded (G refuses references in these attributes).
#[derive(Debug, Clone, Default)]
pub struct FInfo {
    pub t_shared: bool,
    pub ref_attr: Option<Vec<u8>>,
    pub si: Option<Vec<u8>>,
    pub text_nonempty: bool,
    /// The decoded text has at least one character in #x21-#x7E.
    pub body_visible: bool,
}

/// One cell of the root-level sheetData (always a direct row child in G).
#[derive(Debug, Clone, Default)]
pub struct CellInfo {
    pub row: u32,
    pub col: u32,
    pub f: Option<FInfo>,
    pub v_nonempty: bool,
    pub is_present: bool,
    /// Some text of main:is is non-empty: a direct main:t child, or a main:t child of a
    /// direct main:r run (phonetic runs main:rPh do not count; Excel does not show them).
    pub is_t_nonempty: bool,
    /// The cell's unprefixed t attribute is exactly "s" (shared string: main:v is an index).
    pub t_s: bool,
    /// Byte spans in the input, only for sinks with READ_FACTS: the raw values of the
    /// unprefixed t and s attributes and the raw character data of main:v.
    pub t_at: Option<(usize, usize)>,
    pub s_at: Option<(usize, usize)>,
    pub v_at: Option<(usize, usize)>,
}

pub trait Sink {
    fn cell(&mut self, c: &CellInfo) -> G<()>;
    const READ_FACTS: bool = false;
}

/// Sink that ignores cells (validator alone, N2).
pub struct NoSink;
impl Sink for NoSink {
    #[inline]
    fn cell(&mut self, _c: &CellInfo) -> G<()> {
        Ok(())
    }
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum Kind {
    Outside,
    SheetData,
    Row,
    C,
    F,
    V,
    Is,
    IsT,
    /// main:r run directly or indirectly under main:is
    IsRun,
    IsOther,
    RPr,
    RunProp,
}

struct El {
    q0: usize,
    q1: usize,
    kind: Kind,
    ns_mark: usize,
    seen_f: bool,
    seen_v: bool,
    seen_is: bool,
    /// main:t whose text is part of the inline string (see CellInfo::is_t_nonempty)
    counts_text: bool,
}

#[derive(Clone, Copy)]
struct Attr {
    q0: usize,
    q1: usize,
    colon: Option<usize>,
    v0: usize,
    v1: usize,
    has_amp: bool,
}

#[inline]
fn is_s(b: u8) -> bool {
    b == b' ' || b == b'\t' || b == b'\n'
}

#[inline]
fn is_xml_char(cp: u32) -> bool {
    cp == 0x9
        || cp == 0xA
        || cp == 0xD
        || (0x20..=0xD7FF).contains(&cp)
        || (0xE000..=0xFFFD).contains(&cp)
        || (0x10000..=0x10FFFF).contains(&cp)
}

/// W0: valid UTF-8, no BOM, every code point a valid XML 1.0 character. Literal CR is
/// let through here. Where it is allowed (memo v5 §14.2): whitespace outside the root
/// element (coordinator decision 2026-12-11, msg_f149e9fea166), character data of any
/// element, and structural whitespace (CR counts as whitespace there). Where it is
/// refused, the refusing check names it: W4.attr_ws (tag whitespace), W4.end (end tags),
/// W1.decl (the declaration), W0.cr (attribute values and comments).
pub fn w0(input: &[u8]) -> G<()> {
    if std::str::from_utf8(input).is_err() {
        return ns("W0.utf8");
    }
    if input.starts_with(&[0xEF, 0xBB, 0xBF]) {
        return ns("W0.bom");
    }
    let n = input.len();
    let mut i = 0;
    while i < n {
        let b = input[i];
        if b < 0x80 {
            if b < 0x20 && b != b'\t' && b != b'\n' && b != b'\r' {
                return ns("W0.char");
            }
            i += 1;
        } else if b == 0xEF && i + 2 < n && input[i + 1] == 0xBF && (input[i + 2] == 0xBE || input[i + 2] == 0xBF) {
            // U+FFFE / U+FFFF are not XML characters (surrogates cannot occur in valid UTF-8).
            return ns("W0.char");
        } else {
            i += 1;
        }
    }
    Ok(())
}

#[inline]
fn nc_start(b: u8) -> bool {
    b.is_ascii_alphabetic() || b == b'_'
}
#[inline]
fn nc_char(b: u8) -> bool {
    b.is_ascii_alphanumeric() || b == b'_' || b == b'.' || b == b'-'
}

/// W3: QName = NCName | NCName ':' NCName, ASCII only, caps. Returns (end, colon).
fn parse_qname(s: &[u8], start: usize) -> G<(usize, Option<usize>)> {
    let n = s.len();
    let mut i = start;
    if i >= n || !nc_start(s[i]) {
        return ns("W3.name");
    }
    i += 1;
    while i < n && nc_char(s[i]) {
        i += 1;
    }
    if i - start > MAX_NCNAME {
        return ns("W3.name_len");
    }
    let mut colon = None;
    if i < n && s[i] == b':' {
        colon = Some(i);
        let l0 = i + 1;
        i = l0;
        if i >= n || !nc_start(s[i]) {
            return ns("W3.name");
        }
        i += 1;
        while i < n && nc_char(s[i]) {
            i += 1;
        }
        if i - l0 > MAX_NCNAME {
            return ns("W3.name_len");
        }
    }
    if i - start > MAX_QNAME {
        return ns("W3.name_len");
    }
    Ok((i, colon))
}

/// W7: one reference starting at s[i] == '&'. Returns (index after ';', code point).
fn parse_ref(s: &[u8], i: usize) -> G<(usize, u32)> {
    let n = s.len();
    let rest = &s[i + 1..];
    for (name, cp) in [(&b"amp;"[..], 0x26u32), (b"lt;", 0x3C), (b"gt;", 0x3E), (b"quot;", 0x22), (b"apos;", 0x27)] {
        if rest.starts_with(name) {
            return Ok((i + 1 + name.len(), cp));
        }
    }
    if rest.first() != Some(&b'#') {
        return ns("W7.ref");
    }
    let (hex, d0) = if rest.get(1) == Some(&b'x') { (true, i + 3) } else { (false, i + 2) };
    let mut j = d0;
    let mut v: u64 = 0;
    while j < n {
        let b = s[j];
        let d = if hex {
            match b {
                b'0'..=b'9' => (b - b'0') as u64,
                b'a'..=b'f' => (b - b'a' + 10) as u64,
                b'A'..=b'F' => (b - b'A' + 10) as u64,
                _ => break,
            }
        } else {
            match b {
                b'0'..=b'9' => (b - b'0') as u64,
                _ => break,
            }
        };
        v = v * if hex { 16 } else { 10 } + d;
        j += 1;
        if j - d0 > MAX_REF_DIGITS {
            return ns("W7.ref_digits");
        }
    }
    if j == d0 || j >= n || s[j] != b';' {
        return ns("W7.ref");
    }
    if v > 0x10FFFF || !is_xml_char(v as u32) {
        return ns("W7.ref_char");
    }
    Ok((j + 1, v as u32))
}

#[inline]
fn utf8_len(cp: u32) -> usize {
    if cp < 0x80 {
        1
    } else if cp < 0x800 {
        2
    } else if cp < 0x10000 {
        3
    } else {
        4
    }
}

struct TextStats {
    decoded_len: usize,
    visible: bool,
}

/// W8 (character data): no '<', no literal "]]>", '&' only as a W7 reference,
/// decoded length within the cap. Also reports whether a #x21-#x7E character occurs.
fn scan_text(raw: &[u8]) -> G<TextStats> {
    let n = raw.len();
    let mut i = 0;
    let mut len = 0usize;
    let mut visible = false;
    while i < n {
        let b = raw[i];
        if b == b'&' {
            let (j, cp) = parse_ref(raw, i)?;
            len += utf8_len(cp);
            if (0x21..=0x7E).contains(&cp) {
                visible = true;
            }
            i = j;
            continue;
        }
        if b == b'<' {
            return ns("W8.lt");
        }
        // EM-10 (memo v5 §14): a literal CR in character data is allowed. lxml turns CRLF
        // and lone CR into LF; that never makes text empty and never adds or removes a
        // character in #x21-#x7E, which is all the ports read (§14.3). Raw length is counted,
        // which is >= the normalized length (conservative cap).
        if b == b']' && i + 2 < n && raw[i + 1] == b']' && raw[i + 2] == b'>' {
            return ns("W8.cdata_end");
        }
        if (0x21..=0x7E).contains(&b) {
            visible = true;
        }
        len += 1;
        i += 1;
    }
    if len > MAX_VALUE {
        return ns("W8.text_len");
    }
    Ok(TextStats { decoded_len: len, visible })
}

/// W5: attribute value raw bytes (between the quotes). Returns whether it has a reference.
fn check_attr_value(raw: &[u8]) -> G<bool> {
    let n = raw.len();
    let mut i = 0;
    let mut len = 0usize;
    let mut has_amp = false;
    while i < n {
        let b = raw[i];
        match b {
            b'&' => {
                let (j, cp) = parse_ref(raw, i)?;
                has_amp = true;
                len += utf8_len(cp);
                i = j;
                continue;
            }
            b'<' => return ns("W5.lt"),
            b'\t' | b'\n' => return ns("W5.ws"),
            b'\r' => return ns("W0.cr"),
            _ => {}
        }
        len += 1;
        i += 1;
    }
    if len > MAX_VALUE {
        return ns("W5.value_len");
    }
    Ok(has_amp)
}

/// W6/W9: namespace values limited to a strict absolute-URI shape that libxml2's URI
/// parser accepts: scheme ":" ( "//" host path | rootless ), where scheme =
/// [A-Za-z][A-Za-z0-9+.-]*, host = [A-Za-z0-9][A-Za-z0-9.-]* (no port, no userinfo),
/// path = ("/" [A-Za-z0-9._~-]*)*, rootless = [A-Za-z0-9._~-][A-Za-z0-9._~:-]*.
/// No query, fragment, %-escape, space or non-ASCII. Found necessary by the mutation
/// harness (libxml2 rejects e.g. "]]>", a leading space, "-ttp://", an empty port).
fn uri_chars_ok(v: &[u8]) -> bool {
    let n = v.len();
    if n == 0 || !v[0].is_ascii_alphabetic() {
        return false;
    }
    let mut i = 1;
    while i < n && (v[i].is_ascii_alphanumeric() || v[i] == b'+' || v[i] == b'.' || v[i] == b'-') {
        i += 1;
    }
    if i >= n || v[i] != b':' {
        return false;
    }
    i += 1;
    let plain = |b: u8| b.is_ascii_alphanumeric() || b == b'.' || b == b'_' || b == b'~' || b == b'-';
    if v[i..].starts_with(b"//") {
        i += 2;
        if i >= n || !v[i].is_ascii_alphanumeric() {
            return false;
        }
        while i < n && (v[i].is_ascii_alphanumeric() || v[i] == b'.' || v[i] == b'-') {
            i += 1;
        }
        while i < n {
            if v[i] != b'/' {
                return false;
            }
            i += 1;
            while i < n && plain(v[i]) {
                i += 1;
            }
        }
        true
    } else {
        if i >= n || !plain(v[i]) {
            return false;
        }
        v[i..].iter().all(|&b| plain(b) || b == b':')
    }
}

#[inline]
/// S3 / S4 helpers: canonical row number "[1-9][0-9]{0,6}".
fn parse_row_digits(d: &[u8]) -> Option<u32> {
    if d.is_empty() || d.len() > 7 || d[0] == b'0' || !d.iter().all(|b| b.is_ascii_digit()) {
        return None;
    }
    let mut v: u32 = 0;
    for &b in d {
        v = v * 10 + (b - b'0') as u32;
    }
    Some(v)
}

/// CELL = [A-Z]{1,3}[1-9][0-9]{0,6}, full match. Returns (column index, row, digit start).
pub fn parse_cell(s: &[u8]) -> Option<(u32, u32, usize)> {
    let mut i = 0;
    let mut col: u32 = 0;
    while i < s.len() && s[i].is_ascii_uppercase() {
        if i == 3 {
            return None;
        }
        col = col * 26 + (s[i] - b'A' + 1) as u32;
        i += 1;
    }
    if i == 0 {
        return None;
    }
    let row = parse_row_digits(&s[i..])?;
    Some((col, row, i))
}

/// REF = CELL | CELL ':' CELL, full match. Returns (c1, r1, c2, r2) normalized to min/max,
/// exactly as _ref_in normalizes reversed endpoints.
pub fn parse_ref_range(s: &[u8]) -> Option<(u32, u32, u32, u32)> {
    let mut parts = s.splitn(3, |&b| b == b':');
    let a = parts.next()?;
    let b = parts.next();
    if parts.next().is_some() {
        return None;
    }
    let (ca, ra, _) = parse_cell(a)?;
    let (cb, rb) = match b {
        Some(b) => {
            let (cb, rb, _) = parse_cell(b)?;
            (cb, rb)
        }
        None => (ca, ra),
    };
    Some((ca.min(cb), ra.min(rb), ca.max(cb), ra.max(rb)))
}

pub fn col_letters(mut col: u32) -> String {
    let mut out = Vec::new();
    while col > 0 {
        let r = ((col - 1) % 26) as u8;
        out.push(b'A' + r);
        col = (col - 1) / 26;
    }
    out.reverse();
    String::from_utf8(out).unwrap()
}

const RUN_PROPS: [&[u8]; 15] = [
    b"b", b"i", b"strike", b"condense", b"extend", b"outline", b"shadow", b"u", b"vertAlign", b"sz", b"color",
    b"rFont", b"family", b"charset", b"scheme",
];

struct Walker<'a, S: Sink> {
    input: &'a [u8],
    sink: &'a mut S,
    stack: Vec<El>,
    ns: Vec<(Option<&'a [u8]>, &'a [u8])>,
    attrs: Vec<Attr>,
    root_seen: bool,
    root_done: bool,
    sheetdata_seen: bool,
    prev_row: u32,
    row_digits: (usize, usize),
    cur_row: u32,
    prev_col: u32,
    cell: CellInfo,
    f: FInfo,
}

impl<'a, S: Sink> Walker<'a, S> {
    fn lookup(&self, prefix: Option<&[u8]>) -> Option<&'a [u8]> {
        for (p, uri) in self.ns.iter().rev() {
            if *p == prefix {
                return Some(uri);
            }
        }
        None
    }

    fn top_kind(&self) -> Option<Kind> {
        self.stack.last().map(|e| e.kind)
    }

    fn text(&mut self, t0: usize, t1: usize) -> G<()> {
        let raw = &self.input[t0..t1];
        match self.top_kind() {
            None => {
                // prolog / epilog: S plus literal CR (CR is also allowed in character data
                // and structural whitespace, memo v5 §14.2)
                if !raw.iter().all(|&b| is_s(b) || b == b'\r') {
                    return ns("W4.outside_root");
                }
                // V3-02: the W8 size cap applies to every text run, whitespace included
                if raw.len() > MAX_VALUE {
                    return ns("W8.text_len");
                }
            }
            Some(Kind::Outside) => {
                scan_text(raw)?;
            }
            Some(Kind::F) => {
                let st = scan_text(raw)?;
                self.f.text_nonempty = st.decoded_len > 0;
                self.f.body_visible = st.visible;
            }
            Some(Kind::V) => {
                let st = scan_text(raw)?;
                self.cell.v_nonempty = st.decoded_len > 0;
                if S::READ_FACTS {
                    self.cell.v_at = Some((t0, t1));
                }
            }
            Some(Kind::IsT) => {
                let st = scan_text(raw)?;
                if self.stack.last().map(|e| e.counts_text).unwrap_or(false) {
                    self.cell.is_t_nonempty |= st.decoded_len > 0;
                }
            }
            Some(Kind::RunProp) => {
                // V3-02: S5 run-property elements are empty; any character data is refused
                return ns("S5.rpr_text");
            }
            Some(_) => {
                // EM-10: structural whitespace may contain literal CR (still whitespace only)
                if !raw.iter().all(|&b| is_s(b) || b == b'\r') {
                    return ns("S.text");
                }
                // V3-02: structural whitespace (sheetData, row, c, is, r, rPr, ...) is capped
                // like every other text node (W8)
                if raw.len() > MAX_VALUE {
                    return ns("W8.text_len");
                }
            }
        }
        Ok(())
    }

    fn comment(&mut self, span: &[u8]) -> G<()> {
        match self.top_kind() {
            None | Some(Kind::Outside) => {}
            _ => return ns("W2.comment_in_sheetdata"),
        }
        if span.len() < 7 || !span.starts_with(b"<!--") || !span.ends_with(b"-->") {
            return ns("W2.comment");
        }
        let body = &span[4..span.len() - 3];
        if body.len() > MAX_COMMENT {
            return ns("W2.comment_len");
        }
        if body.contains(&b'\r') {
            return ns("W0.cr");
        }
        if body.windows(2).any(|w| w == b"--") || body.last() == Some(&b'-') {
            return ns("W2.comment");
        }
        Ok(())
    }

    fn decl(&mut self, off: usize, span: &[u8]) -> G<()> {
        if off != 0 {
            return ns("W1.position");
        }
        // <?xml S version= Q1.0Q [S encoding= QUTF-8Q] [S standalone= Q(yes|no)Q] S? ?>
        let s = span;
        let n = s.len();
        if !s.starts_with(b"<?xml") || !s.ends_with(b"?>") || n < 7 {
            return ns("W1.decl");
        }
        let end = n - 2;
        let mut i = 5;
        let skip_s = |i: &mut usize| -> bool {
            let st = *i;
            while *i < end && is_s(s[*i]) {
                *i += 1;
            }
            *i > st
        };
        let quoted = |i: &mut usize| -> G<(usize, usize)> {
            if *i >= end || (s[*i] != b'"' && s[*i] != b'\'') {
                return ns("W1.decl");
            }
            let q = s[*i];
            let v0 = *i + 1;
            let mut j = v0;
            while j < end && s[j] != q {
                j += 1;
            }
            if j >= end {
                return ns("W1.decl");
            }
            *i = j + 1;
            Ok((v0, j))
        };
        if !skip_s(&mut i) || !s[i..end].starts_with(b"version=") {
            return ns("W1.decl");
        }
        i += 8;
        let (a, b) = quoted(&mut i)?;
        if &s[a..b] != b"1.0" {
            return ns("W1.version");
        }
        let mut had_s = skip_s(&mut i);
        if had_s && s[i..end].starts_with(b"encoding=") {
            i += 9;
            let (a, b) = quoted(&mut i)?;
            if !s[a..b].eq_ignore_ascii_case(b"UTF-8") {
                return ns("W1.encoding");
            }
            had_s = skip_s(&mut i);
        }
        if had_s && s[i..end].starts_with(b"standalone=") {
            i += 11;
            let (a, b) = quoted(&mut i)?;
            if &s[a..b] != b"yes" && &s[a..b] != b"no" {
                return ns("W1.standalone");
            }
            skip_s(&mut i);
        }
        if i != end {
            return ns("W1.decl");
        }
        Ok(())
    }

    /// Parses '<' QName (S Attr)* S? '/'? '>' into self.attrs; returns the QName span.
    fn parse_start(&mut self, off: usize, span: &[u8], empty: bool) -> G<(usize, usize, Option<usize>)> {
        let n = span.len();
        if n < 3 || span[0] != b'<' || span[n - 1] != b'>' {
            return ns("W4.start");
        }
        let body_end = if empty {
            if n < 4 || span[n - 2] != b'/' {
                return ns("W4.start");
            }
            n - 2
        } else {
            if span[n - 2] == b'/' {
                return ns("W4.start");
            }
            n - 1
        };
        let body = &span[..body_end];
        let (qe, qcolon) = parse_qname(body, 1)?;
        self.attrs.clear();
        let mut i = qe;
        loop {
            let ws = i;
            while i < body_end && is_s(body[i]) {
                i += 1;
            }
            if i == body_end {
                break;
            }
            if i == ws {
                return ns("W4.attr_ws");
            }
            let (ae, acolon) = parse_qname(body, i)?;
            let a0 = i;
            i = ae;
            while i < body_end && is_s(body[i]) {
                i += 1;
            }
            if i >= body_end || body[i] != b'=' {
                return ns("W4.attr");
            }
            i += 1;
            while i < body_end && is_s(body[i]) {
                i += 1;
            }
            if i >= body_end || (body[i] != b'"' && body[i] != b'\'') {
                return ns("W4.attr");
            }
            let q = body[i];
            let v0 = i + 1;
            let v1 = match body[v0..body_end].iter().position(|&b| b == q) {
                Some(p) => v0 + p,
                None => return ns("W4.attr"),
            };
            let has_amp = check_attr_value(&body[v0..v1])?;
            if self.attrs.len() >= MAX_ATTRS {
                return ns("W4.attr_count");
            }
            self.attrs.push(Attr {
                q0: off + a0,
                q1: off + ae,
                colon: acolon.map(|c| off + c),
                v0: off + v0,
                v1: off + v1,
                has_amp,
            });
            i = v1 + 1;
        }
        Ok((off + 1, off + qe, qcolon.map(|c| off + c)))
    }

    fn attr_unprefixed(&self, name: &[u8]) -> Option<(&'a [u8], bool)> {
        let inp = self.input;
        for a in &self.attrs {
            if a.colon.is_none() && &inp[a.q0..a.q1] == name {
                return Some((&inp[a.v0..a.v1], a.has_amp));
            }
        }
        None
    }

    fn attr_span(&self, name: &[u8]) -> Option<(usize, usize)> {
        self.attrs
            .iter()
            .find(|a| a.colon.is_none() && &self.input[a.q0..a.q1] == name)
            .map(|a| (a.v0, a.v1))
    }

    fn start(&mut self, off: usize, span: &[u8], empty: bool) -> G<()> {
        let inp = self.input;
        let (q0, q1, qcolon) = self.parse_start(off, span, empty)?;
        if self.stack.len() + 1 > MAX_DEPTH {
            return ns("W4.depth");
        }
        if self.stack.is_empty() {
            if self.root_seen {
                return ns("W4.second_root");
            }
            self.root_seen = true;
        }
        let parent = self.top_kind();
        let in_sd = !matches!(parent, None | Some(Kind::Outside));
        let ns_mark = self.ns.len();

        // W6: namespace declarations first (they apply to this element and its attributes).
        for k in 0..self.attrs.len() {
            let a = self.attrs[k];
            let q = &inp[a.q0..a.q1];
            let prefix: Option<&'a [u8]> = if q == b"xmlns" {
                None
            } else if let Some(c) = a.colon {
                if &inp[a.q0..c] != b"xmlns" {
                    continue;
                }
                Some(&inp[c + 1..a.q1])
            } else {
                continue;
            };
            if in_sd {
                return ns("W6.decl_in_sheetdata");
            }
            if prefix == Some(b"xml") || prefix == Some(b"xmlns") {
                return ns("W6.reserved_prefix");
            }
            let val = &inp[a.v0..a.v1];
            if a.has_amp {
                return ns("W6.decl_ref");
            }
            if val.is_empty() {
                return ns("W6.empty_decl");
            }
            if val.len() > MAX_NS_VALUE {
                return ns("W6.decl_len");
            }
            if val == XML_NS || val == XMLNS_NS {
                return ns("W6.reserved_uri");
            }
            if !uri_chars_ok(val) {
                // libxml2 rejects a prefixed declaration whose value is not a URI
                // (found by the mutation harness: "]]>" or a leading space in the value)
                return ns("W6.uri_chars");
            }
            self.ns.push((prefix, val));
        }

        // Element expanded name.
        let (uri, local): (Option<&'a [u8]>, &'a [u8]) = match qcolon {
            Some(c) => {
                let p = &inp[q0..c];
                if p == b"xml" || p == b"xmlns" {
                    return ns("W6.element_prefix");
                }
                match self.lookup(Some(p)) {
                    Some(u) => (Some(u), &inp[c + 1..q1]),
                    None => return ns("W6.unbound"),
                }
            }
            None => (self.lookup(None), &inp[q0..q1]),
        };

        // W5 / W6: attribute names, prefixes and uniqueness (QName and expanded name).
        let mut space_preserve = false;
        for k in 0..self.attrs.len() {
            let a = self.attrs[k];
            let q = &inp[a.q0..a.q1];
            for b in &self.attrs[..k] {
                if &inp[b.q0..b.q1] == q {
                    return ns("W5.dup_attr");
                }
            }
            if let Some(c) = a.colon {
                let p = &inp[a.q0..c];
                if p == b"xmlns" {
                    continue;
                }
                let l = &inp[c + 1..a.q1];
                if l == b"xmlns" {
                    return ns("W6.attr_local_xmlns");
                }
                if p == b"xml" {
                    // V3-01: attributes in the XML namespace (xml:id, xml:lang, xml:base, any
                    // other) have parser-level semantics in libxml2 (xml:id must be a unique
                    // NCName document-wide). Refused conservatively. The one exception is
                    // exactly xml:space="preserve" on a cell's own text element (checked below,
                    // when the element kind is known): libxml2 accepts that value, lxml keeps
                    // every text node with or without it, and no Python oracle reads it. We write
                    // it ourselves on inline strings with leading or trailing whitespace.
                    if l == b"space" && &inp[a.v0..a.v1] == b"preserve" {
                        space_preserve = true;
                        continue;
                    }
                    return ns("W6.xml_attr");
                }
                let u = {
                    match self.lookup(Some(p)) {
                        Some(u) => u,
                        None => return ns("W6.unbound"),
                    }
                };
                for b in &self.attrs[..k] {
                    if let Some(bc) = b.colon {
                        let bp = &inp[b.q0..bc];
                        if bp == b"xmlns" {
                            continue;
                        }
                        let bu = self.lookup(Some(bp));
                        if bu == Some(u) && &inp[bc + 1..b.q1] == l {
                            return ns("W5.dup_expanded");
                        }
                    }
                }
            }
        }

        let is_main = uri == Some(MAIN_NS);
        let mut counts_text = false;
        let kind = match parent {
            None => {
                if is_main && local == b"sheetData" {
                    return ns("S1.sheetdata_root");
                }
                Kind::Outside
            }
            Some(Kind::Outside) => {
                if is_main && local == b"sheetData" {
                    if self.stack.len() != 1 || self.sheetdata_seen {
                        return ns("S1.sheetdata");
                    }
                    if self.ns.len() != ns_mark {
                        return ns("W6.decl_in_sheetdata");
                    }
                    self.sheetdata_seen = true;
                    Kind::SheetData
                } else {
                    Kind::Outside
                }
            }
            Some(Kind::SheetData) => {
                if !(is_main && local == b"row") {
                    return ns("S2.child");
                }
                Kind::Row
            }
            Some(Kind::Row) => {
                if !(is_main && local == b"c") {
                    return ns("S4.child");
                }
                Kind::C
            }
            Some(Kind::C) => {
                let top = self.stack.last_mut().unwrap();
                if !is_main {
                    return ns("S5.child");
                }
                match local {
                    b"f" if !top.seen_f => {
                        top.seen_f = true;
                        Kind::F
                    }
                    b"v" if !top.seen_v => {
                        top.seen_v = true;
                        Kind::V
                    }
                    b"is" if !top.seen_is => {
                        top.seen_is = true;
                        Kind::Is
                    }
                    _ => return ns("S5.child"),
                }
            }
            Some(Kind::Is) | Some(Kind::IsRun) | Some(Kind::IsOther) => {
                if !is_main {
                    return ns("S5.is_child");
                }
                match local {
                    b"t" => {
                        // direct is/t, or is/r/t (the run's parent is the is element)
                        let n = self.stack.len();
                        counts_text = parent == Some(Kind::Is)
                            || (parent == Some(Kind::IsRun)
                                && n >= 2
                                && self.stack[n - 2].kind == Kind::Is);
                        Kind::IsT
                    }
                    b"r" => Kind::IsRun,
                    b"rPh" | b"phoneticPr" => Kind::IsOther,
                    b"rPr" => Kind::RPr,
                    _ => return ns("S5.is_child"),
                }
            }
            Some(Kind::RPr) => {
                if !is_main || !RUN_PROPS.contains(&local) {
                    return ns("S5.rpr_child");
                }
                Kind::RunProp
            }
            Some(Kind::F) | Some(Kind::V) | Some(Kind::IsT) | Some(Kind::RunProp) => {
                return ns("S5.no_children");
            }
        };

        if space_preserve && !matches!(kind, Kind::IsT | Kind::V | Kind::F) {
            return ns("W6.xml_attr");
        }

        match kind {
            Kind::Row => {
                let (r, amp) = match self.attr_unprefixed(b"r") {
                    Some(x) => x,
                    None => return ns("S3.row_r"),
                };
                if amp {
                    return ns("S3.row_r");
                }
                let rn = match parse_row_digits(r) {
                    Some(v) if v <= MAX_ROW => v,
                    _ => return ns("S3.row_r"),
                };
                if rn <= self.prev_row {
                    return ns("S3.row_order");
                }
                self.prev_row = rn;
                self.cur_row = rn;
                let base = r.as_ptr() as usize - inp.as_ptr() as usize;
                self.row_digits = (base, base + r.len());
                self.prev_col = 0;
            }
            Kind::C => {
                let (r, amp) = match self.attr_unprefixed(b"r") {
                    Some(x) => x,
                    None => return ns("S4.cell_r"),
                };
                if amp {
                    return ns("S4.cell_r");
                }
                let (col, _row, d) = match parse_cell(r) {
                    Some(x) => x,
                    None => return ns("S4.cell_r"),
                };
                if &r[d..] != &inp[self.row_digits.0..self.row_digits.1] {
                    return ns("S4.cell_row");
                }
                if col <= self.prev_col {
                    return ns("S4.cell_order");
                }
                self.prev_col = col;
                let t_s = match self.attr_unprefixed(b"t") {
                    Some((_, true)) => return ns("S4.cell_t"),
                    Some((v, false)) => v == b"s",
                    None => false,
                };
                self.cell = CellInfo { row: self.cur_row, col, t_s, ..Default::default() };
                if S::READ_FACTS {
                    self.cell.t_at = self.attr_span(b"t");
                    self.cell.s_at = self.attr_span(b"s");
                }
            }
            Kind::F => {
                let mut f = FInfo::default();
                for (name, slot) in [(&b"t"[..], 0u8), (b"ref", 1), (b"si", 2)] {
                    if let Some((v, amp)) = self.attr_unprefixed(name) {
                        if amp {
                            return ns("S5.f_attr_ref");
                        }
                        match slot {
                            0 => f.t_shared = v == b"shared",
                            1 => f.ref_attr = Some(v.to_vec()),
                            _ => f.si = Some(v.to_vec()),
                        }
                    }
                }
                self.f = f;
            }
            Kind::Is => {
                self.cell.is_present = true;
            }
            _ => {}
        }

        self.stack.push(El {
            q0,
            q1,
            kind,
            ns_mark,
            seen_f: false,
            seen_v: false,
            seen_is: false,
            counts_text,
        });
        if empty {
            self.close()?;
        }
        Ok(())
    }

    fn close(&mut self) -> G<()> {
        let el = self.stack.pop().unwrap();
        match el.kind {
            Kind::F => {
                self.cell.f = Some(std::mem::take(&mut self.f));
            }
            Kind::C => {
                self.sink.cell(&self.cell)?;
            }
            _ => {}
        }
        self.ns.truncate(el.ns_mark);
        if self.stack.is_empty() {
            self.root_done = true;
        }
        Ok(())
    }

    fn end(&mut self, span: &[u8]) -> G<()> {
        let n = span.len();
        if n < 4 || !span.starts_with(b"</") || span[n - 1] != b'>' {
            return ns("W4.end");
        }
        let (qe, _) = parse_qname(span, 2)?;
        if !span[qe..n - 1].iter().all(|&b| is_s(b)) {
            return ns("W4.end");
        }
        let top = match self.stack.last() {
            Some(t) => t,
            None => return ns("W4.end_unmatched"),
        };
        if &self.input[top.q0..top.q1] != &span[2..qe] {
            return ns("W4.end_mismatch");
        }
        self.close()
    }
}

/// Walks one worksheet XML. Ok(()) means the input is inside G and every cell of the
/// root-level main:sheetData was reported to the sink (which may itself refuse).
pub fn walk<S: Sink>(input: &[u8], sink: &mut S) -> G<()> {
    w0(input)?;
    let mut reader = Reader::from_reader(input);
    {
        let c = reader.config_mut();
        c.check_end_names = false;
        c.trim_markup_names_in_closing_tags = false;
        c.check_comments = false;
        c.expand_empty_elements = false;
        c.allow_dangling_amp = false;
        c.trim_text(false);
    }
    let mut w = Walker {
        input,
        sink,
        stack: Vec::with_capacity(16),
        ns: Vec::with_capacity(8),
        attrs: Vec::with_capacity(16),
        root_seen: false,
        root_done: false,
        sheetdata_seen: false,
        prev_row: 0,
        row_digits: (0, 0),
        cur_row: 0,
        prev_col: 0,
        cell: CellInfo::default(),
        f: FInfo::default(),
    };
    let mut prev: usize = 0;
    let mut text_start: Option<usize> = None;
    loop {
        let ev = match reader.read_event() {
            Ok(e) => e,
            Err(_) => return ns("W9.tokenizer"),
        };
        let pos = reader.buffer_position() as usize;
        if pos < prev || pos > input.len() {
            return ns("W9.position");
        }
        let s0 = prev;
        prev = pos;
        if matches!(ev, Event::Text(_) | Event::GeneralRef(_)) {
            if text_start.is_none() {
                text_start = Some(s0);
            }
            continue;
        }
        if let Some(t0) = text_start.take() {
            w.text(t0, s0)?;
        }
        let span = &input[s0..pos];
        match ev {
            Event::Start(_) | Event::Empty(_) => {
                if w.root_done {
                    return ns("W4.second_root");
                }
                w.start(s0, span, matches!(ev, Event::Empty(_)))?;
            }
            Event::End(_) => w.end(span)?,
            Event::Comment(_) => w.comment(span)?,
            Event::Decl(_) => w.decl(s0, span)?,
            Event::Eof => {
                if pos != input.len() || !span.is_empty() {
                    return ns("W9.eof");
                }
                if !w.root_seen || !w.stack.is_empty() {
                    return ns("W4.unclosed");
                }
                return Ok(());
            }
            _ => return ns("W2.markup"),
        }
    }
}

/// The validator alone (step 3): None = inside G, Some(code) = NOT_SURE (Rust tests;
/// Python uses g_classify in s1_py.rs).
#[cfg_attr(not(test), allow(dead_code))]
pub fn classify(input: &[u8]) -> Option<&'static str> {
    match walk(input, &mut NoSink) {
        Ok(()) => None,
        Err(NotSure(c)) => Some(c),
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    const HEAD: &str = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">"#;

    fn sheet(body: &str) -> Vec<u8> {
        format!("{}<sheetData>{}</sheetData></worksheet>", HEAD, body).into_bytes()
    }

    #[test]
    fn clean_basic() {
        assert_eq!(classify(&sheet(r#"<row r="1"><c r="A1"><v>1</v></c><c r="B1" t="inlineStr"><is><t>x</t></is></c></row>"#)), None);
        assert_eq!(classify(&sheet("")), None);
        assert_eq!(classify(b"<a/>"), None);
    }

    #[test]
    fn r3_counterexamples() {
        let x = br#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:p="http://www.w3.org/XML/1998/namespace"><sheetData/></worksheet>"#;
        assert!(classify(x).is_some());
        let x = br#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:p="http://www.w3.org/2000/xmln&#115;/"><sheetData/></worksheet>"#;
        assert!(classify(x).is_some());
        assert_eq!(classify(br#"<w xmlns:p="urn:a]]>b"/>"#), Some("W6.uri_chars"));
        assert_eq!(classify(br#"<w xmlns:p=" urn:a"/>"#), Some("W6.uri_chars"));
        assert_eq!(classify(br#"<w xmlns:p="-ttp://a/b"/>"#), Some("W6.uri_chars"));
        assert_eq!(classify(br#"<w xmlns:p="http://a.or:/b"/>"#), Some("W6.uri_chars"));
        assert_eq!(classify(br#"<w xmlns:p="urn:schemas-microsoft-com:office:excel" xmlns="http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac"/>"#), None);
        let mut x = b"<worksheet><!--a".to_vec();
        x.push(1);
        x.extend_from_slice(b"b--><sheetData/></worksheet>");
        assert_eq!(classify(&x), Some("W0.char"));
        let name = "a".repeat(60000);
        assert!(classify(format!("<w><{}/></w>", name).as_bytes()).is_some());
        assert_eq!(classify(&sheet(r#"<row r="1"><c r="A1"s="1"/></row>"#)), Some("W4.attr_ws"));
    }

    #[test]
    fn refusals() {
        let cases: &[&str] = &[
            r#"<row r="1"/><?pi x?>"#,
            r#"<!--c--><row r="1"/>"#,
            r#"<row r="x"/>"#,
            r#"<row r="01"/>"#,
            r#"<row r="2"/><row r="1"/>"#,
            r#"<row r="1"><c r="B1"/><c r="A1"/></row>"#,
            r#"<row r="1"><c r="A2"/></row>"#,
            r#"<row r="1"><c r="a1"/></row>"#,
            r#"<row r="1"><c r="A1"><v>A<!--c-->B</v></c></row>"#,
            r#"<row r="1"><c r="A1"><v>A<![CDATA[B]]>C</v></c></row>"#,
            r#"<row r="1"><c r="A1" q:x="1"/></row>"#,
            r#"<row r="1"><c r="A1" s="<"/></row>"#,
            r#"<row r="1"><c r="A1"><v>]]></v></c></row>"#,
            r#"<row r="1" xmlns:q="urn:q"/>"#,
            r#"<row r="1"><c r="A1"><v>1</v><v>2</v></c></row>"#,
        ];
        for c in cases {
            assert!(classify(&sheet(c)).is_some(), "expected NOT_SURE: {}", c);
        }
        assert!(classify(b"<a><!-- x -- y --></a>").is_some());
        // EM-10: literal CR in character data and structural whitespace is inside G
        assert_eq!(classify(b"<a>\r\n</a>"), None);
        assert_eq!(classify(b"<a>x\ry\r\n<b/>\r</a>"), None);
        assert_eq!(classify(b"<a>&#13;\r\n&#13;</a>"), None);
        assert_eq!(classify(b"<a b='\r'/>"), Some("W0.cr"));
        assert_eq!(classify(b"<a><!--\r--></a>"), Some("W0.cr"));
        assert_eq!(classify(b"<?xml version=\"1.0\"\r\n?><a/>"), Some("W1.decl"));
        assert!(classify(b"<a\r\nb='1'/>").is_some());
        // CR in prolog/epilog whitespace is inside G
        assert_eq!(classify(b"<?xml version=\"1.0\"?>\r\n<a/>\r\n"), None);
        assert!(classify(b" <?xml version=\"1.0\"?><a/>").is_some());
        assert!(classify(b"<?xml version=\"1.1\"?><a/>").is_some());
        assert!(classify(b"<a></b>").is_some());
        assert!(classify(b"<a>").is_some());
        assert!(classify(b"<a/><b/>").is_some());
        assert!(classify(b"<a>&foo;</a>").is_some());
        assert!(classify(b"<a>&#0;</a>").is_some());
        assert!(classify(b"<a>&#123456789;</a>").is_some());
    }

    #[test]
    fn v3_01_xml_namespace_attributes_refused() {
        let pre = r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>"#;
        let suf = "</sheetData></worksheet>";
        for body in [
            r#"<row r="1" xml:id="2"/>"#,
            r#"<row r="1" xml:id="dup"/><row r="2" xml:id="dup"/>"#,
            r#"<row r="1" xml:id="ok"/>"#,
            r#"<row r="1" xml:space="preserve"/>"#,
            r#"<row r="1"><c r="A1" xml:space="preserve"/></row>"#,
            r#"<row r="1"><c r="A1" t="inlineStr"><is xml:space="preserve"><t> a </t></is></c></row>"#,
            r#"<row r="1"><c r="A1" t="inlineStr"><is><r xml:space="preserve"><t> a </t></r></is></c></row>"#,
            r#"<row r="1"><c r="A1" t="inlineStr"><is><t xml:space="default"> a </t></is></c></row>"#,
            r#"<row r="1"><c r="A1" t="inlineStr"><is><t xml:space="Preserve"> a </t></is></c></row>"#,
            r#"<row r="1"><c r="A1" t="inlineStr"><is><t xml:space=" preserve"> a </t></is></c></row>"#,
            r#"<row r="1"><c r="A1" t="inlineStr"><is><t xml:space="preserv&#101;"> a </t></is></c></row>"#,
            r#"<row r="1"><c r="A1" t="inlineStr"><is><t xml:lang="ko"> a </t></is></c></row>"#,
            r#"<row r="1"><c r="A1" t="inlineStr"><is><t xml:space="preserve" xml:id="i"> a </t></is></c></row>"#,
            r#"<row r="1" xml:lang="ko"/>"#,
            r#"<row r="1" xml:base="x"/>"#,
            r#"<row r="1" xml:other="x"/>"#,
        ] {
            let x = format!("{}{}{}", pre, body, suf);
            assert_eq!(classify(x.as_bytes()), Some("W6.xml_attr"), "{}", body);
        }
        // outside sheetData too
        let x = br#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xml:lang="en"><sheetData/></worksheet>"#;
        assert_eq!(classify(x), Some("W6.xml_attr"));
    }

    #[test]
    fn xml_space_preserve_only_on_cell_text() {
        for body in [
            r#"<c r="A1" t="inlineStr"><is><t xml:space="preserve"> a </t></is></c>"#,
            r#"<c r="A1" t="inlineStr"><is><t xml:space='preserve'/></is></c>"#,
            r#"<c r="A1" t="inlineStr"><is><r><t xml:space="preserve"> a </t></r><rPh sb="0" eb="1"><t xml:space = "preserve"> b </t></rPh></is></c>"#,
            r#"<c r="A1" t="str"><f xml:space="preserve"> A2 </f><v xml:space="preserve"> </v></c>"#,
        ] {
            assert_eq!(classify(&sheet(&format!(r#"<row r="1">{}</row>"#, body))), None, "{}", body);
        }
        let twice = r#"<row r="1"><c r="A1"><is><t xml:space="preserve" xml:space="preserve">a</t></is></c></row>"#;
        assert_eq!(classify(&sheet(twice)), Some("W5.dup_attr"));
        // a t element outside sheetData is not a cell text
        assert_eq!(classify(br#"<w><t xml:space="preserve"> </t></w>"#), Some("W6.xml_attr"));
        let own = r#"<w xmlns:xml="http://www.w3.org/XML/1998/namespace"/>"#;
        assert_eq!(classify(own.as_bytes()), Some("W6.reserved_prefix"));
    }

    #[test]
    fn v3_02_structural_whitespace_cap_and_rpr_text() {
        let pre = r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>"#;
        let suf = "</sheetData></worksheet>";
        let at = " ".repeat(MAX_VALUE);
        let over = " ".repeat(MAX_VALUE + 1);
        // direct text of sheetData
        assert_eq!(classify(format!("{}{}{}", pre, at, suf).as_bytes()), None);
        assert_eq!(classify(format!("{}{}{}", pre, over, suf).as_bytes()), Some("W8.text_len"));
        // child tail (after a row)
        assert_eq!(classify(format!("{}<row r=\"1\"/>{}{}", pre, at, suf).as_bytes()), None);
        assert_eq!(classify(format!("{}<row r=\"1\"/>{}{}", pre, over, suf).as_bytes()), Some("W8.text_len"));
        // inside a row and a cell
        assert_eq!(classify(format!("{}<row r=\"1\">{}</row>{}", pre, over, suf).as_bytes()), Some("W8.text_len"));
        assert_eq!(classify(format!("{}<row r=\"1\"><c r=\"A1\">{}</c></row>{}", pre, over, suf).as_bytes()), Some("W8.text_len"));
        // prolog / epilog
        assert_eq!(classify(format!("{}{}{}", over, &pre[..], suf).as_bytes()), Some("W8.text_len"));
        // S5 run-property element: no character data at all
        let rp = r#"<row r="1"><c r="A1" t="inlineStr"><is><r><rPr><b> </b></rPr><t>x</t></r></is></c></row>"#;
        assert_eq!(classify(format!("{}{}{}", pre, rp, suf).as_bytes()), Some("S5.rpr_text"));
        let ok = r#"<row r="1"><c r="A1" t="inlineStr"><is><r><rPr> <b/> </rPr><t>x</t></r></is></c></row>"#;
        assert_eq!(classify(format!("{}{}{}", pre, ok, suf).as_bytes()), None);
    }

    #[test]
    fn accepts_numeric_refs_and_comments_outside() {
        assert_eq!(classify(&sheet(r#"<row r="1"><c r="A1"><v>&#13;&#x41;&amp;</v></c></row>"#)), None);
        assert_eq!(classify(b"<?xml version='1.0'?>\n<!-- hi -->\n<a b='1' c = \"2\" ><!--x--></a >\n<!--z-->"), None);
    }

    #[test]
    fn cell_and_ref_grammar() {
        assert_eq!(parse_cell(b"A1"), Some((1, 1, 1)));
        assert_eq!(parse_cell(b"ZZZ1048576"), Some((18278, 1048576, 3)));
        assert_eq!(parse_cell(b"AAAA1"), None);
        assert_eq!(parse_cell(b"A01"), None);
        assert_eq!(parse_cell(b"$A$1"), None);
        assert_eq!(parse_ref_range(b"C3:A1"), Some((1, 1, 3, 3)));
        assert_eq!(parse_ref_range(b"C3:irrelevant:A1"), None);
        assert_eq!(parse_ref_range(b"A1suffix"), None);
        assert_eq!(col_letters(1), "A");
        assert_eq!(col_letters(27), "AA");
        assert_eq!(col_letters(18278), "ZZZ");
    }
}
