//! S1 ports on top of grammar G (design memo v4, sections 3.3 and 3.4).
//!
//! N2 order_scan / N3 formula_scan answer only CLEAN (Ok) or NOT_SURE (Err with a rule
//! code). N1 promote_scan returns the small promotion lists or NOT_SURE. Nothing here
//! produces a diagnostic: on NOT_SURE the unchanged Python function runs from the start.
use std::collections::{HashMap, HashSet};

use crate::sheet_g::{self, parse_cell, parse_ref_range, CellInfo, NotSure, Sink, G};

/// N2: CLEAN iff the sheet is inside G. S3 (strictly increasing canonical rows) and S4
/// (cells in their own row, strictly increasing columns, <= 3 letters) make every finding
/// branch of _sheet_order_mismatches silent.
pub fn order_scan(input: &[u8]) -> G<()> {
    sheet_g::walk(input, &mut sheet_g::NoSink)
}

#[derive(Default)]
struct Group {
    master: Option<(u32, u32, u32, u32)>,
    // bounding box of every member's own cell (master included)
    bbox: Option<(u32, u32, u32, u32)>,
}

#[derive(Default)]
struct FormulaSink {
    groups: HashMap<u32, Group>,
}

/// si = 0 | [1-9][0-9]{0,8}
fn parse_si(s: &[u8]) -> Option<u32> {
    if s == b"0" {
        return Some(0);
    }
    if s.is_empty() || s.len() > 9 || s[0] == b'0' || !s.iter().all(|b| b.is_ascii_digit()) {
        return None;
    }
    let mut v: u32 = 0;
    for &b in s {
        v = v * 10 + (b - b'0') as u32;
    }
    Some(v)
}

#[inline]
fn contains(r: (u32, u32, u32, u32), col: u32, row: u32) -> bool {
    r.0 <= col && col <= r.2 && r.1 <= row && row <= r.3
}

impl Sink for FormulaSink {
    fn cell(&mut self, c: &CellInfo) -> G<()> {
        let f = match &c.f {
            Some(f) => f,
            None => return Ok(()),
        };
        let truthy_ref = f.ref_attr.as_deref().filter(|r| !r.is_empty());
        if !f.t_shared {
            // non-shared: a truthy ref must be in REF and contain the cell's own r
            if let Some(r) = truthy_ref {
                match parse_ref_range(r) {
                    Some(rng) if contains(rng, c.col, c.row) => {}
                    Some(_) => return Err(NotSure("N3.ref_excludes_own")),
                    None => return Err(NotSure("N3.ref_grammar")),
                }
            }
            return Ok(());
        }
        let si = match f.si.as_deref() {
            None => return Err(NotSure("N3.si_missing")),
            Some(s) => match parse_si(s) {
                Some(v) => v,
                None => return Err(NotSure("N3.si_form")),
            },
        };
        let g = self.groups.entry(si).or_default();
        g.bbox = Some(match g.bbox {
            None => (c.col, c.row, c.col, c.row),
            Some(b) => (b.0.min(c.col), b.1.min(c.row), b.2.max(c.col), b.3.max(c.row)),
        });
        if let Some(r) = truthy_ref {
            if g.master.is_some() {
                return Err(NotSure("N3.two_masters"));
            }
            let rng = match parse_ref_range(r) {
                Some(x) => x,
                None => return Err(NotSure("N3.ref_grammar")),
            };
            if !f.body_visible {
                return Err(NotSure("N3.master_body"));
            }
            g.master = Some(rng);
        }
        Ok(())
    }
}

/// N3: CLEAN iff inside G and none of the finding branches of _formula_mismatches can
/// fire (memo 3.3 "Formula CLEAN conditions").
pub fn formula_scan(input: &[u8]) -> G<()> {
    let mut sink = FormulaSink::default();
    sheet_g::walk(input, &mut sink)?;
    for g in sink.groups.values() {
        let m = match g.master {
            Some(m) => m,
            None => return Err(NotSure("N3.no_master")),
        };
        if let Some(b) = g.bbox {
            if !(contains(m, b.0, b.1) && contains(m, b.2, b.3)) {
                return Err(NotSure("N3.member_outside"));
            }
        }
    }
    Ok(())
}

pub const MAX_PATCHES: usize = 10_000_000;

/// What a file cell shows on its own (the display view of the oracle's stage 1).
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum Shown {
    No,
    Yes,
    /// Shared string (t="s", no formula, non-empty v): the text behind this index.
    Sst(u32),
    /// Shared string whose index is not a plain number (int() in Python may still read it).
    SstOdd,
}

/// One file cell for N1: (col, val_nonempty, shown).
type PCell = (u32, bool, Shown);

struct PromoteSink<'a> {
    input: &'a [u8],
    // rows in document order (strictly increasing in G)
    rows: Vec<(u32, Vec<PCell>)>,
}

impl Sink for PromoteSink<'_> {
    const READ_FACTS: bool = true;

    fn cell(&mut self, c: &CellInfo) -> G<()> {
        let disp = c.v_nonempty || (c.is_present && c.is_t_nonempty);
        // a member of a shared formula has no text of its own but is still a formula
        let val = c.f.is_some() || disp;
        let shown = match (disp, c.v_at) {
            (false, _) => Shown::No,
            (true, Some((v0, v1))) if c.t_s && c.f.is_none() && c.v_nonempty => {
                parse_si(&self.input[v0..v1]).map_or(Shown::SstOdd, Shown::Sst)
            }
            _ => Shown::Yes,
        };
        match self.rows.last_mut() {
            Some((r, cells)) if *r == c.row => cells.push((c.col, val, shown)),
            _ => self.rows.push((c.row, vec![(c.col, val, shown)])),
        }
        Ok(())
    }
}

#[derive(Debug, Default, PartialEq, Eq)]
pub struct PromoteOut {
    /// indexes into the patch list whose refs leave the patches (stage 1)
    pub pop_idx: Vec<usize>,
    /// rows promoted to deletion (stage 1)
    pub add_rows: Vec<u32>,
    /// columns that held a value in the file and whose merged values over surviving rows
    /// are all empty (stage 2, before the insert filter, which Python applies)
    pub empty_cols: Vec<String>,
}

/// The walked sheet of one N1 call, so that promote_decide can run again with the shared
/// string answer without a second walk.
pub struct PromoteSheet {
    rows: Vec<(u32, Vec<PCell>)>,
    pref: Vec<(u32, u32)>,
}

/// N1, first half: checks the inputs and walks the sheet.
pub fn promote_read(input: &[u8], patches: &[(String, bool)], deletes: &[i64]) -> G<PromoteSheet> {
    if patches.len() > MAX_PATCHES || deletes.len() > MAX_PATCHES {
        return Err(NotSure("N1.limit"));
    }
    // every patch ref must be a full CELL match (prefix matches go to Python)
    let mut pref: Vec<(u32, u32)> = Vec::with_capacity(patches.len());
    for (r, _) in patches {
        match parse_cell(r.as_bytes()) {
            Some((c, row, _)) => pref.push((c, row)),
            None => return Err(NotSure("N1.patch_ref")),
        }
    }
    let mut sink = PromoteSink { input, rows: Vec::new() };
    sheet_g::walk(input, &mut sink)?;
    Ok(PromoteSheet { rows: sink.rows, pref })
}

/// The refusal of a row that only shared strings can decide; the caller may answer it.
pub const NEEDS_SST: NotSure = NotSure("N1.sst");

/// N1, second half: the promotion lists of _promote_empty_cols_to_delete.
/// patches: (ref, value_is_empty) in dict order; deletes: delete_row_nums (ints).
/// empty_sst: the shared-string indexes whose text is empty (every other index shows a
/// value, exactly as in the oracle), or None = not known yet -> NEEDS_SST when it matters.
pub fn promote_decide(
    sheet: &PromoteSheet,
    patches: &[(String, bool)],
    deletes: &[i64],
    empty_sst: Option<&HashSet<u32>>,
) -> G<PromoteOut> {
    let pref = &sheet.pref;
    let mut patch_at: HashMap<(u32, u32), usize> = HashMap::with_capacity(pref.len());
    for (i, k) in pref.iter().enumerate() {
        if patch_at.insert(*k, i).is_some() {
            return Err(NotSure("N1.dup_patch"));
        }
    }
    let mut new_deletes: HashSet<i64> = deletes.iter().copied().collect();
    let file_row = |rn: u32| -> Option<&Vec<PCell>> {
        sheet.rows.binary_search_by_key(&rn, |(r, _)| *r).ok().map(|i| &sheet.rows[i].1)
    };

    // stage 1: rows whose patches are all empty and whose unpatched file cells all
    // display empty become deletions (rows already deleted keep their patches). A
    // shared-string cell decides only when nothing else in the row does (N1.sst).
    let mut patch_rows: Vec<(u32, Vec<usize>)> = Vec::new();
    {
        let mut idx: HashMap<u32, usize> = HashMap::new();
        for (i, (_, row)) in pref.iter().enumerate() {
            let k = *idx.entry(*row).or_insert_with(|| {
                patch_rows.push((*row, Vec::new()));
                patch_rows.len() - 1
            });
            patch_rows[k].1.push(i);
        }
    }
    let mut out = PromoteOut::default();
    for (rn, idxs) in &patch_rows {
        if new_deletes.contains(&(*rn as i64)) {
            continue;
        }
        if idxs.iter().any(|&i| !patches[i].1) {
            continue;
        }
        if let Some(cells) = file_row(*rn) {
            let mut shows = false;
            let mut undecided = false;
            for &(col, _val, shown) in cells {
                if shown == Shown::No || patch_at.contains_key(&(col, *rn)) {
                    continue;
                }
                match (shown, empty_sst) {
                    (Shown::Sst(i), Some(empty)) => shows |= !empty.contains(&i),
                    (Shown::Sst(_), None) | (Shown::SstOdd, _) => undecided = true,
                    _ => shows = true,
                }
            }
            if shows {
                continue;
            }
            if undecided {
                return Err(NEEDS_SST);
            }
        }
        out.pop_idx.extend(idxs.iter().copied());
        out.add_rows.push(*rn);
        new_deletes.insert(*rn as i64);
    }

    // stage 2: column emptiness over merged values (formula text counts as content)
    let mut col_nonempty: HashMap<u32, bool> = HashMap::new();
    // columns with a value in the file, deleted rows included: a column that was already
    // empty (formatting only) was not emptied by this merge
    let mut had_value: HashSet<u32> = HashSet::new();
    for (rn, cells) in &sheet.rows {
        had_value.extend(cells.iter().filter(|c| c.1).map(|c| c.0));
        if new_deletes.contains(&(*rn as i64)) {
            continue;
        }
        for &(col, val, _) in cells {
            let ne = match patch_at.get(&(col, *rn)) {
                Some(&i) => !patches[i].1,
                None => val,
            };
            *col_nonempty.entry(col).or_insert(false) |= ne;
        }
    }
    for (i, &(col, rn)) in pref.iter().enumerate() {
        if new_deletes.contains(&(rn as i64)) {
            continue;
        }
        let ne = !patches[i].1;
        *col_nonempty.entry(col).or_insert(false) |= ne;
    }
    let mut cols: Vec<u32> = col_nonempty
        .into_iter()
        .filter(|(c, ne)| !*ne && had_value.contains(c))
        .map(|(c, _)| c)
        .collect();
    cols.sort_unstable();
    out.empty_cols = cols.into_iter().map(sheet_g::col_letters).collect();
    out.pop_idx.sort_unstable();
    out.add_rows.sort_unstable();
    Ok(out)
}

/// N4: what the save needs from one requested source cell.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct Fact {
    /// index into the request list
    pub req: usize,
    /// raw s attribute (Python applies int())
    pub style: Option<String>,
    /// _source_cell_kind: the value kind, and the stored value for n / b / e / d
    pub kind: Option<&'static str>,
    pub raw: Option<String>,
}

/// The kind part of _source_cell_kind for a cell type, a formula flag and a non-empty v.
fn value_kind(t: &[u8], has_f: bool, has_v: bool) -> Option<&'static str> {
    match (t, has_f) {
        (b"str", _) | (b"s" | b"inlineStr", false) => Some("s"),
        (b"" | b"n", _) if has_v => Some("n"),
        (b"b", _) if has_v => Some("b"),
        (b"e", _) if has_v => Some("e"),
        (b"d", false) if has_v => Some("d"),
        _ => None,
    }
}

struct FactSink<'a> {
    input: &'a [u8],
    // requested cells in document order (row, col, request index)
    want: Vec<(u32, u32, usize)>,
    next: usize,
    found: Vec<Fact>,
}

impl FactSink<'_> {
    fn text(&self, at: (usize, usize)) -> G<String> {
        let raw = &self.input[at.0..at.1];
        std::str::from_utf8(raw).map(str::to_owned).map_err(|_| NotSure("W0.utf8"))
    }
}

impl Sink for FactSink<'_> {
    const READ_FACTS: bool = true;

    fn cell(&mut self, c: &CellInfo) -> G<()> {
        while self.next < self.want.len() && (self.want[self.next].0, self.want[self.next].1) < (c.row, c.col) {
            self.next += 1;
        }
        let req = match self.want.get(self.next) {
            Some(&(row, col, req)) if (row, col) == (c.row, c.col) => req,
            _ => return Ok(()),
        };
        // raw bytes stand for the parsed value only without references and CR
        let style = match c.s_at {
            Some((a, b)) if self.input[a..b].contains(&b'&') => return Err(NotSure("N4.style_reference")),
            Some(at) => Some(self.text(at)?),
            None => None,
        };
        let t = c.t_at.map_or(&b""[..], |(a, b)| &self.input[a..b]);
        let kind = value_kind(t, c.f.is_some(), c.v_nonempty);
        let raw = match (kind, c.v_at) {
            (None | Some("s"), _) => None,
            (_, Some((a, b))) if self.input[a..b].iter().any(|&x| x == b'&' || x == b'\r') => {
                return Err(NotSure("N4.value_form"));
            }
            (_, Some(at)) => Some(self.text(at)?),
            (_, None) => None,
        };
        self.found.push(Fact { req, style, kind, raw });
        Ok(())
    }
}

/// N4: style index and value kind of the requested cells, for a sheet inside G. Cells of
/// G are canonical CELL refs in strictly increasing order, so a request that is not one
/// matches nothing (as in the oracle) and one pass over the sorted requests is enough.
pub fn cell_facts(input: &[u8], refs: &[String]) -> G<Vec<Fact>> {
    let mut want: Vec<(u32, u32, usize)> = refs
        .iter()
        .enumerate()
        .filter_map(|(i, r)| parse_cell(r.as_bytes()).map(|(col, row, _)| (row, col, i)))
        .collect();
    want.sort_unstable();
    let mut sink = FactSink { input, want, next: 0, found: Vec::new() };
    sheet_g::walk(input, &mut sink)?;
    Ok(sink.found)
}

#[cfg(test)]
mod tests {
    use super::*;

    fn sheet(body: &str) -> Vec<u8> {
        format!(
            r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>{}</sheetData></worksheet>"#,
            body
        )
        .into_bytes()
    }

    #[test]
    fn formula_clean_and_refusals() {
        let ok = sheet(r#"<row r="2"><c r="B2"><f t="shared" ref="B4:B2" si="0">A1+1</f><v>1</v></c></row><row r="3"><c r="B3"><f t="shared" si="0"/></c></row><row r="5"><c r="C5"><f t="array" ref="C5:C6">X</f></c></row>"#);
        assert_eq!(formula_scan(&ok), Ok(()));
        let cases = [
            (r#"<row r="1"><c r="A1"><f t="shared" si="0"/></c></row>"#, "N3.no_master"),
            (r#"<row r="1"><c r="A1"><f t="shared" ref="A1:A2" si="0">X</f></c><c r="B1"><f t="shared" ref="B1" si="0">Y</f></c></row>"#, "N3.two_masters"),
            (r#"<row r="1"><c r="A1"><f t="shared" ref="A1:A2" si="0"> </f></c></row>"#, "N3.master_body"),
            (r#"<row r="1"><c r="A1"><f t="shared" ref="A1:A2">X</f></c></row>"#, "N3.si_missing"),
            (r#"<row r="1"><c r="A1"><f t="shared" ref="A1:A2" si="">X</f></c></row>"#, "N3.si_form"),
            (r#"<row r="1"><c r="A1"><f ref="B1:B2">X</f></c></row>"#, "N3.ref_excludes_own"),
            (r#"<row r="1"><c r="A1"><f ref="$A$1">X</f></c></row>"#, "N3.ref_grammar"),
            (r#"<row r="1"><c r="A1"><f t="shared" ref="A1" si="0">X</f></c></row><row r="2"><c r="A2"><f t="shared" si="0"/></c></row>"#, "N3.member_outside"),
        ];
        for (b, code) in cases {
            assert_eq!(formula_scan(&sheet(b)), Err(NotSure(code)), "{}", b);
        }
    }

    fn promote_scan(input: &[u8], patches: &[(String, bool)], deletes: &[i64]) -> G<PromoteOut> {
        promote_decide(&promote_read(input, patches, deletes)?, patches, deletes, None)
    }

    #[test]
    fn cell_facts_basic() {
        let s = sheet(concat!(
            r#"<row r="1"><c r="A1" s="3"><v>1.50</v></c><c r="B1" t="s"><v>7</v></c><c r="C1" t="e"><v>#N/A</v></c>"#,
            r#"<c r="D1" t="n" s=""/><c r="E1" t="b"><f>X</f><v>1</v></c><c r="F1" t="d"><f>X</f><v>2</v></c></row>"#,
            r#"<row r="3"><c r="B3" t="n"><v>&#49;</v></c><c r="C3" t="str"><f>X</f><v>&amp;</v></c></row>"#
        ));
        let ask = |refs: &[&str]| cell_facts(&s, &refs.iter().map(|r| r.to_string()).collect::<Vec<_>>());
        let f = |req, style: Option<&str>, kind, raw: Option<&str>| Fact {
            req,
            style: style.map(str::to_owned),
            kind,
            raw: raw.map(str::to_owned),
        };
        assert_eq!(
            ask(&["C3", "F1", "E1", "D1", "C1", "B1", "A1", "Z9", "A01", "a1", ""]).unwrap(),
            vec![
                f(6, Some("3"), Some("n"), Some("1.50")),
                f(5, None, Some("s"), None),
                f(4, None, Some("e"), Some("#N/A")),
                f(3, Some(""), None, None),
                f(2, None, Some("b"), Some("1")),
                f(1, None, None, None),
                f(0, None, Some("s"), None),
            ]
        );
        assert_eq!(ask(&["B3"]), Err(NotSure("N4.value_form")));
        assert_eq!(ask(&["A2"]).unwrap(), vec![]);
    }

    #[test]
    fn promote_basic() {
        // A1 patched empty, B1 displays empty (formula with empty v) -> row 1 promoted;
        // column C is emptied by its patch; column D never held one.
        let s = sheet(r#"<row r="1"><c r="A1"><v>x</v></c><c r="B1"><f>VLOOKUP()</f><v></v></c></row><row r="2"><c r="A2"><v>y</v></c><c r="C2"><v>z</v></c><c r="D2" s="1"/></row>"#);
        let out = promote_scan(&s, &[("A1".into(), true), ("C2".into(), true)], &[]).unwrap();
        assert_eq!(out.pop_idx, vec![0]);
        assert_eq!(out.add_rows, vec![1]);
        // B survives only in the promoted row, so it is not a column of any surviving cell
        assert_eq!(out.empty_cols, vec!["C".to_string()]);
        // predeleted row keeps its patch
        let out = promote_scan(&s, &[("A1".into(), true)], &[1]).unwrap();
        assert!(out.pop_idx.is_empty() && out.add_rows.is_empty());
        assert_eq!(promote_scan(&s, &[("A1x".into(), true)], &[]), Err(NotSure("N1.patch_ref")));
    }

    #[test]
    fn promote_shared_and_rich_strings() {
        // B1 is a shared string the scan cannot read -> the row decision is NOT_SURE
        let s = sheet(r#"<row r="1"><c r="A1"><v>x</v></c><c r="B1" t="s"><v>3</v></c></row>"#);
        let p = [("A1".to_string(), true)];
        assert_eq!(promote_scan(&s, &p, &[]), Err(NEEDS_SST));
        // ... until the caller says which indexes are empty; any other index shows a value
        let read = promote_read(&s, &p, &[]).unwrap();
        assert_eq!(promote_decide(&read, &p, &[], Some(&HashSet::from([3]))).unwrap().add_rows, vec![1]);
        assert!(promote_decide(&read, &p, &[], Some(&HashSet::from([4]))).unwrap().add_rows.is_empty());
        // an index that is not a plain number stays NOT_SURE
        let odd = sheet(r#"<row r="1"><c r="A1"><v>x</v></c><c r="B1" t="s"><v>03</v></c></row>"#);
        let read = promote_read(&odd, &p, &[]).unwrap();
        assert_eq!(promote_decide(&read, &p, &[], Some(&HashSet::from([3]))), Err(NEEDS_SST));
        // ... unless another unpatched cell already shows a value
        let s = sheet(r#"<row r="1"><c r="A1"><v>x</v></c><c r="B1" t="s"><v>3</v></c><c r="C1"><v>1</v></c></row>"#);
        let out = promote_scan(&s, &[("A1".into(), true)], &[]).unwrap();
        assert!(out.add_rows.is_empty());
        // a rich inline string shows its run text; a phonetic run does not count
        let s = sheet(r#"<row r="1"><c r="A1"><v>x</v></c><c r="B1" t="inlineStr"><is><r><t>a</t></r></is></c></row>"#);
        assert!(promote_scan(&s, &[("A1".into(), true)], &[]).unwrap().add_rows.is_empty());
        let s = sheet(r#"<row r="1"><c r="A1"><v>x</v></c><c r="B1" t="inlineStr"><is><t></t><rPh sb="0" eb="1"><t>a</t></rPh></is></c></row>"#);
        assert_eq!(promote_scan(&s, &[("A1".into(), true)], &[]).unwrap().add_rows, vec![1]);
    }
}
