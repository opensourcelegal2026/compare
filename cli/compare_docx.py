#!/usr/bin/env python3
"""Compare two Word documents and produce a redline — the job Litera Compare /
Word's built-in Compare does, as a free scriptable tool. This file shares its
engine verbatim with ../api/compare.py (the website backend); if you change the
engine, change it there and mirror it here rather than editing this copy alone.

Give it the OLD draft and the NEW draft of the same document. It writes:
  <out>.docx — the NEW draft with every text difference as NATIVE Word tracked
               changes. Accept-all yields the new draft, reject-all the old.
  <out>.pdf  — a colored blackline (red strikethrough deleted, blue underline
               inserted, green = moved paragraph), rendered via LibreOffice.

VERIFIED on every run, or it refuses to write output: simulated accept-all is
character-exact equal to the new draft; simulated reject-all to the old.
Also REPORTED (console only, never marked in the Word file): footnote text
changes, header/footer text changes, formatting-only changes, and paragraphs
that look moved-and-edited.

Usage:
  python3 compare_docx.py --old "old draft.docx" --new "new draft.docx" --out "Deal compare"
  options: --author "Compare"  --no-pdf  --soffice /opt/homebrew/bin/soffice
"""
import argparse, copy, difflib, html as htmlmod, io, os, re, shutil, subprocess, sys, zipfile
from datetime import datetime, timezone
from lxml import etree

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
XML_SPACE = "{http://www.w3.org/XML/1998/namespace}space"
def w(t): return f"{{{W}}}{t}"

SIMPLE_P_CHILDREN = {w("pPr"), w("r"), w("proofErr"), w("bookmarkStart"), w("bookmarkEnd")}
SIMPLE_R_CHILDREN = {w("rPr"), w("t"), w("tab"), w("br"), w("noBreakHyphen"), w("lastRenderedPageBreak")}
SPECIAL_EMIT = {"tab": "tab", "br": "br", "nbh": "noBreakHyphen"}

_wid = [0]

class CompareError(Exception):
    pass


def wrap(kind, runs, author, date):
    _wid[0] += 1
    el = etree.Element(w(kind))
    el.set(w("id"), str(_wid[0])); el.set(w("author"), author); el.set(w("date"), date)
    for r in runs: el.append(r)
    return el


# ---------------------------------------------------------------- extraction

def para_charmap(p):
    parts, items = [], []
    for r in p.iter(w("r")):
        rpr = r.find(w("rPr"))
        for child in r:
            tag = child.tag
            if tag == w("t"):
                s = child.text or ""
                parts.append(s); items.extend([("t", rpr)] * len(s))
            elif tag == w("tab"):
                parts.append("\t"); items.append(("tab", rpr))
            elif tag == w("br"):
                parts.append("\n"); items.append(("br", rpr))
            elif tag == w("noBreakHyphen"):
                parts.append("‑"); items.append(("nbh", rpr))
    return "".join(parts), items


def is_simple(p):
    for child in p:
        if child.tag not in SIMPLE_P_CHILDREN: return False
        if child.tag == w("r"):
            for rc in child:
                if rc.tag not in SIMPLE_R_CHILDREN: return False
    return True


def para_text(p): return para_charmap(p)[0]

def tbl_text(tbl):
    return "\n".join(para_text(p) for p in tbl.iter(w("p")))

def unit_key(u):
    return para_text(u) if u.tag == w("p") else "\x02TBL\x02" + tbl_text(u)


# ------------------------------------------------------------------ emission

def runs_from_range(text, items, a, b, deleted):
    runs, i = [], a
    while i < b:
        kind, rpr = items[i]
        r = etree.Element(w("r"))
        if rpr is not None: r.append(copy.deepcopy(rpr))
        if kind == "t":
            j = i
            while j < b and items[j][0] == "t" and items[j][1] is rpr: j += 1
            t = etree.SubElement(r, w("delText" if deleted else "t"))
            t.text = text[i:j]; t.set(XML_SPACE, "preserve")
            i = j
        else:
            etree.SubElement(r, w(SPECIAL_EMIT[kind]))
            i += 1
        runs.append(r)
    return runs


def _mark_para_mark(p, kind, author, date):
    pPr = p.find(w("pPr"))
    if pPr is None:
        pPr = etree.Element(w("pPr")); p.insert(0, pPr)
    rpr = pPr.find(w("rPr"))
    if rpr is None: rpr = etree.SubElement(pPr, w("rPr"))
    rpr.append(wrap(kind, [], author, date))


def _clean_cloned_ppr(p):
    pPr = p.find(w("pPr"))
    if pPr is not None:
        for s in pPr.findall(w("sectPr")): pPr.remove(s)


def strike_paragraph(old_p, author, date):
    p = etree.Element(w("p"))
    src = old_p.find(w("pPr"))
    if src is not None: p.append(copy.deepcopy(src))
    _clean_cloned_ppr(p)
    text, items = para_charmap(old_p)
    if items:
        p.append(wrap("del", runs_from_range(text, items, 0, len(items), True), author, date))
    _mark_para_mark(p, "del", author, date)
    return p


def insert_mark_paragraph(new_p, author, date):
    p = copy.deepcopy(new_p)
    for r in list(p.iter(w("r"))):
        parent = r.getparent()
        if parent.tag in (w("rPr"), w("ins")): continue
        ins = wrap("ins", [], author, date)
        parent.insert(parent.index(r), ins)
        ins.append(r)
    _mark_para_mark(p, "ins", author, date)
    return p


TOKEN = re.compile(r"\s+|\S+")

_SENT_END = re.compile(r"[.;:?!]$")

def _seg_opcodes(otok, ntok):
    """Two-level diff for giant paragraphs: align sentence-bounded segments,
    then word-diff inside changed segment blocks. Returns token opcodes."""
    def segs(toks):
        # boundaries anchored to token CONTENT (not position), so an inserted
        # word re-synchronizes at the next anchor instead of shifting every
        # later segment; sentence ends are preferred anchors
        bounds, cur = [0], 0
        for k, t in enumerate(toks):
            cur += 1
            if cur >= 8 and (_SENT_END.search(t.rstrip())
                             or sum(t.encode()) % 29 == 0 or cur >= 512):
                bounds.append(k + 1); cur = 0
        if bounds[-1] != len(toks): bounds.append(len(toks))
        return ["".join(toks[bounds[i]:bounds[i+1]]) for i in range(len(bounds)-1)], bounds
    so, ob = segs(otok)
    sn, nb = segs(ntok)
    sm = difflib.SequenceMatcher(a=so, b=sn, autojunk=False)
    ops = []
    for op, i1, i2, j1, j2 in sm.get_opcodes():
        ti1, ti2, tj1, tj2 = ob[i1], ob[i2], nb[j1], nb[j2]
        if op == "equal":
            ops.append(("equal", ti1, ti2, tj1, tj2))
            continue
        sub_o, sub_n = otok[ti1:ti2], ntok[tj1:tj2]
        if len(sub_o) * len(sub_n) <= 4_000_000:
            sm2 = difflib.SequenceMatcher(a=sub_o, b=sub_n, autojunk=False)
            for op2, a1, a2, b1, b2 in sm2.get_opcodes():
                ops.append((op2, ti1 + a1, ti1 + a2, tj1 + b1, tj1 + b2))
        else:
            ops.append(("replace", ti1, ti2, tj1, tj2))
    return ops


def diff_paragraph(old_p, new_p, author, date, stats):
    ot, oi = para_charmap(old_p)
    nt, ni = para_charmap(new_p)
    otok, ntok = TOKEN.findall(ot), TOKEN.findall(nt)
    ooff = [0]; [ooff.append(ooff[-1] + len(t)) for t in otok]
    noff = [0]; [noff.append(noff[-1] + len(t)) for t in ntok]
    p = etree.Element(w("p"))
    pPr = new_p.find(w("pPr"))
    if pPr is not None: p.append(copy.deepcopy(pPr))
    # very long paragraphs make an exact quadratic word diff too slow: above
    # ~1200x1200 tokens, align sentence-sized segments first, then word-diff
    # only the changed segments (still verified character-exact afterwards)
    product = len(otok) * len(ntok)
    if product > 1_500_000:
        opcodes = _seg_opcodes(otok, ntok)
    else:
        sm = difflib.SequenceMatcher(a=otok, b=ntok, autojunk=False)
        opcodes = sm.get_opcodes()
    for op, i1, i2, j1, j2 in opcodes:
        if op in ("delete", "replace") and i2 > i1:
            runs = runs_from_range(ot, oi, ooff[i1], ooff[i2], True)
            if runs: p.append(wrap("del", runs, author, date))
            stats["chars_del"] += ooff[i2] - ooff[i1]
        if op in ("insert", "replace") and j2 > j1:
            runs = runs_from_range(nt, ni, noff[j1], noff[j2], False)
            if runs: p.append(wrap("ins", runs, author, date))
            stats["chars_ins"] += noff[j2] - noff[j1]
        if op == "equal":
            for r in runs_from_range(nt, ni, noff[j1], noff[j2], False):
                p.append(r)
    return p


# -------------------------------------------------------------------- tables

def strike_table(old_tbl, author, date, stats):
    tbl = copy.deepcopy(old_tbl)
    for tr in tbl.findall(w("tr")):
        trPr = tr.find(w("trPr"))
        if trPr is None:
            trPr = etree.Element(w("trPr")); tr.insert(0, trPr)
        trPr.append(wrap("del", [], author, date))
    for tc in tbl.iter(w("tc")):
        for old_p in [c for c in tc if c.tag == w("p")]:
            tc.replace(old_p, strike_paragraph(old_p, author, date))
    stats["tbl_replaced"] += 1
    stats["chars_del"] += len(tbl_text(old_tbl))
    return tbl


def insert_mark_table(new_tbl, author, date, stats):
    tbl = copy.deepcopy(new_tbl)
    for tr in tbl.findall(w("tr")):
        trPr = tr.find(w("trPr"))
        if trPr is None:
            trPr = etree.Element(w("trPr")); tr.insert(0, trPr)
        trPr.append(wrap("ins", [], author, date))
    for tc in tbl.iter(w("tc")):
        for new_p in [c for c in tc if c.tag == w("p")]:
            tc.replace(new_p, insert_mark_paragraph(new_p, author, date))
    stats["tbl_replaced"] += 1
    stats["chars_ins"] += len(tbl_text(new_tbl))
    return tbl


def diff_cell(old_tc, new_tc, author, date, stats):
    olds = [c for c in old_tc if c.tag == w("p")]
    news = [c for c in new_tc if c.tag == w("p")]
    merged = align_paragraph_lists(olds, news, author, date, stats)
    for c in list(new_tc):
        if c.tag == w("p"): new_tc.remove(c)
    for el in merged: new_tc.append(el)


def diff_table(old_tbl, new_tbl, author, date, stats):
    old_rows = old_tbl.findall(w("tr"))
    new_rows = new_tbl.findall(w("tr"))
    row_key = lambda tr: "\n".join(para_text(p) for p in tr.iter(w("p")))
    tbl = copy.deepcopy(new_tbl)
    out_rows = tbl.findall(w("tr"))

    def cells(tr): return [c for c in tr if c.tag == w("tc")]

    def diff_row_into(old_tr, out_tr):
        for o, n in zip(cells(old_tr), cells(out_tr)):
            diff_cell(o, n, author, date, stats)

    def strike_row(old_tr):
        tr = copy.deepcopy(old_tr)
        trPr = tr.find(w("trPr"))
        if trPr is None:
            trPr = etree.Element(w("trPr")); tr.insert(0, trPr)
        trPr.append(wrap("del", [], author, date))
        for tc in tr.iter(w("tc")):
            for old_p in [c for c in tc if c.tag == w("p")]:
                tc.replace(old_p, strike_paragraph(old_p, author, date))
        stats["chars_del"] += len(row_key(old_tr))
        return tr

    def ins_mark_row(out_tr):
        trPr = out_tr.find(w("trPr"))
        if trPr is None:
            trPr = etree.Element(w("trPr")); out_tr.insert(0, trPr)
        trPr.append(wrap("ins", [], author, date))
        stats["chars_ins"] += len(row_key(out_tr))
        for tc in out_tr.iter(w("tc")):
            for new_p in [c for c in tc if c.tag == w("p")]:
                tc.replace(new_p, insert_mark_paragraph(new_p, author, date))

    def cell_text(tc): return "\n".join(para_text(p) for p in tc.iter(w("p")))

    def compatible(o_tr, n_tr):
        oc, nc = cells(o_tr), cells(n_tr)
        if len(oc) != len(nc): return False
        for o, n in zip(oc, nc):
            if cell_text(o) != cell_text(n) and (o.find(w("tbl")) is not None
                                                 or n.find(w("tbl")) is not None):
                return False
        return True

    sm = difflib.SequenceMatcher(a=[row_key(r) for r in old_rows],
                                 b=[row_key(r) for r in new_rows], autojunk=False)
    inserts = []   # (anchor row in the output table or None-for-append, struck row)
    for op, i1, i2, j1, j2 in sm.get_opcodes():
        if op == "equal":
            continue
        block_o = old_rows[i1:i2]
        block_n = new_rows[j1:j2]
        pairs = pair_changed(block_o, block_n, row_key) + [(len(block_o), len(block_n))]
        oi = ni = 0
        for (ti, tj) in pairs:
            while oi < ti:
                anchor = out_rows[j1 + ni] if j1 + ni < len(out_rows) else None
                inserts.append((anchor, strike_row(block_o[oi]))); oi += 1
            while ni < tj:
                ins_mark_row(out_rows[j1 + ni]); ni += 1
            if ti < len(block_o):
                o_tr, out_tr = block_o[ti], out_rows[j1 + tj]
                if compatible(o_tr, block_n[tj]):
                    diff_row_into(o_tr, out_tr)
                else:
                    inserts.append((out_tr, strike_row(o_tr)))
                    ins_mark_row(out_tr)
                oi += 1; ni += 1
    for anchor, struck in inserts:
        if anchor is not None: anchor.addprevious(struck)
        else: tbl.append(struck)
    return tbl


# ---------------------------------------------------------------- alignment

def pair_changed(olds, news, keyf):
    if not olds or not news: return []
    ko_list = [keyf(o) for o in olds]
    kn_list = [keyf(n) for n in news]
    if len(olds) * len(news) > 250_000:
        return [(k, k) for k in range(min(len(olds), len(news)))
                if difflib.SequenceMatcher(None, ko_list[k], kn_list[k]).ratio() >= 0.5]
    cands = []
    for i, ko in enumerate(ko_list):
        for j, kn in enumerate(kn_list):
            sm = difflib.SequenceMatcher(None, ko, kn)
            if sm.real_quick_ratio() < 0.5 or sm.quick_ratio() < 0.5: continue
            r = sm.ratio()
            if r >= 0.5: cands.append((r, i, j))
    cands.sort(key=lambda x: -x[0])
    pairs, used_i, used_j = [], set(), set()
    for r, i, j in cands:
        if i in used_i or j in used_j: continue
        if any((i2 < i) != (j2 < j) for i2, j2 in pairs): continue
        pairs.append((i, j)); used_i.add(i); used_j.add(j)
    return sorted(pairs)


def merge_block(olds, news, pairs, make_del, make_pair, make_ins):
    out, oi, ni = [], 0, 0
    pairs = pairs + [(len(olds), len(news))]
    for (target_i, target_j) in pairs:
        while oi < target_i: out.append(make_del(olds[oi])); oi += 1
        while ni < target_j: out.append(make_ins(news[ni])); ni += 1
        if target_i < len(olds):
            out.append(make_pair(olds[target_i], news[target_j])); oi += 1; ni += 1
    return out


def align_paragraph_lists(olds, news, author, date, stats):
    def make_pair(o, n):
        if para_text(o) == para_text(n):
            stats["p_kept"] += 1
            return copy.deepcopy(n)
        if is_simple(o) and is_simple(n):
            stats["p_diffed"] += 1
            return diff_paragraph(o, n, author, date, stats)
        stats["p_replaced"] += 1
        stats["chars_del"] += len(para_text(o)); stats["chars_ins"] += len(para_text(n))
        frag = etree.Element("frag")
        frag.append(strike_paragraph(o, author, date))
        frag.append(insert_mark_paragraph(n, author, date))
        return frag
    def make_del(o):
        stats["p_struck"] += 1
        stats["chars_del"] += len(para_text(o))
        return strike_paragraph(o, author, date)
    def make_ins(n):
        stats["p_inserted"] += 1
        stats["chars_ins"] += len(para_text(n))
        return insert_mark_paragraph(n, author, date)

    sm = difflib.SequenceMatcher(a=[para_text(p) for p in olds],
                                 b=[para_text(p) for p in news], autojunk=False)
    out = []
    for op, i1, i2, j1, j2 in sm.get_opcodes():
        if op == "equal":
            for j in range(j1, j2):
                stats["p_kept"] += 1
                out.append(copy.deepcopy(news[j]))
        else:
            block_o, block_n = olds[i1:i2], news[j1:j2]
            pairs = pair_changed(block_o, block_n, para_text)
            out.extend(merge_block(block_o, block_n, pairs, make_del, make_pair, make_ins))
    flat = []
    for el in out:
        if el.tag == "frag": flat.extend(list(el))
        else: flat.append(el)
    return flat


# --------------------------------------------------------------- main compare

UNSUPPORTED_BODY = {w("sdt"), w("customXml")}

def load_doc(data, label):
    try:
        z = zipfile.ZipFile(io.BytesIO(data))
        xml = z.read("word/document.xml")
    except Exception:
        raise CompareError(f"The {label} file is not a valid .docx Word document.")
    if re.search(rb"<w:(ins|del|moveFrom|moveTo)[ >]", xml):
        raise CompareError(f"The {label} draft contains unresolved tracked changes. "
                           f"Accept or reject them in Word first, then upload again.")
    return z, xml, etree.fromstring(xml)


def body_units(root, label):
    body = root.find(w("body"))
    for c in body:
        if c.tag in UNSUPPORTED_BODY:
            raise CompareError(f"The {label} draft uses Word content controls, which this "
                               f"tool does not handle yet. Compare that one in Word instead.")
    return body, [c for c in body if c.tag in (w("p"), w("tbl"))]


MOVE_MIN_CHARS = 30

# ------------------------------------------------- report-only comparisons
# These inspect parts the tracked-changes redline does not mark (footnotes,
# headers/footers, formatting) and report differences to the reviewer. They
# never touch the output document, so the accept/reject guarantee is unchanged.

_RSID_ATTRS = re.compile(r'w:rsid\w*="[^"]*"')
_XMLNS_DECLS = re.compile(r' xmlns(:\w+)?="[^"]*"')

def _fmt_str(el):
    """Element serialized for formatting comparison: revision-save ids and
    inherited namespace declarations stripped (both vary between documents
    without any visible difference)."""
    s = etree.tostring(el, encoding="unicode")
    return _XMLNS_DECLS.sub("", _RSID_ATTRS.sub("", s))

def _rpr_key(rpr):
    if rpr is None: return ""
    c = copy.deepcopy(rpr)
    for tag in ("noProof",):
        for x in list(c.iter(w(tag))): x.getparent().remove(x)
    return _fmt_str(c)

def _canonical(p):
    """Formatting signature of a paragraph: paragraph properties plus merged
    (run-formatting, text) segments. Ignores run splits, bookmarks, proofing
    marks, comment anchors, and revision-save ids — so text-identical
    paragraphs compare equal unless something VISIBLE differs."""
    pPr = p.find(w("pPr"))
    sig = [_fmt_str(pPr) if pPr is not None else ""]
    text, items = para_charmap(p)
    memo = {}
    def key_of(rpr):
        k = id(rpr)
        if k not in memo: memo[k] = _rpr_key(rpr)
        return memo[k]
    i = 0
    while i < len(items):
        key = key_of(items[i][1])
        j = i
        while j < len(items) and key_of(items[j][1]) == key: j += 1
        sig.append(key + "\x01" + text[i:j])
        i = j
    return "\x02".join(sig)


def _snippet(t, n=80):
    t = " ".join(t.split())
    if not t: return "(empty paragraph — spacing or layout changed)"
    return t if len(t) <= n else t[:n - 1] + "…"


def _diff_snippet_html(old_t, new_t, cap=400):
    """Small word-level red/blue HTML diff for report panels."""
    out = []
    sm = difflib.SequenceMatcher(a=TOKEN.findall(old_t), b=TOKEN.findall(new_t), autojunk=False)
    for op, i1, i2, j1, j2 in sm.get_opcodes():
        a = "".join(sm.a[i1:i2]); b = "".join(sm.b[j1:j2])
        if op == "equal": out.append(htmlmod.escape(b))
        else:
            if a: out.append("<del>" + htmlmod.escape(a) + "</del>")
            if b: out.append("<ins>" + htmlmod.escape(b) + "</ins>")
    s = "".join(out)
    return s if len(s) <= cap else s[:cap] + "…"


def _part_texts(z, pattern):
    """Sorted visible text of every part matching pattern (headers, footers)."""
    chunks = []
    for n in sorted(z.namelist()):
        if re.match(pattern, n):
            root = etree.fromstring(z.read(n))
            chunks.append("\n".join(para_text(p) for p in root.iter(w("p")) if para_text(p)))
    return "\n".join(c for c in chunks if c)


def _footnote_texts(z):
    """(id, text) for real footnotes/endnotes (separators skipped)."""
    notes = []
    for part, tag in (("word/footnotes.xml", "footnote"), ("word/endnotes.xml", "endnote")):
        if part not in z.namelist(): continue
        root = etree.fromstring(z.read(part))
        for fn in root.iter(w(tag)):
            if fn.get(w("type")):   # separator / continuationSeparator
                continue
            t = "\n".join(para_text(p) for p in fn.iter(w("p"))).strip()
            if t: notes.append(t)
    return notes


def report_footnotes(zold, znew):
    old, new = _footnote_texts(zold), _footnote_texts(znew)
    if not old and not new: return None
    sm = difflib.SequenceMatcher(a=old, b=new, autojunk=False)
    added, deleted, modified, details = 0, 0, 0, []
    for op, i1, i2, j1, j2 in sm.get_opcodes():
        if op == "equal": continue
        block_o, block_n = old[i1:i2], new[j1:j2]
        pairs = pair_changed(block_o, block_n, lambda x: x)
        po = {i for i, _ in pairs}; pn = {j for _, j in pairs}
        for i, j in pairs:
            modified += 1
            if len(details) < 15:
                details.append({"kind": "modified", "html": _diff_snippet_html(block_o[i], block_n[j])})
        for i in range(len(block_o)):
            if i not in po:
                deleted += 1
                if len(details) < 15: details.append({"kind": "deleted", "html": "<del>" + htmlmod.escape(_snippet(block_o[i], 200)) + "</del>"})
        for j in range(len(block_n)):
            if j not in pn:
                added += 1
                if len(details) < 15: details.append({"kind": "added", "html": "<ins>" + htmlmod.escape(_snippet(block_n[j], 200)) + "</ins>"})
    if not (added or deleted or modified): return None
    return {"added": added, "deleted": deleted, "modified": modified, "details": details}


def report_headers_footers(zold, znew):
    out = {}
    for label, pat in (("headers", r"word/header\d+\.xml"), ("footers", r"word/footer\d+\.xml")):
        a, b = _part_texts(zold, pat), _part_texts(znew, pat)
        if a != b:
            out[label] = _diff_snippet_html(a, b, cap=600)
    return out or None


def report_likely_moves(del_paras, ins_paras, already_moved):
    """Deleted-here / similar-inserted-there pairs (moved AND edited). Reported
    only — the redline keeps them as ordinary strike + insert."""
    cands = []
    dels = [(i, para_text(p).strip()) for i, p in enumerate(del_paras)
            if len(para_text(p).strip()) >= 60 and para_text(p).strip() not in already_moved]
    inss = [(j, para_text(p).strip()) for j, p in enumerate(ins_paras)
            if len(para_text(p).strip()) >= 60 and para_text(p).strip() not in already_moved]
    if not dels or not inss or len(dels) * len(inss) > 250_000: return []
    for i, dt in dels:
        for j, nt in inss:
            sm = difflib.SequenceMatcher(None, dt, nt)
            if sm.real_quick_ratio() < 0.82 or sm.quick_ratio() < 0.82: continue
            r = sm.ratio()
            if 0.82 <= r < 1.0: cands.append((r, i, j, dt, nt))
    cands.sort(key=lambda x: -x[0])
    used_i, used_j, out = set(), set(), []
    for r, i, j, dt, nt in cands:
        if i in used_i or j in used_j: continue
        used_i.add(i); used_j.add(j)
        if len(out) < 10:
            out.append({"similarity": round(r * 100), "html": _diff_snippet_html(dt, nt)})
    return out


def _is_toc_para(p):
    pPr = p.find(w("pPr"))
    if pPr is None: return False
    st = pPr.find(w("pStyle"))
    return st is not None and (st.get(w("val")) or "").upper().startswith("TOC")


def compare(old_bytes, new_bytes, author):
    date = datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")
    zold, _, old_root = load_doc(old_bytes, "old")
    znew, new_xml, new_root = load_doc(new_bytes, "new")
    _, old_units = body_units(old_root, "old")
    body, new_units = body_units(new_root, "new")

    stats = dict(p_kept=0, p_diffed=0, p_replaced=0, p_struck=0, p_inserted=0,
                 chars_ins=0, chars_del=0, tbl_diffed=0, tbl_replaced=0, moves=0,
                 toc_changes=0, total_chars=0, pct_changed=0, format_only=0)
    author_moved = author + " (moved)"

    # ---- pass 1: alignment decisions only, no XML built yet
    actions = []   # ("keep", new, old) | ("pair", old, new) | ("del", unit) | ("ins", unit)
    sm = difflib.SequenceMatcher(a=[unit_key(u) for u in old_units],
                                 b=[unit_key(u) for u in new_units], autojunk=False)
    for op, i1, i2, j1, j2 in sm.get_opcodes():
        if op == "equal":
            actions.extend(("keep", new_units[j1 + k], old_units[i1 + k])
                           for k in range(j2 - j1))
        else:
            block_o, block_n = old_units[i1:i2], new_units[j1:j2]
            pairs = pair_changed(block_o, block_n, unit_key)
            actions.extend(merge_block(block_o, block_n, pairs,
                                       lambda o: ("del", o),
                                       lambda o, n: ("pair", o, n),
                                       lambda n: ("ins", n)))

    # ---- pass 2: moved paragraphs — deleted here, reinserted verbatim there.
    # Litera convention: shown green instead of red/blue. Rule: identical text,
    # at least MOVE_MIN_CHARS characters, appearing exactly once on each side.
    def _mv_key(u):
        if u.tag != w("p"): return None
        t = para_text(u).strip()
        return t if len(t) >= MOVE_MIN_CHARS else None
    del_counts, ins_counts = {}, {}
    for act in actions:
        if act[0] == "del":
            k = _mv_key(act[1])
            if k: del_counts[k] = del_counts.get(k, 0) + 1
        elif act[0] == "ins":
            k = _mv_key(act[1])
            if k: ins_counts[k] = ins_counts.get(k, 0) + 1
    moved = {k for k, c in del_counts.items() if c == 1 and ins_counts.get(k) == 1}
    stats["moves"] = len(moved)

    # ---- pass 3: build the tracked-changes body
    format_samples = []

    def note_toc(u):
        if u.tag == w("p") and _is_toc_para(u): stats["toc_changes"] += 1

    def build_pair(o, n):
        note_toc(n)
        if o.tag == w("tbl") and n.tag == w("tbl"):
            if tbl_text(o) == tbl_text(n):
                stats["p_kept"] += 1
                return [copy.deepcopy(n)]
            stats["tbl_diffed"] += 1
            return [diff_table(o, n, author, date, stats)]
        if o.tag == w("tbl") or n.tag == w("tbl"):
            return [strike_table(o, author, date, stats) if o.tag == w("tbl")
                    else strike_paragraph(o, author, date),
                    insert_mark_table(n, author, date, stats) if n.tag == w("tbl")
                    else insert_mark_paragraph(n, author, date)]
        if para_text(o) == para_text(n):
            stats["p_kept"] += 1
            if _canonical(o) != _canonical(n):
                stats["format_only"] += 1
                if len(format_samples) < 15: format_samples.append(_snippet(para_text(n)))
            return [copy.deepcopy(n)]
        if is_simple(o) and is_simple(n):
            stats["p_diffed"] += 1
            return [diff_paragraph(o, n, author, date, stats)]
        stats["p_replaced"] += 1
        stats["chars_del"] += len(para_text(o)); stats["chars_ins"] += len(para_text(n))
        return [strike_paragraph(o, author, date),
                insert_mark_paragraph(n, author, date)]

    del_paras, ins_paras = [], []
    flat = []
    for act in actions:
        kind = act[0]
        if kind == "keep":
            stats["p_kept"] += 1
            n_u, o_u = act[1], act[2]
            if n_u.tag == w("p") and _canonical(o_u) != _canonical(n_u):
                stats["format_only"] += 1
                if len(format_samples) < 15: format_samples.append(_snippet(para_text(n_u)))
            flat.append(copy.deepcopy(n_u))
        elif kind == "pair":
            flat.extend(build_pair(act[1], act[2]))
        elif kind == "del":
            u = act[1]
            note_toc(u)
            if u.tag == w("tbl"):
                flat.append(strike_table(u, author, date, stats))
            else:
                stats["p_struck"] += 1
                stats["chars_del"] += len(para_text(u))
                mk = _mv_key(u)
                if mk not in moved: del_paras.append(u)
                a = author_moved if mk in moved else author
                flat.append(strike_paragraph(u, a, date))
        elif kind == "ins":
            u = act[1]
            note_toc(u)
            if u.tag == w("tbl"):
                flat.append(insert_mark_table(u, author, date, stats))
            else:
                stats["p_inserted"] += 1
                stats["chars_ins"] += len(para_text(u))
                mk = _mv_key(u)
                if mk not in moved: ins_paras.append(u)
                a = author_moved if mk in moved else author
                flat.append(insert_mark_paragraph(u, a, date))

    tail = [c for c in body if c.tag not in (w("p"), w("tbl"))]
    for c in list(body): body.remove(c)
    for el in flat: body.append(el)
    for c in tail: body.append(c)

    pristine_new = etree.fromstring(new_xml)
    verify_info = verify(new_root, old_root, pristine_new)

    total = sum(len(t) for t in texts_of(pristine_new)) or 1
    stats["total_chars"] = total
    stats["pct_changed"] = round(100.0 * min(1.0, (stats["chars_ins"] + stats["chars_del"]) / (2.0 * total)), 1)

    reports = {
        "footnotes": report_footnotes(zold, znew),
        "headers_footers": report_headers_footers(zold, znew),
        "format_samples": format_samples,
        "likely_moves": report_likely_moves(del_paras, ins_paras, moved),
    }

    out_bytes = write_docx_bytes(znew, new_root)
    blackline_bytes = write_docx_bytes(znew, flatten_blackline_root(new_root))
    html = render_html(new_root)
    if len(html) > 2_500_000:   # keep the response inside platform limits
        html = ""
    return out_bytes, blackline_bytes, stats, verify_info, html, reports


# ------------------------------------------------------------- verification

def _row_marked(tr, kind):
    trPr = tr.find(w("trPr"))
    return trPr is not None and trPr.find(w(kind)) is not None

def _para_mark(p, kind):
    pPr = p.find(w("pPr"))
    if pPr is None: return False
    rpr = pPr.find(w("rPr"))
    return rpr is not None and rpr.find(w(kind)) is not None

def _unwrap(el):
    parent = el.getparent()
    idx = parent.index(el)
    for child in reversed(list(el)):
        parent.insert(idx, child)
    parent.remove(el)

def simulate(root, accept):
    r = copy.deepcopy(root)
    kill = "del" if accept else "ins"
    doomed_paras = [p for p in r.iter(w("p")) if _para_mark(p, kill)]
    for tr in list(r.iter(w("tr"))):
        if _row_marked(tr, kill): tr.getparent().remove(tr)
    if accept:
        for el in list(r.iter(w("del"))):
            if el.getparent() is not None: el.getparent().remove(el)
        for el in list(r.iter(w("ins"))):
            if el.getparent() is not None and len(el):
                _unwrap(el)
    else:
        for dt in list(r.iter(w("delText"))):
            dt.tag = w("t")
        for el in list(r.iter(w("del"))):
            parent = el.getparent()
            if parent is None: continue
            if parent.tag == w("rPr"): parent.remove(el)
            else: _unwrap(el)
        for el in list(r.iter(w("ins"))):
            if el.getparent() is not None: el.getparent().remove(el)
    for p in doomed_paras:
        if (p.getparent() is not None and not para_text(p)
                and not any(True for _ in p.iter(w("r")))):
            p.getparent().remove(p)
    return [para_charmap(p)[0] for p in r.iter(w("p"))]


def texts_of(root):
    return [para_charmap(p)[0] for p in root.iter(w("p"))]


def verify(out_root, old_root, new_root):
    for label, got, want in (("accept-all == new draft", simulate(out_root, True), texts_of(new_root)),
                             ("reject-all == old draft", simulate(out_root, False), texts_of(old_root))):
        if got != want:
            detail = f"paragraph counts {len(got)} vs {len(want)}"
            for k in range(min(len(got), len(want))):
                if got[k] != want[k]:
                    detail = f"paragraph {k}: produced {got[k][:80]!r}, expected {want[k][:80]!r}"
                    break
            raise CompareError(f"Internal verification failed ({label}; {detail}). "
                               f"No redline was produced — this document pair hit a case "
                               f"the tool does not handle; compare it in Word.")
    return {"accept_exact": True, "reject_exact": True,
            "paragraphs_new": len(texts_of(new_root)), "paragraphs_old": len(texts_of(old_root))}


INS_COLOR, DEL_COLOR, MOVE_COLOR = "0000FF", "FF0000", "008000"

def _is_moved(el):
    return (el.get(w("author")) or "").endswith("(moved)")

def flatten_blackline_root(root):
    """Bake the tracked changes into colored character formatting so ANY
    renderer shows the markup: blue underline inserted, red strikethrough
    deleted, green for moved paragraphs — the Litera blackline look."""
    r = copy.deepcopy(root)
    def paint(run, color, underline=False, strike=False):
        rpr = run.find(w("rPr"))
        if rpr is None:
            rpr = etree.Element(w("rPr")); run.insert(0, rpr)
        def ensure(tag):
            el = rpr.find(w(tag))
            if el is None: el = etree.SubElement(rpr, w(tag))
            return el
        ensure("color").set(w("val"), color)
        if underline: ensure("u").set(w("val"), "single")
        if strike: ensure("strike").set(w("val"), "true")
    for ins in list(r.iter(w("ins"))):
        parent = ins.getparent()
        if parent is None: continue
        if parent.tag in (w("rPr"), w("trPr")):
            parent.remove(ins); continue
        color = MOVE_COLOR if _is_moved(ins) else INS_COLOR
        for run in list(ins.iter(w("r"))): paint(run, color, underline=True)
        _unwrap(ins)
    for d in list(r.iter(w("del"))):
        parent = d.getparent()
        if parent is None: continue
        if parent.tag in (w("rPr"), w("trPr")):
            parent.remove(d); continue
        color = MOVE_COLOR if _is_moved(d) else DEL_COLOR
        for run in list(d.iter(w("r"))): paint(run, color, strike=True)
        _unwrap(d)
    for dt in list(r.iter(w("delText"))):
        dt.tag = w("t")
    return r


def write_docx_bytes(zsrc, root):
    data = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zout:
        for n in zsrc.namelist():
            zout.writestr(n, data if n == "word/document.xml" else zsrc.read(n))
    return buf.getvalue()


# ------------------------------------------------------------- HTML rendering

def _run_html(r, ctx):
    rpr = r.find(w("rPr"))
    bold = rpr is not None and rpr.find(w("b")) is not None
    ital = rpr is not None and rpr.find(w("i")) is not None
    parts = []
    for child in r:
        tag = child.tag
        if tag in (w("t"), w("delText")):
            parts.append(htmlmod.escape(child.text or ""))
        elif tag == w("tab"):
            parts.append('<span class="tab"></span>')
        elif tag == w("br"):
            parts.append("<br>")
        elif tag == w("noBreakHyphen"):
            parts.append("‑")
    s = "".join(parts)
    if not s: return ""
    if bold: s = f"<b>{s}</b>"
    if ital: s = f"<i>{s}</i>"
    return s


def _content_html(el, ctx):
    """Render paragraph-level content: runs, ins/del wrappers, link wrappers."""
    parts = []
    for child in el:
        tag = child.tag
        if tag == w("r"):
            parts.append(_run_html(child, ctx))
        elif tag == w("ins"):
            inner = _content_html(child, ctx)
            cls = ' class="mv"' if _is_moved(child) else ""
            if inner: parts.append(f"<ins{cls}>{inner}</ins>"); ctx["chg"] = True
        elif tag == w("del"):
            inner = _content_html(child, ctx)
            cls = ' class="mv"' if _is_moved(child) else ""
            if inner: parts.append(f"<del{cls}>{inner}</del>"); ctx["chg"] = True
        elif tag in (w("hyperlink"), w("smartTag"), w("fldSimple")):
            parts.append(_content_html(child, ctx))
    return "".join(parts)


def _para_html(p):
    ctx = {"chg": False}
    body = _content_html(p, ctx)
    if _para_mark(p, "ins") or _para_mark(p, "del"): ctx["chg"] = True
    cls = ' class="chg"' if ctx["chg"] else ""
    return f"<p{cls}>{body or '&nbsp;'}</p>", ctx["chg"]


def _tbl_html(tbl):
    changed = False
    rows = []
    for tr in tbl.findall(w("tr")):
        cells = []
        for tc in [c for c in tr if c.tag == w("tc")]:
            tcPr = tc.find(w("tcPr"))
            span = ""
            if tcPr is not None:
                gs = tcPr.find(w("gridSpan"))
                if gs is not None: span = f' colspan="{gs.get(w("val"))}"'
            inner = []
            for c in tc:
                if c.tag == w("p"):
                    h, chg = _para_html(c)
                    changed = changed or chg
                    inner.append(h)
                elif c.tag == w("tbl"):
                    h, chg = _tbl_html(c)
                    changed = changed or chg
                    inner.append(h)
            cells.append(f"<td{span}>{''.join(inner)}</td>")
        if _row_marked(tr, "ins") or _row_marked(tr, "del"): changed = True
        rows.append(f"<tr>{''.join(cells)}</tr>")
    cls = ' class="chg"' if changed else ""
    return f"<table{cls}>{''.join(rows)}</table>", changed


def render_html(root):
    body = root.find(w("body"))
    out = []
    for child in body:
        if child.tag == w("p"):
            out.append(_para_html(child)[0])
        elif child.tag == w("tbl"):
            out.append(_tbl_html(child)[0])
    return "".join(out)




# ----------------------------------------------------------------- CLI harness

def _plain(html_snippet):
    import re as _re
    s = _re.sub(r"<del>(.*?)</del>", lambda m: "[-" + m.group(1) + "-]", html_snippet)
    s = _re.sub(r"<ins>(.*?)</ins>", lambda m: "{+" + m.group(1) + "+}", s)
    s = _re.sub(r"<[^>]+>", "", s)
    return htmlmod.unescape(s)


def main():
    ap = argparse.ArgumentParser(description="Compare two .docx drafts into a tracked-changes redline + blackline PDF")
    ap.add_argument("--old", required=True, help="the earlier draft")
    ap.add_argument("--new", required=True, help="the later draft")
    ap.add_argument("--out", required=True, help="output basename (no extension)")
    ap.add_argument("--author", default="Compare")
    ap.add_argument("--no-pdf", action="store_true")
    ap.add_argument("--soffice", default="/opt/homebrew/bin/soffice")
    a = ap.parse_args()

    try:
        out_bytes, blackline_bytes, stats, ver, html, reports = compare(
            open(a.old, "rb").read(), open(a.new, "rb").read(), a.author)
    except CompareError as e:
        sys.exit(f"ERROR: {e}")

    total_changes = (stats["p_diffed"] + stats["p_replaced"] + stats["p_struck"]
                     + stats["p_inserted"] + stats["tbl_diffed"] + stats["tbl_replaced"])
    print(f"compare: {os.path.basename(a.old)}  ->  {os.path.basename(a.new)}")
    print(f"  unchanged units kept verbatim : {stats['p_kept']}")
    print(f"  paragraphs word-diffed        : {stats['p_diffed']}")
    print(f"  paragraphs replaced whole     : {stats['p_replaced']}  (links/fields/footnote marks inside)")
    print(f"  paragraphs deleted            : {stats['p_struck']}")
    print(f"  paragraphs added              : {stats['p_inserted']}")
    print(f"  tables diffed cell-by-cell    : {stats['tbl_diffed']}   tables replaced whole: {stats['tbl_replaced']}")
    print(f"  characters inserted {stats['chars_ins']:,} / deleted {stats['chars_del']:,}"
          f"  (~{stats['pct_changed']}% of the text)")
    if stats.get("moves"):
        print(f"  moved paragraphs (shown green): {stats['moves']}")
    if stats.get("toc_changes"):
        print(f"  of the changed paragraphs, in the table of contents: {stats['toc_changes']}")
    if total_changes == 0:
        print("  NO DIFFERENCES FOUND — the drafts' visible text is identical.")
    print(f"  VERIFY accept-all == NEW: OK (character-exact, {ver['paragraphs_new']} paragraphs)")
    print(f"  VERIFY reject-all == OLD: OK (character-exact, {ver['paragraphs_old']} paragraphs)")

    fn = reports.get("footnotes")
    if fn:
        print(f"  FOOTNOTES (reported only, not marked in the redline): "
              f"{fn['added']} added, {fn['deleted']} deleted, {fn['modified']} modified")
        for d in fn["details"][:6]:
            print(f"    - [{d['kind']}] {_plain(d['html'])[:150]}")
    hf = reports.get("headers_footers")
    if hf:
        for part, snip in hf.items():
            print(f"  {part.upper()} text changed (reported only): {_plain(snip)[:150]}")
    if stats.get("format_only"):
        print(f"  formatting-only changes (text identical, reported only): {stats['format_only']}")
        for t in reports.get("format_samples", [])[:5]:
            print(f"    - {t[:120]}")
    lm = reports.get("likely_moves")
    if lm:
        print(f"  paragraphs that look moved AND edited (kept as delete+insert): {len(lm)}")
        for d in lm[:5]:
            print(f"    - {d['similarity']}% similar: {_plain(d['html'])[:130]}")

    out_docx = a.out + ".docx"
    open(out_docx, "wb").write(out_bytes)
    print(f"  wrote {out_docx}")

    if not a.no_pdf:
        flat_docx = a.out + ".blackline.docx"
        open(flat_docx, "wb").write(blackline_bytes)
        outdir = os.path.dirname(os.path.abspath(a.out)) or "."
        res = subprocess.run([a.soffice, "--headless", "--convert-to", "pdf",
                              "--outdir", outdir, flat_docx],
                             capture_output=True, text=True, timeout=600)
        pdf = os.path.splitext(flat_docx)[0] + ".pdf"
        if os.path.exists(pdf):
            final_pdf = a.out + ".pdf"
            if os.path.abspath(pdf) != os.path.abspath(final_pdf):
                shutil.move(pdf, final_pdf)
            os.remove(flat_docx)
            print(f"  wrote {final_pdf}")
        else:
            print(f"  PDF conversion failed (kept {flat_docx}); soffice said: {res.stderr[:300]}")


if __name__ == "__main__":
    main()
