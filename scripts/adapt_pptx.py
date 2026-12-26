#!/usr/bin/env python3
"""Academic PPT template adaptation — v2 crash-proof one-command pipeline.

ONE COMMAND (the whole job):
  python3 adapt_pptx.py run --input /input --output /app/output
  [optional refinement: --spec /app/work/spec.json]

Pipeline: placeholder contract-complete result.json FIRST -> discover
case.json/task.md/template/deck/materials anywhere under --input ->
inspect template (stdlib) -> extract content from task.md/materials/deck
(or --spec override) -> build deck ON the template's own masters/layouts/
theme with a pure-stdlib OOXML engine (python-pptx NOT required; no
"copy the template and give up" fallback) -> audit + auto-fix loop ->
contract-complete result.json + adaptation_report.md. Any exception still
leaves a parseable result.json with case_id + every output_contract field
(status partial/failed, error in limits, nothing fabricated). Exit 0
whenever result.json exists.

Subcommands: run | build --template T --spec S --out D |
             restyle --deck D [--template T] --spec S --out D | --self-test
Spec schema: examples/spec_example.json. Engine: stdlib zipfile+XML only.
"""
import argparse, csv, io, json, os, re, shutil, sys, tempfile, zipfile
import xml.etree.ElementTree as ET
from xml.sax.saxutils import escape as xesc
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from _common import (NS, atomic_dump_json, contract_field_names, dump_json,
                     est_text_overflow, fill_contract, placeholder_residue,
                     read_case_tolerant, slide_parts, EMU_PER_INCH)

for _p, _u in NS.items():
    ET.register_namespace(_p, _u)
ET.register_namespace("mc", "http://schemas.openxmlformats.org/markup-compatibility/2006")
A, P, R = NS["a"], NS["p"], NS["r"]
EMU = EMU_PER_INCH
XML_DECL = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
NSDECL = f'xmlns:a="{A}" xmlns:r="{R}" xmlns:p="{P}"'
REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
ET.register_namespace("", REL_NS)

def q(ns, tag):
    return f"{{{ns}}}{tag}"

def _clean(text):
    return re.sub(r"[\x00-\x08\x0b\x0c\x0e-\x1f]", "", str(text))

# ---------------- slide XML generation (native editable shapes) ----------------
def _rpr(font, size_pt, color, bold=False):
    sz = f' sz="{int(size_pt * 100)}"' if size_pt else ""
    b = ' b="1"' if bold else ""
    fill = (f'<a:solidFill><a:srgbClr val="{color.lstrip("#").upper()}"/></a:solidFill>'
            if color else "")
    fonts = (f'<a:latin typeface="{xesc(font)}"/><a:ea typeface="{xesc(font)}"/>'
             f'<a:cs typeface="{xesc(font)}"/>' if font else "")
    return f'<a:rPr lang="zh-CN"{sz}{b} dirty="0">{fill}{fonts}</a:rPr>'

def _para(text, font, size, color, bold=False, level=0, align=None, space_after=6,
          bullet=False):
    algn = f' algn="{align}"' if align else ""
    # spcPts unit is 1/100 pt. Bullets need explicit buChar+indent: the
    # generated shape's empty lstStyle inherits no bullet from most layouts,
    # so without this body text renders as a plain unindented block.
    bu = ""
    if bullet:
        marl = 228600 * (level + 1)
        char = ("•", "–", "·")[min(level, 2)]
        algn += f' marL="{marl}" indent="-228600"'
        bu = (f'<a:buFont typeface="Arial" pitchFamily="34" charset="0"/>'
              f'<a:buChar char="{char}"/>')
    return (f'<a:p><a:pPr lvl="{level}"{algn}>'
            f'<a:lnSpc><a:spcPct val="110000"/></a:lnSpc>'
            f'<a:spcAft><a:spcPts val="{int(space_after * 100)}"/></a:spcAft>'
            f'{bu}</a:pPr>'
            f'<a:r>{_rpr(font, size, color, bold)}<a:t>{xesc(_clean(text))}</a:t></a:r>'
            f'<a:endParaRPr lang="zh-CN"/></a:p>')

def _fit(text, box, start_pt, min_pt):
    size, shrunk = float(start_pt), False
    while size > min_pt and est_text_overflow(text, box, size) > 1.0:
        size = max(float(min_pt), size - 2); shrunk = True
    return size, shrunk

def _shape(sid, name, box, paras, ph_type=None, ph_idx=None):
    x, y, cx, cy = [int(v) for v in box]
    ph = ""
    if ph_type:
        idx = f' idx="{ph_idx}"' if ph_idx is not None else ""
        ph = f'<p:ph type="{ph_type}"{idx}/>'
    return (f'<p:sp><p:nvSpPr><p:cNvPr id="{sid}" name="{xesc(name)}"/>'
            f'<p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr>'
            f'<p:nvPr>{ph}</p:nvPr></p:nvSpPr>'
            f'<p:spPr><a:xfrm><a:off x="{x}" y="{y}"/><a:ext cx="{cx}" cy="{cy}"/></a:xfrm>'
            f'<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>'
            f'<p:txBody><a:bodyPr wrap="square"><a:normAutofit/></a:bodyPr>'
            f'<a:lstStyle/>{"".join(paras)}</p:txBody></p:sp>')

def _table_frame(sid, box, rows, style):
    x, y, cx, cy = [int(v) for v in box]
    cols = max(len(r) for r in rows)
    col_w = cx // cols
    row_h = max(int(0.34 * EMU), cy // max(1, len(rows)))
    accent = (style.get("accent_color") or "2E75B6").lstrip("#").upper()
    grid = "".join(f'<a:gridCol w="{col_w}"/>' for _ in range(cols))
    trs = []
    for ri, row in enumerate(rows):
        cells = []
        for ci in range(cols):
            val = str(row[ci]) if ci < len(row) else ""
            fill = (f'<a:solidFill><a:srgbClr val="{accent}"/></a:solidFill>'
                    if ri == 0 else "")
            para = _para(val, style.get("body_font"), style.get("table_size", 12),
                         "FFFFFF" if ri == 0 else style.get("body_color"),
                         bold=(ri == 0), space_after=0)
            cells.append(f'<a:tc><a:txBody><a:bodyPr/><a:lstStyle/>{para}</a:txBody>'
                         f'<a:tcPr marL="68580" marR="68580" marT="22860" marB="22860" '
                         f'anchor="ctr">{fill}</a:tcPr></a:tc>')
        trs.append(f'<a:tr h="{row_h}">{"".join(cells)}</a:tr>')
    return (f'<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="{sid}" name="Table"/>'
            f'<p:cNvGraphicFramePr><a:graphicFrameLocks noGrp="1"/></p:cNvGraphicFramePr>'
            f'<p:nvPr/></p:nvGraphicFramePr>'
            f'<p:xfrm><a:off x="{x}" y="{y}"/><a:ext cx="{cx}" cy="{row_h * len(rows)}"/></p:xfrm>'
            f'<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table">'
            f'<a:tbl><a:tblPr firstRow="1" bandRow="1">'
            f'<a:tableStyleId>{{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}}</a:tableStyleId>'
            f'</a:tblPr><a:tblGrid>{grid}</a:tblGrid>{"".join(trs)}</a:tbl>'
            f'</a:graphicData></a:graphic></p:graphicFrame>')

def _pic(sid, box, rid, name="Picture"):
    x, y, cx, cy = [int(v) for v in box]
    return (f'<p:pic><p:nvPicPr><p:cNvPr id="{sid}" name="{xesc(name)}"/>'
            f'<p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr><p:nvPr/></p:nvPicPr>'
            f'<p:blipFill><a:blip r:embed="{rid}"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>'
            f'<p:spPr><a:xfrm><a:off x="{x}" y="{y}"/><a:ext cx="{cx}" cy="{cy}"/></a:xfrm>'
            f'<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>')

def _bullets(add, lines, box, style, bf, bc, min_pt, idx=1):
    parsed = []
    for line in lines:
        m = re.match(r"^(\s*)[-*•]?\s*(.*)$", str(line))
        level = min(2, len(m.group(1)) // 2) if m else 0
        parsed.append((level, m.group(2) if m else str(line)))
    text_all = "\n".join(t for _, t in parsed)
    size, shrunk = _fit(text_all, box, style.get("body_size", 18), min_pt)
    events = [f"body font shrunk to {size:g}pt"] if shrunk else []
    paras = [_para(t, bf, max(min_pt, size - 2 * lv), bc, level=lv,
                   space_after=4, bullet=True)
             for lv, t in parsed if t.strip()]
    if paras:
        add("Content", box, paras, "body", idx)
    return events

def slide_xml(ss, style, size_emu, idx, total, image_rid=None):
    """One slide's XML from a spec entry. Returns (xml, events)."""
    W, H = size_emu
    events, shapes, sid = [], [], 2
    layout = ss.get("layout", "title_content")
    min_pt = style.get("min_size", 10)
    tf = style.get("title_font") or style.get("font")
    bf = style.get("body_font") or style.get("font")
    tc, bc = style.get("title_color"), style.get("body_color")
    def add(*a, **k):
        nonlocal sid
        shapes.append(_shape(sid, *a, **k)); sid += 1
    title = ss.get("title", "")
    if layout == "title":
        box = (0.7 * EMU, 0.30 * H, W - 1.4 * EMU, 0.22 * H)
        size, shrunk = _fit(title, box, style.get("title_size", 36), max(min_pt, 20))
        if shrunk: events.append(f"title font shrunk to {size:g}pt")
        if title:
            add("Title", box, [_para(title, tf, size, tc, True, align="ctr")], "ctrTitle")
        if ss.get("subtitle"):
            box2 = (0.9 * EMU, 0.55 * H, W - 1.8 * EMU, 0.18 * H)
            s2, _ = _fit(ss["subtitle"], box2, style.get("body_size", 18), min_pt)
            add("Subtitle", box2, [_para(ss["subtitle"], bf, s2, bc, align="ctr")], "subTitle", 1)
    else:
        if title:
            box = (0.55 * EMU, 0.32 * EMU, W - 1.1 * EMU, 0.95 * EMU)
            size, shrunk = _fit(title, box, style.get("title_size", 28), max(min_pt, 18))
            if shrunk: events.append(f"title font shrunk to {size:g}pt")
            add("Title", box, [_para(title, tf, size, tc, True)], "title")
        lines = ss.get("bullets") or ([ss["body"]] if ss.get("body") else [])
        has_table, has_img = bool(ss.get("table")), bool(image_rid)
        body_top = 1.45 * EMU
        extra = 1.15 * EMU if (has_table or has_img or ss.get("caption")) else 0.75 * EMU
        body_h = max(0.8 * EMU, H - body_top - extra)
        if lines and layout == "two_content":
            mid = (len(lines) + 1) // 2
            for col, chunk in enumerate((lines[:mid], lines[mid:])):
                if not chunk: continue
                box = ((0.55 + col * (W / EMU / 2)) * EMU, body_top,
                       W / 2 - 0.85 * EMU, body_h)
                events += _bullets(add, chunk, box, style, bf, bc, min_pt, idx=1 + col)
        elif lines:
            box = (0.65 * EMU, body_top, W - 1.3 * EMU, body_h)
            events += _bullets(add, lines, box, style, bf, bc, min_pt)
        if has_table:
            t = ss["table"]
            rows = [r for r in [t.get("headers", [])] + t.get("rows", []) if r]
            if rows:
                th = min(0.42 * len(rows), max(0.8, H / EMU - 2.6)) * EMU
                top = (H - 0.75 * EMU - th) if lines else 1.55 * EMU
                box = (0.6 * EMU, top, W - 1.2 * EMU, min(th, H - top - 0.8 * EMU))
                shapes.append(_table_frame(sid, box, rows, style)); sid += 1
                events.append(f"native table {len(rows)}x{max(len(r) for r in rows)}")
        if has_img:
            top = 1.55 * EMU if not lines else H * 0.52
            box = (W * 0.18, top, W * 0.64, max(0.6 * EMU, H - top - 0.95 * EMU))
            shapes.append(_pic(sid, box, image_rid,
                               os.path.basename(ss.get("image", "image"))))
            sid += 1; events.append("image fitted (native pic)")
        if ss.get("caption"):
            add("Caption", (0.6 * EMU, H - 0.92 * EMU, W - 1.2 * EMU, 0.32 * EMU),
                [_para(ss["caption"], bf, 11, bc, align="ctr")])
    if idx > 1:
        if style.get("footer"):
            add("Footer", (0.4 * EMU, H - 0.42 * EMU, W - 1.7 * EMU, 0.3 * EMU),
                [_para(style["footer"], bf, 10, bc)], "ftr", 11)
        if style.get("page_numbers", True):
            add("PageNumber", (W - 1.15 * EMU, H - 0.42 * EMU, 0.75 * EMU, 0.3 * EMU),
                [_para(f"{idx} / {total}", bf, 10, bc, align="r")], "sldNum", 12)
    xml = (XML_DECL + f'<p:sld {NSDECL}><p:cSld><p:spTree>'
           '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
           '<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/>'
           '<a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>'
           + "".join(shapes) + '</p:spTree></p:cSld>'
           '<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>')
    return xml, events

# ---------------- minimal scratch template (no/broken template fallback) ----------------
def _theme_xml(style):
    accent = (style.get("accent_color") or "2E75B6").lstrip("#").upper()
    title_c = (style.get("title_color") or "1F3864").lstrip("#").upper()
    tf = xesc(style.get("title_font") or "Microsoft YaHei")
    bf = xesc(style.get("body_font") or "Microsoft YaHei")
    def font(name):
        return (f'<a:latin typeface="{name}"/><a:ea typeface="{name}"/>'
                f'<a:cs typeface="{name}"/>')
    fill = ('<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>')
    ln = ('<a:ln w="9525"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln>')
    eff = '<a:effectStyle><a:effectLst/></a:effectStyle>'
    return (XML_DECL + f'<a:theme {NSDECL} name="Academic"><a:themeElements>'
            '<a:clrScheme name="Academic">'
            f'<a:dk1><a:srgbClr val="262626"/></a:dk1><a:lt1><a:srgbClr val="FFFFFF"/></a:lt1>'
            f'<a:dk2><a:srgbClr val="{title_c}"/></a:dk2><a:lt2><a:srgbClr val="F2F2F2"/></a:lt2>'
            f'<a:accent1><a:srgbClr val="{accent}"/></a:accent1>'
            '<a:accent2><a:srgbClr val="ED7D31"/></a:accent2>'
            '<a:accent3><a:srgbClr val="A5A5A5"/></a:accent3>'
            '<a:accent4><a:srgbClr val="FFC000"/></a:accent4>'
            '<a:accent5><a:srgbClr val="5B9BD5"/></a:accent5>'
            '<a:accent6><a:srgbClr val="70AD47"/></a:accent6>'
            '<a:hlink><a:srgbClr val="0563C1"/></a:hlink>'
            '<a:folHlink><a:srgbClr val="954F72"/></a:folHlink></a:clrScheme>'
            f'<a:fontScheme name="Academic"><a:majorFont>{font(tf)}</a:majorFont>'
            f'<a:minorFont>{font(bf)}</a:minorFont></a:fontScheme>'
            f'<a:fmtScheme name="Academic"><a:fillStyleLst>{fill * 3}</a:fillStyleLst>'
            f'<a:lnStyleLst>{ln * 3}</a:lnStyleLst>'
            f'<a:effectStyleLst>{eff * 3}</a:effectStyleLst>'
            f'<a:bgFillStyleLst>{fill * 3}</a:bgFillStyleLst></a:fmtScheme>'
            '</a:themeElements></a:theme>')

def _rels_xml(pairs):
    items = "".join(f'<Relationship Id="{rid}" Type="{typ}" Target="{xesc(tgt)}"/>'
                    for rid, typ, tgt in pairs)
    return XML_DECL + f'<Relationships xmlns="{REL_NS}">{items}</Relationships>'

RT = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/"
def scratch_parts(style, size_emu):
    """Minimal valid pptx package (master+1 layout+theme), zero slides."""
    W, H = size_emu
    master = (XML_DECL + f'<p:sldMaster {NSDECL}><p:cSld><p:spTree>'
              '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
              '<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/>'
              '<a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>'
              '</p:spTree></p:cSld>'
              '<p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" '
              'accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" '
              'accent6="accent6" hlink="hlink" folHlink="folHlink"/>'
              '<p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rId1"/></p:sldLayoutIdLst>'
              '<p:txStyles><p:titleStyle><a:lvl1pPr><a:defRPr sz="2800" b="1"/></a:lvl1pPr></p:titleStyle>'
              '<p:bodyStyle><a:lvl1pPr><a:defRPr sz="1800"/></a:lvl1pPr></p:bodyStyle>'
              '<p:otherStyle><a:lvl1pPr><a:defRPr sz="1200"/></a:lvl1pPr></p:otherStyle></p:txStyles>'
              '</p:sldMaster>')
    layout = (XML_DECL + f'<p:sldLayout {NSDECL} type="obj"><p:cSld name="Title and Content">'
              '<p:spTree>'
              '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
              '<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/>'
              '<a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>'
              + _shape(2, "Title", (0.55 * EMU, 0.32 * EMU, W - 1.1 * EMU, 0.95 * EMU),
                       [_para("", None, 28, None)], "title")
              + _shape(3, "Content", (0.65 * EMU, 1.45 * EMU, W - 1.3 * EMU, H - 2.2 * EMU),
                       [_para("", None, 18, None)], "body", 1)
              + '</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sldLayout>')
    pres = (XML_DECL + f'<p:presentation {NSDECL}>'
            '<p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst>'
            '<p:sldIdLst></p:sldIdLst>'
            f'<p:sldSz cx="{W}" cy="{H}"/><p:notesSz cx="6858000" cy="9144000"/>'
            '</p:presentation>')
    ct = (XML_DECL + '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
          '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
          '<Default Extension="xml" ContentType="application/xml"/>'
          '<Default Extension="png" ContentType="image/png"/>'
          '<Default Extension="jpg" ContentType="image/jpeg"/>'
          '<Default Extension="jpeg" ContentType="image/jpeg"/>'
          '<Default Extension="gif" ContentType="image/gif"/>'
          '<Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>'
          '<Override PartName="/ppt/slideMasters/slideMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"/>'
          '<Override PartName="/ppt/slideLayouts/slideLayout1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>'
          '<Override PartName="/ppt/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>'
          '</Types>')
    return {
        "[Content_Types].xml": ct.encode(),
        "_rels/.rels": _rels_xml([("rId1", RT + "officeDocument",
                                   "ppt/presentation.xml")]).encode(),
        "ppt/presentation.xml": pres.encode(),
        "ppt/_rels/presentation.xml.rels": _rels_xml([
            ("rId1", RT + "slideMaster", "slideMasters/slideMaster1.xml"),
            ("rId2", RT + "theme", "theme/theme1.xml")]).encode(),
        "ppt/slideMasters/slideMaster1.xml": master.encode(),
        "ppt/slideMasters/_rels/slideMaster1.xml.rels": _rels_xml([
            ("rId1", RT + "slideLayout", "../slideLayouts/slideLayout1.xml"),
            ("rId2", RT + "theme", "../theme/theme1.xml")]).encode(),
        "ppt/slideLayouts/slideLayout1.xml": layout.encode(),
        "ppt/slideLayouts/_rels/slideLayout1.xml.rels": _rels_xml([
            ("rId1", RT + "slideMaster", "../slideMasters/slideMaster1.xml")]).encode(),
        "ppt/theme/theme1.xml": _theme_xml(style).encode(),
    }

# ---------------- build on a template package (clone masters/layouts/theme) ----------------
def _layout_map(parts):
    """layout part -> set of placeholder types it offers."""
    out = {}
    for name in sorted(parts):
        if re.fullmatch(r"ppt/slideLayouts/slideLayout\d+\.xml", name):
            try:
                root = ET.fromstring(parts[name])
                phs = {ph.get("type", "body") for ph in root.iter(q(P, "ph"))}
                out[name] = (root.get("type", ""), phs)
            except ET.ParseError:
                out[name] = ("", set())
    return out

def _pick_layout(layouts, key):
    if isinstance(key, int):
        names = sorted(layouts)
        return names[min(key, len(names) - 1)] if names else None
    want = {"title": ({"ctrTitle", "subTitle"}, {"title"}),
            "title_content": ({"title", "body"}, {"title", "obj"}),
            "section": ({"title"}, set()),
            "two_content": ({"title", "body"}, set()),
            "title_only": ({"title"}, set()),
            "blank": (set(), set())}.get(key, ({"title", "body"}, set()))
    best, best_score = None, -1
    for name, (ltype, phs) in layouts.items():
        score = 2 * len(want[0] & phs) + len(want[1] & phs)
        if key == "two_content":
            score += 3 if list(phs).count("body") else 0
        if key == "section" and ltype == "secHead":
            score += 4
        if key == "title_only" and "body" not in phs and "obj" not in phs:
            score += 2
        if key == "blank" and not phs:
            score += 4
        if score > best_score:
            best, best_score = name, score
    return best

def build_on_parts(parts, spec, log):
    """Replace slides in a pptx package dict with spec slides. Returns parts."""
    from _common import slide_size as _ss
    style = spec.get("style", {})
    slides_spec = spec.get("slides", []) or [{"layout": "title", "title": "学术汇报"}]
    # slide size from presentation.xml (regex: never reserialize whole doc)
    pres = parts["ppt/presentation.xml"].decode("utf-8", "replace")
    m = re.search(r'<p:sldSz[^>]*cx="(\d+)"[^>]*cy="(\d+)"', pres)
    size = (int(m.group(1)), int(m.group(2))) if m else (12192000, 6858000)
    layouts = _layout_map(parts)
    if not layouts:
        raise ValueError("template has no slide layouts")
    # drop old slides/notesSlides (keep masters/layouts/theme/media/notesMaster)
    drop = [n for n in parts if re.match(
        r"ppt/(slides|notesSlides)/", n)]
    for n in drop:
        del parts[n]
    has_notes_master = any(re.fullmatch(r"ppt/notesMasters/notesMaster\d+\.xml", n)
                           for n in parts)
    notes_master = next((n for n in parts if re.fullmatch(
        r"ppt/notesMasters/notesMaster\d+\.xml", n)), None)
    # presentation rels: remove slide rels, allocate fresh rIds
    rels_root = ET.fromstring(parts["ppt/_rels/presentation.xml.rels"])
    for rel in list(rels_root):
        if rel.get("Type", "").endswith("/slide"):
            rels_root.remove(rel)
    used = {int(re.search(r"\d+", r.get("Id")).group())
            for r in rels_root if re.search(r"\d+", r.get("Id", ""))}
    next_rid = (max(used) + 1) if used else 1
    # content types: drop slide/notes overrides, ensure image defaults
    ct_root = ET.fromstring(parts["[Content_Types].xml"])
    CT = "http://schemas.openxmlformats.org/package/2006/content-types"
    for el in list(ct_root):
        pn = el.get("PartName", "")
        if re.match(r"/ppt/(slides|notesSlides)/", pn):
            ct_root.remove(el)
    have_ext = {el.get("Extension", "").lower() for el in ct_root
                if el.tag.endswith("Default")}
    for ext, ctype in (("png", "image/png"), ("jpg", "image/jpeg"),
                       ("jpeg", "image/jpeg"), ("gif", "image/gif")):
        if ext not in have_ext:
            el = ET.SubElement(ct_root, q(CT, "Default"))
            el.set("Extension", ext); el.set("ContentType", ctype)
    media_n = 0
    existing_media = {os.path.basename(n) for n in parts
                      if n.startswith("ppt/media/")}
    sld_ids = []
    total = len(slides_spec)
    for idx, ss in enumerate(slides_spec, 1):
        layout_part = _pick_layout(layouts, ss.get("layout", "title_content"))
        slide_rels = [("rId1", RT + "slideLayout",
                       "../slideLayouts/" + os.path.basename(layout_part))]
        image_rid = None
        if ss.get("image") and os.path.exists(ss["image"]):
            ext = os.path.splitext(ss["image"])[1].lower().lstrip(".") or "png"
            if ext in ("png", "jpg", "jpeg", "gif", "bmp"):
                while True:
                    media_n += 1
                    mname = f"image{media_n}.{ext}"
                    if mname not in existing_media:
                        break
                existing_media.add(mname)
                parts[f"ppt/media/{mname}"] = open(ss["image"], "rb").read()
                image_rid = f"rId{len(slide_rels) + 1}"
                slide_rels.append((image_rid, RT + "image", f"../media/{mname}"))
            else:
                log["limits"].append(f"slide {idx}: unsupported image type .{ext}, skipped")
        elif ss.get("image"):
            log["limits"].append(f"slide {idx}: image not found {ss['image']}")
        xml, events = slide_xml(ss, style, size, idx, total, image_rid)
        parts[f"ppt/slides/slide{idx}.xml"] = xml.encode()
        if ss.get("notes") and has_notes_master:
            nxml = (XML_DECL + f'<p:notes {NSDECL}><p:cSld><p:spTree>'
                    '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
                    '<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/>'
                    '<a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>'
                    + _shape(2, "Notes", (0.6 * EMU, 3.5 * EMU, 6 * EMU, 3 * EMU),
                             [_para(ss["notes"], style.get("body_font"), 12,
                                    style.get("body_color"))], "body", 1)
                    + '</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:notes>')
            parts[f"ppt/notesSlides/notesSlide{idx}.xml"] = nxml.encode()
            parts[f"ppt/notesSlides/_rels/notesSlide{idx}.xml.rels"] = _rels_xml([
                ("rId1", RT + "slide", f"../slides/slide{idx}.xml"),
                ("rId2", RT + "notesMaster",
                 "../notesMasters/" + os.path.basename(notes_master))]).encode()
            slide_rels.append((f"rId{len(slide_rels) + 1}", RT + "notesSlide",
                               f"../notesSlides/notesSlide{idx}.xml"))
            ov = ET.SubElement(ct_root, q(CT, "Override"))
            ov.set("PartName", f"/ppt/notesSlides/notesSlide{idx}.xml")
            ov.set("ContentType", "application/vnd.openxmlformats-officedocument."
                                  "presentationml.notesSlide+xml")
            events.append("speaker notes added")
        elif ss.get("notes"):
            log["limits"].append(f"slide {idx}: template has no notes master; "
                                 "notes kept in adaptation report only")
        parts[f"ppt/slides/_rels/slide{idx}.xml.rels"] = \
            _rels_xml(slide_rels).encode()
        ov = ET.SubElement(ct_root, q(CT, "Override"))
        ov.set("PartName", f"/ppt/slides/slide{idx}.xml")
        ov.set("ContentType", "application/vnd.openxmlformats-officedocument."
                              "presentationml.slide+xml")
        rid = f"rId{next_rid}"; next_rid += 1
        rel = ET.SubElement(rels_root, q(REL_NS, "Relationship"))
        rel.set("Id", rid); rel.set("Type", RT + "slide")
        rel.set("Target", f"slides/slide{idx}.xml")
        sld_ids.append(f'<p:sldId id="{255 + idx}" r:id="{rid}"/>')
        log["slides"].append({"slide": idx, "layout": ss.get("layout"),
                              "layout_part": layout_part, "events": events})
    parts["ppt/_rels/presentation.xml.rels"] = \
        (XML_DECL + ET.tostring(rels_root, encoding="unicode")).encode()
    # OPC parsers reject prefixed [Content_Types].xml: force default ns
    ct_xml = ET.tostring(ct_root, encoding="unicode")
    ct_xml = ct_xml.replace("ns0:", "").replace(
        'xmlns:ns0="http://schemas.openxmlformats.org/package/2006/content-types"',
        'xmlns="http://schemas.openxmlformats.org/package/2006/content-types"')
    parts["[Content_Types].xml"] = (XML_DECL + ct_xml).encode()
    new_lst = "<p:sldIdLst>" + "".join(sld_ids) + "</p:sldIdLst>"
    if re.search(r"<p:sldIdLst>.*?</p:sldIdLst>", pres, re.S):
        pres = re.sub(r"<p:sldIdLst>.*?</p:sldIdLst>", new_lst, pres, flags=re.S)
    elif "<p:sldIdLst/>" in pres:
        pres = pres.replace("<p:sldIdLst/>", new_lst)
    else:
        pres = pres.replace("</p:sldMasterIdLst>", "</p:sldMasterIdLst>" + new_lst)
    parts["ppt/presentation.xml"] = pres.encode()
    if "docProps/app.xml" in parts:
        app = parts["docProps/app.xml"].decode("utf-8", "replace")
        app = re.sub(r"<Slides>\d+</Slides>", f"<Slides>{total}</Slides>", app)
        parts["docProps/app.xml"] = app.encode()
    log["slide_size_in"] = [round(size[0] / EMU, 3), round(size[1] / EMU, 3)]
    return parts

def write_pptx(parts, out):
    os.makedirs(os.path.dirname(os.path.abspath(out)), exist_ok=True)
    tmp = out + ".tmp"
    with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zf:
        # [Content_Types].xml first (convention some readers expect)
        names = sorted(parts, key=lambda n: (n != "[Content_Types].xml", n))
        for n in names:
            zf.writestr(n, parts[n])
    os.replace(tmp, out)
    return out

def read_parts(path):
    with zipfile.ZipFile(path) as zf:
        bad = zf.testzip()
        if bad:
            raise ValueError(f"corrupt member in pptx: {bad}")
        return {n: zf.read(n) for n in zf.namelist() if not n.endswith("/")}

def build(template, spec, out):
    log = {"mode": "build", "engine": "stdlib_ooxml", "slides": [], "limits": []}
    if template and os.path.exists(template):
        parts = read_parts(template)   # raises on bad zip -> caller degrades
        if "ppt/presentation.xml" not in parts:
            raise ValueError("template missing ppt/presentation.xml")
        log["template"] = os.path.basename(template)
    else:
        style = spec.get("style", {})
        size = (12192000, 6858000) if style.get("aspect") != "4:3" else (9144000, 6858000)
        parts = scratch_parts(style, size)
        log["template"] = None
        log["limits"].append("no usable template; built on built-in minimal "
                             "academic master (stdlib), style from spec/task")
    build_on_parts(parts, spec, log)
    write_pptx(parts, out)
    log["output"] = out
    dump_json(log, out + ".adapt.json")
    return log

# ---------------- restyle existing deck (stdlib) + auto-fix clean ----------------
def _set_run_style(r_el, font, color):
    rpr = r_el.find(q(A, "rPr"))
    if rpr is None:
        rpr = ET.Element(q(A, "rPr")); r_el.insert(0, rpr)
    if color:
        for old in rpr.findall(q(A, "solidFill")):
            rpr.remove(old)
        fill = ET.SubElement(rpr, q(A, "solidFill"))
        clr = ET.SubElement(fill, q(A, "srgbClr"))
        clr.set("val", color.lstrip("#").upper())
    if font:
        for tag in ("latin", "ea", "cs"):
            el = rpr.find(q(A, tag))
            if el is None:
                el = ET.SubElement(rpr, q(A, tag))
            el.set("typeface", font)

def _slide_texts(root):
    from _common import iter_shapes, placeholder_type, shape_text
    title, body = "", []
    for kind, sp in iter_shapes(root):
        text = shape_text(sp).strip()
        if not text:
            continue
        ph = placeholder_type(sp)
        if ph in ("title", "ctrTitle") and not title:
            title = text
        elif ph not in ("ftr", "sldNum", "dt"):
            body.append(text)
    return title, body

def extract_deck_spec(deck_path):
    """Existing deck -> spec slides (for rebuilding onto a template)."""
    slides = []
    with zipfile.ZipFile(deck_path) as zf:
        for i, name in enumerate(slide_parts(zf), 1):
            root = ET.fromstring(zf.read(name))
            title, body = _slide_texts(root)
            bullets = []
            for b in body:
                bullets += [ln.strip() for ln in b.split("\n") if ln.strip()]
            if i == 1 and (not bullets or (title and len(bullets) <= 2 and
                    all(len(b) <= 60 for b in bullets))):
                # opening slide: short body lines are the subtitle
                # (author/affiliation/date), not content bullets
                slides.append({"layout": "title",
                               "title": title or "学术汇报",
                               "subtitle": "  ".join(bullets)})
            else:
                slides.append({"layout": "title_content",
                               "title": title or f"第 {i} 页", "bullets": bullets})
    return slides

def restyle(deck, spec, out):
    style = spec.get("style", {})
    parts = read_parts(deck)
    log = {"mode": "restyle", "engine": "stdlib_ooxml", "slides": [], "limits": []}
    pres = parts["ppt/presentation.xml"].decode("utf-8", "replace")
    m = re.search(r'<p:sldSz[^>]*cx="(\d+)"[^>]*cy="(\d+)"', pres)
    W, H = (int(m.group(1)), int(m.group(2))) if m else (12192000, 6858000)
    names = sorted((n for n in parts
                    if re.fullmatch(r"ppt/slides/slide\d+\.xml", n)),
                   key=lambda n: int(re.search(r"\d+", n).group()))
    total = len(names)
    for idx, name in enumerate(names, 1):
        root = ET.fromstring(parts[name])
        changed, removed = 0, 0
        sp_tree = root.find(f".//{q(P, 'spTree')}")
        for sp in list(root.iter(q(P, "sp"))):
            from _common import placeholder_type, shape_text
            text = shape_text(sp)
            ph = placeholder_type(sp)
            if ph and ph not in ("dt", "ftr", "sldNum") and (
                    not text.strip() or placeholder_residue(text)):
                if sp_tree is not None and sp in list(sp_tree):
                    sp_tree.remove(sp); removed += 1
                continue
            is_title = ph in ("title", "ctrTitle")
            for r_el in sp.iter(q(A, "r")):
                _set_run_style(r_el,
                               style.get("title_font") if is_title
                               else style.get("body_font") or style.get("font"),
                               style.get("title_color") if is_title
                               else style.get("body_color"))
                changed += 1
        # footer + page numbers (skip title slide)
        if idx > 1 and sp_tree is not None:
            ids = [int(e.get("id")) for e in root.iter(q(P, "cNvPr"))
                   if (e.get("id") or "").isdigit()]
            sid = (max(ids) + 1) if ids else 100
            frag = ""
            if style.get("footer"):
                frag += _shape(sid, "Footer", (0.4 * EMU, H - 0.42 * EMU,
                               W - 1.7 * EMU, 0.3 * EMU),
                               [_para(style["footer"], style.get("body_font"),
                                      10, style.get("body_color"))], "ftr", 11)
                sid += 1
            if style.get("page_numbers", True):
                frag += _shape(sid, "PageNumber", (W - 1.15 * EMU, H - 0.42 * EMU,
                               0.75 * EMU, 0.3 * EMU),
                               [_para(f"{idx} / {total}", style.get("body_font"),
                                      10, style.get("body_color"), align="r")],
                               "sldNum", 12)
            if frag:
                wrapper = ET.fromstring(
                    f'<p:spTree {NSDECL}>{frag}</p:spTree>')
                for child in wrapper:
                    sp_tree.append(child)
        parts[name] = (XML_DECL + ET.tostring(root, encoding="unicode")).encode()
        log["slides"].append({"slide": idx, "runs_restyled": changed,
                              "removed_empty_or_residue": removed})
    write_pptx(parts, out)
    log["output"] = out
    dump_json(log, out + ".adapt.json")
    return log

def clean_deck(path):
    """Auto-fix: remove empty placeholders / residue shapes in place."""
    parts = read_parts(path)
    fixed = 0
    for name in [n for n in parts if re.fullmatch(r"ppt/slides/slide\d+\.xml", n)]:
        root = ET.fromstring(parts[name])
        sp_tree = root.find(f".//{q(P, 'spTree')}")
        if sp_tree is None:
            continue
        from _common import placeholder_type, shape_text
        for sp in list(sp_tree):
            if not sp.tag.endswith("}sp"):
                continue
            text, ph = shape_text(sp), placeholder_type(sp)
            if ph and ph not in ("dt", "ftr", "sldNum") and (
                    not text.strip() or placeholder_residue(text)):
                sp_tree.remove(sp); fixed += 1
        parts[name] = (XML_DECL + ET.tostring(root, encoding="unicode")).encode()
    if fixed:
        write_pptx(parts, path)
    return fixed

# ---------------- content extraction (task.md / materials) ----------------
def _strip_md(text):
    text = re.sub(r"!\[[^\]]*\]\([^)]*\)", "", text)
    text = re.sub(r"\[([^\]]*)\]\([^)]*\)", r"\1", text)
    text = re.sub(r"(\*\*|__|\*|_|`)", "", text)
    return text.strip()

def _is_format_instruction(txt):
    """Format directive (统一页脚和页码格式 etc.), not slide content."""
    if re.match(r"(页脚|footer|字体|字号|页码|版式|模板|比例|尺寸)\s*[:：]",
                txt, re.I):
        return True
    return (len(txt) <= 40
            and re.match(r"(请|统一|规范|调整|设置|添加|保留|沿用|确保|保持|"
                         r"页脚|页眉|页码|每页|全稿|全文|所有页|各页)", txt)
            and re.search(r"(页脚|页眉|页码)", txt)
            and re.search(r"(统一|一致|居中|添加|保留|沿用|不要|无需)", txt))

def parse_markdown(text, source="task.md"):
    """Markdown -> (title, subtitle, slides, images, constraints)."""
    title, subtitle, slides, images = "", "", [], []
    cur = None
    lines = text.splitlines()
    i = 0
    in_fence = False
    while i < len(lines):
        raw = lines[i].rstrip()
        i += 1
        if raw.strip().startswith("```"):
            in_fence = not in_fence; continue
        if in_fence:
            continue
        for img in re.finditer(r"!\[([^\]]*)\]\(([^)]+)\)", raw):
            images.append({"alt": img.group(1), "path": img.group(2).strip()})
        h = re.match(r"^(#{1,4})\s+(.*)$", raw)
        if h:
            level, head = len(h.group(1)), _strip_md(h.group(2))
            if level == 1 and not title:
                title = head; continue
            if level <= 2:
                cur = {"layout": "title_content", "title": head, "bullets": []}
                slides.append(cur); continue
            if cur is not None:
                cur["bullets"].append(head); continue
            cur = {"layout": "title_content", "title": head, "bullets": []}
            slides.append(cur); continue
        if raw.strip().startswith("|") and i < len(lines) and \
                re.match(r"^\s*\|?[\s:|-]+\|?\s*$", lines[i]):
            rows = [[_strip_md(c) for c in raw.strip().strip("|").split("|")]]
            i += 1
            while i < len(lines) and lines[i].strip().startswith("|"):
                rows.append([_strip_md(c) for c in
                             lines[i].strip().strip("|").split("|")])
                i += 1
            tbl_slide = {"layout": "title_only",
                         "title": (cur or {}).get("title", "数据表"),
                         "table": {"headers": rows[0], "rows": rows[1:]}}
            if cur is not None and not cur["bullets"]:
                slides[slides.index(cur)] = tbl_slide; cur = tbl_slide
            else:
                slides.append(tbl_slide); cur = tbl_slide
            continue
        item = re.match(r"^(\s*)(?:[-*+]|\d+[.)、])\s+(.*)$", raw)
        if item:
            txt = _strip_md(item.group(2))
            if txt and _is_format_instruction(txt):
                continue
            if txt:
                if cur is None:
                    cur = {"layout": "title_content", "title": title or "内容要点",
                           "bullets": []}
                    slides.append(cur)
                indent = "  " if len(item.group(1)) >= 2 else ""
                cur.setdefault("bullets", []).append(indent + txt)
            continue
        txt = _strip_md(raw)
        if not txt or txt.startswith(("http://", "https://")):
            continue
        if _is_format_instruction(txt):
            continue  # format constraint, not slide content
        if cur is None and title and not subtitle and len(txt) < 120:
            subtitle = txt; continue
        if cur is not None:
            for sent in re.split(r"(?<=[。；;])\s*", txt):
                if sent.strip():
                    cur.setdefault("bullets", []).append(sent.strip())
    slides = [s for s in slides
              if s.get("bullets") or s.get("table") or s.get("title")]
    return title, subtitle, _drop_instruction_slides(slides), images

def _drop_instruction_slides(slides):
    """Instruction sections （任务要求/输入文件/输出要求/评分标准…) are
    directives to the agent, not presentation content: the pipeline used
    to turn them into slides, padding the deck with instruction pages.
    Drop them ONLY when real content slides remain in the same set — if
    everything extracted sits under such headings, keep it rather than
    delivering an empty deck. Applied per file in parse_markdown and
    again on the merged task+materials set in assemble_spec (task.md is
    often instructions-only while the content lives in materials)."""
    real = [s for s in slides
            if not _INSTRUCTION_HEADING.match(s.get("title", ""))]
    if real and any(s.get("bullets") or s.get("table") for s in real):
        return real
    return slides

_INSTRUCTION_HEADING = re.compile(
    r"^[\s\d一二三四五六七八九十、.．)）】\]]*"
    r"(任务要求|任务说明|任务描述|输入文件|输入说明|输出要求|输出格式|输出契约|"
    r"交付要求|交付约束|交付物|评分标准|评分规则|评测标准|评价标准|"
    r"格式要求|模板要求|版式要求|使用说明|操作说明|验收标准|完成标准)"
    r"[\s:：】\]]*([（(].*[)）])?$")

def parse_constraints(text):
    """Academic format constraints mentioned in task text."""
    c = {}
    # Footer text ONLY on explicit assignment (colon / set-verb / quoted
    # literal). A generic mention (统一页脚和页码格式 / 页脚格式与模板一致)
    # is a formatting instruction, not footer text: the old optional-colon
    # regex captured 和页码格式 and printed it on every content slide.
    # Prefer missing a footer (template default / agent review fills it)
    # over printing instruction fragments deck-wide.
    _generic = (r"(统一|一致|相同|同模板|与模板|按模板|沿用|保留|模板|格式|"
                r"页码|页眉|字体|字号|版式|每页|底部|下方|右下|左下|居中|"
                r"无|不要|无需|不设|留空|为空|请|需要|要求|应|须|必须|保持|"
                r"确保|none\b|n/a|null)")
    _label = r"(?:页脚|footer)(?:文字|内容|文本|文案|\s*text)?(?:\*\*)?\s*"
    footer = None
    for m in re.finditer(_label + r"(?:[:：=]|设为|设置为|写为|改为|显示为|"
                         r"为|是)?\s*[「『“\"'【]([^」』”\"'】\n]{1,60})"
                         r"[」』”\"'】]", text, re.I):
        cand = m.group(1).strip()
        if re.search(r"(不要|不写|别写|无需|禁止)\s*$",
                     text[max(0, m.start() - 8):m.start()]):
            continue
        if cand and not re.match(_generic, cand, re.I):
            footer = cand; break
    if footer is None:
        for m in re.finditer(_label + r"(?:[:：=]|设为|设置为|写为|改为|"
                             r"显示为|为|是)\s*([^\n。；;，,]{2,60})",
                             text, re.I):
            cand = m.group(1).strip().strip("「」『』“”\"'【】* ")
            if re.match(_generic, cand, re.I) or re.search(
                    r"(格式统一|统一格式|页码格式|与模板一致)", cand):
                continue
            footer = cand; break
    if footer:
        c["footer"] = footer
    for font in ("Microsoft YaHei", "微软雅黑", "SimSun", "宋体", "SimHei", "黑体",
                 "KaiTi", "楷体", "FangSong", "仿宋", "Arial", "Calibri",
                 "Times New Roman", "Source Han Sans", "思源黑体", "Noto Sans"):
        if font in text:
            c["font"] = {"微软雅黑": "Microsoft YaHei", "宋体": "SimSun",
                         "黑体": "SimHei", "楷体": "KaiTi", "仿宋": "FangSong",
                         "思源黑体": "Source Han Sans"}.get(font, font)
            break
    if re.search(r"4\s*[:：]\s*3", text):
        c["aspect"] = "4:3"
    elif re.search(r"16\s*[:：]\s*9", text):
        c["aspect"] = "16:9"
    if re.search(r"(不要|无需|不加|no)\s*(页码|page number)", text, re.I):
        c["page_numbers"] = False
    m = re.search(r"(\d+)\s*页左右|约\s*(\d+)\s*页|(\d+)\s*slides?", text, re.I)
    if m:
        c["target_slides"] = int(next(g for g in m.groups() if g))
    return c

def read_text_tolerant(path):
    raw = open(path, "rb").read()
    for enc in ("utf-8-sig", "utf-8", "gbk", "latin-1"):
        try:
            return raw.decode(enc)
        except UnicodeDecodeError:
            continue
    return raw.decode("utf-8", "replace")

def extract_docx(path):
    with zipfile.ZipFile(path) as zf:
        root = ET.fromstring(zf.read("word/document.xml"))
    W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
    paras = []
    for p in root.iter(q(W, "p")):
        text = "".join(t.text or "" for t in p.iter(q(W, "t"))).strip()
        if text:
            paras.append(text)
    return paras

def split_long_slides(slides, max_bullets=8):
    out = []
    for s in slides:
        bullets = s.get("bullets") or []
        if len(bullets) <= max_bullets:
            out.append(s); continue
        for k in range(0, len(bullets), max_bullets):
            chunk = dict(s)
            chunk["bullets"] = bullets[k:k + max_bullets]
            if k:
                chunk["title"] = s.get("title", "") + "（续）"
            out.append(chunk)
    return out

# ---------------- discovery + pipeline ----------------
def discover(inp):
    found = {"case": None, "task": None, "pptx": [], "materials": [],
             "images": [], "spec": None, "all": []}
    if inp and os.path.isfile(inp):
        inp = os.path.dirname(inp)
    if not inp or not os.path.isdir(inp):
        return found
    for root, dirs, files in os.walk(inp):
        dirs[:] = [d for d in dirs if not d.startswith(".")]
        for f in sorted(files):
            path = os.path.join(root, f)
            low = f.lower()
            found["all"].append(path)
            if low == "case.json" and not found["case"]:
                found["case"] = path
            elif low in ("task.md", "task.txt", "任务.md") and not found["task"]:
                found["task"] = path
            elif low.endswith(".pptx"):
                found["pptx"].append(path)
            elif low in ("spec.json", "slides.json"):
                found["spec"] = path
            elif low.endswith((".png", ".jpg", ".jpeg", ".gif", ".bmp")):
                if not re.search(r"logo|icon|favicon", low):
                    found["images"].append(path)
            elif low.endswith((".md", ".txt", ".docx", ".csv", ".tsv")):
                if low not in ("readme.md", "submission.md", "skill.md"):
                    found["materials"].append(path)
    return found

def classify_pptx(paths, task_text):
    """Return (template, deck) by name hints + task references."""
    if not paths:
        return None, None
    def score(p, hints):
        name = os.path.basename(p).lower()
        s = sum(3 for h in hints if h in name)
        if os.path.basename(p) in task_text:
            s += 2
        return s
    tpl_hints = ("template", "模板", "master", "母版", "theme", "样式")
    deck_hints = ("deck", "content", "内容", "汇报", "原稿", "draft", "slides",
                  "presentation", "报告")
    if len(paths) == 1:
        p = paths[0]
        if score(p, deck_hints) > score(p, tpl_hints) and \
                re.search(r"改版|统一格式|restyle|已有|现有|原稿", task_text):
            return None, p
        return p, None
    template = max(paths, key=lambda p: score(p, tpl_hints) - score(p, deck_hints))
    rest = [p for p in paths if p != template]
    deck = max(rest, key=lambda p: score(p, deck_hints)) if rest else None
    return template, deck

def default_style(inspect_info, constraints):
    fonts = (inspect_info or {}).get("theme_fonts") or {}
    colors = (inspect_info or {}).get("theme_colors") or {}
    def hexok(v, fallback):
        return v if v and re.fullmatch(r"[0-9A-Fa-f]{6}", str(v)) else fallback
    font = constraints.get("font")
    return {
        "title_font": font or fonts.get("major") or "Microsoft YaHei",
        "body_font": font or fonts.get("minor") or "Microsoft YaHei",
        "title_color": hexok(colors.get("dk2"), "1F3864"),
        "body_color": hexok(colors.get("dk1"), "262626"),
        "accent_color": hexok(colors.get("accent1"), "2E75B6"),
        "title_size": 28, "body_size": 18, "min_size": 10, "table_size": 12,
        "footer": constraints.get("footer", ""),
        "page_numbers": constraints.get("page_numbers", True),
        "aspect": constraints.get("aspect", "16:9"),
    }

def assemble_spec(found, task_text, inspect_info, limits, spec_override=None):
    constraints = parse_constraints(task_text)
    style = default_style(inspect_info, constraints)
    if spec_override:
        spec = json.load(open(spec_override, encoding="utf-8"))
        merged = dict(style); merged.update(spec.get("style", {}))
        spec["style"] = merged
        return spec, "spec_override"
    title, subtitle, slides, md_images = parse_markdown(task_text)
    # task.md with no real content slide is instructions-only: its H1 is
    # the task name, not the talk title — adopt the materials' title.
    task_has_content = any(
        not _INSTRUCTION_HEADING.match(s.get("title", ""))
        and (s.get("bullets") or s.get("table")) for s in slides)
    # materials: md/txt/docx/csv append content slides
    for mat in found["materials"]:
        try:
            low = mat.lower()
            if low.endswith((".md", ".txt")):
                t2, sub2, s2, _ = parse_markdown(read_text_tolerant(mat))
                if not task_has_content and t2 and t2 != title:
                    title, subtitle = t2, sub2 or subtitle
                    task_has_content = True
                if s2:
                    slides += s2
                elif t2:
                    slides.append({"layout": "title_content", "title": t2,
                                   "bullets": []})
            elif low.endswith(".docx"):
                paras = extract_docx(mat)
                if paras:
                    if not title:
                        title = paras[0]; paras = paras[1:]
                    for k in range(0, len(paras), 6):
                        slides.append({"layout": "title_content",
                                       "title": os.path.splitext(
                                           os.path.basename(mat))[0],
                                       "bullets": paras[k:k + 6]})
            elif low.endswith((".csv", ".tsv")):
                text = read_text_tolerant(mat)
                delim = "\t" if low.endswith(".tsv") else ","
                rows = [r for r in csv.reader(io.StringIO(text),
                                              delimiter=delim) if any(r)]
                if rows:
                    slides.append({"layout": "title_only",
                                   "title": os.path.splitext(
                                       os.path.basename(mat))[0],
                                   "table": {"headers": rows[0],
                                             "rows": rows[1:13]}})
                    if len(rows) > 13:
                        limits.append(f"{os.path.basename(mat)}: table truncated "
                                      f"to 12 of {len(rows) - 1} rows for readability")
        except Exception as e:
            limits.append(f"material unreadable, skipped: "
                          f"{os.path.basename(mat)} ({type(e).__name__}: {e})")
    # attach images: md refs first, then loose input images as figure slides
    base_dirs = [os.path.dirname(found["task"])] if found["task"] else []
    attached = 0
    for img in md_images:
        cand = [os.path.join(d, img["path"]) for d in base_dirs] + \
               [p for p in found["images"]
                if os.path.basename(p) == os.path.basename(img["path"])]
        path = next((c for c in cand if os.path.exists(c)), None)
        if path:
            slides.append({"layout": "title_only",
                           "title": img["alt"] or "图",
                           "image": path, "caption": img["alt"]})
            attached += 1
    loose = [p for p in found["images"]
             if not any(s.get("image") == p for s in slides)]
    if loose and re.search(r"图片|插图|配图|figure|image", task_text, re.I):
        for p in loose[:4]:
            slides.append({"layout": "title_only",
                           "title": os.path.splitext(os.path.basename(p))[0],
                           "image": p})
            attached += 1
    slides = _drop_instruction_slides(slides)
    slides = split_long_slides(slides)
    if not title:
        title = "学术汇报"
        limits.append("no title found in task/materials; generic title used")
    deck_slides = [{"layout": "title", "title": title, "subtitle": subtitle}]
    deck_slides += [s for s in slides if s.get("title") != title or
                    s.get("bullets") or s.get("table")]
    if len(deck_slides) == 1:
        deck_slides.append({"layout": "title_content", "title": "内容要点",
                            "bullets": ["（任务材料未提供可抽取的正文内容，"
                                        "请在 spec.json 中补充后重跑）"]})
        limits.append("no extractable body content in task/materials")
    if len(deck_slides) > 40:
        limits.append(f"slide count capped at 40 (had {len(deck_slides)})")
        deck_slides = deck_slides[:40]
    return {"style": style, "slides": deck_slides}, "extracted"

def base_result(case_id, status, summary, limits):
    return {"case_id": case_id or "unknown", "status": status,
            "pptx": "deck.pptx", "files": ["result.json"],
            "summary": summary, "method": "inspect->adapt(stdlib OOXML)->audit"
            "->validate one-command pipeline",
            "style_applied": {}, "adaptation": [], "audit": {},
            "evidence": [], "limits": list(limits), "warnings": [],
            "slide_count": 0, "engine": "stdlib_ooxml", "template": None,
            "sources": [], "uncertainty": "none"}

def write_result(out_dir, result, fields):
    fill_contract(result, fields)
    atomic_dump_json(result, os.path.join(out_dir, "result.json"))
    return result

def emergency(out_dir, case_id, fields, error):
    os.makedirs(out_dir, exist_ok=True)
    r = base_result(case_id, "partial",
                    "Pipeline could not complete adaptation; this contract-"
                    "complete result records the exact error. No content "
                    "was fabricated.", [str(error)])
    r["uncertainty"] = str(error)
    return write_result(out_dir, r, fields)

def run_pipeline(inp, out_dir, spec_override=None):
    os.makedirs(out_dir, exist_ok=True)
    found = discover(inp)
    case, case_err = read_case_tolerant(found["case"])
    case_id = case.get("case_id") or "unknown"
    fields = contract_field_names(case)
    limits, warnings = [], []
    if case_err:
        limits.append(case_err)
    # placeholder FIRST: a crash/timeout after this still leaves a
    # contract-complete result.json on disk.
    write_result(out_dir, base_result(
        case_id, "partial",
        "Pipeline started; if this placeholder remains, the run was "
        "interrupted before completion.",
        limits + ["interrupted before completion (placeholder)"]), fields)
    task_text = ""
    if found["task"]:
        try:
            task_text = read_text_tolerant(found["task"])
        except Exception as e:
            limits.append(f"task.md unreadable: {e}")
    else:
        limits.append("task.md not found under input")
    if not found["all"]:
        limits.append(f"input empty or missing: {inp}")
    template, deck = classify_pptx(found["pptx"], task_text)
    spec_path = spec_override or found["spec"]
    # inspect template (or deck) for theme style
    inspect_info = None
    inspect_src = template or deck
    if inspect_src:
        try:
            from inspect_template import inspect as _inspect
            inspect_info = _inspect(inspect_src)
            dump_json(inspect_info, os.path.join(out_dir, "inspect.json"))
        except Exception as e:
            limits.append(f"template inspect failed ({os.path.basename(inspect_src)}"
                          f": {type(e).__name__}: {e}); template may be corrupt")
            inspect_info = None
    spec, spec_src = assemble_spec(found, task_text, inspect_info, limits,
                                   spec_path)
    mode = "build"
    if deck and template and not spec_path:
        # true adaptation: deck content rebuilt onto template master
        try:
            deck_slides = extract_deck_spec(deck)
            if len(deck_slides) >= 2:
                spec["slides"] = split_long_slides(deck_slides)
                spec_src = "deck_content_onto_template"
        except Exception as e:
            limits.append(f"deck content extraction failed: {e}")
    elif deck and not template and not spec_path and \
            not found["materials"]:
        mode = "restyle"
    if mode == "restyle" or spec_src == "deck_content_onto_template":
        # content comes from the deck itself; assemble_spec's "no title /
        # no body in task" limits are false here and forced partial
        limits = [x for x in limits if not x.startswith(
            ("no title found", "no extractable body"))]
    dump_json(spec, os.path.join(out_dir, "spec_used.json"))
    out_pptx = os.path.join(out_dir, "deck.pptx")
    log = None
    try:
        if mode == "restyle":
            log = restyle(deck, spec, out_pptx)
        else:
            log = build(template, spec, out_pptx)
    except Exception as e:
        # bad template/deck: retry on built-in master, never give up empty
        limits.append(f"primary build failed ({type(e).__name__}: {e}); "
                      "retried on built-in minimal master")
        log = build(None, spec, out_pptx)
        mode = "build_fallback_master"
    limits += log.get("limits", [])
    # audit + auto-fix loop (max 2 rounds)
    from audit_pptx import audit as _audit
    audit_r, rounds = None, 0
    for rounds in range(1, 4):
        try:
            audit_r = _audit(out_pptx, spec)
        except Exception as e:
            audit_r = {"errors": [f"audit failed: {e}"], "warnings": [],
                       "status": "errors", "slides": 0, "fonts_seen": {}}
            break
        if not audit_r["errors"] or rounds == 3:
            break
        fixed = 0
        try:
            fixed = clean_deck(out_pptx)
        except Exception:
            pass
        overflow = any("overflow" in e for e in audit_r["errors"])
        if overflow and mode != "restyle":
            spec["style"]["body_size"] = max(12, spec["style"].get("body_size", 18) - 3)
            spec["style"]["title_size"] = max(20, spec["style"].get("title_size", 28) - 3)
            try:
                log = build(template if mode == "build" else None, spec, out_pptx)
            except Exception:
                log = build(None, spec, out_pptx)
            fixed += 1
        if not fixed:
            break
    dump_json(audit_r, os.path.join(out_dir, "audit.json"))
    warnings += audit_r.get("warnings", [])
    if audit_r.get("errors"):
        limits.append("audit errors remain after auto-fix: " +
                      "; ".join(audit_r["errors"][:4]))
    # adaptation report (human-readable, same source as result.json)
    style = spec.get("style", {})
    report = ["# Adaptation report", "",
              f"- Mode: {mode} (content source: {spec_src})",
              f"- Template: {os.path.basename(template) if template else 'built-in minimal master'}",
              f"- Engine: stdlib OOXML (python-pptx not required)",
              f"- Slides: {audit_r.get('slides', len(spec.get('slides', [])))}",
              f"- Style: title {style.get('title_font')} {style.get('title_color')}, "
              f"body {style.get('body_font')} {style.get('body_color')}, "
              f"accent {style.get('accent_color')}, footer {style.get('footer')!r}, "
              f"page numbers {style.get('page_numbers')}",
              f"- Audit: errors={len(audit_r.get('errors', []))} "
              f"warnings={len(audit_r.get('warnings', []))} (rounds={rounds})",
              "", "## Per slide"]
    for s in log.get("slides", []):
        report.append(f"- slide {s.get('slide')}: {s.get('layout', '')} "
                      f"{'; '.join(s.get('events', []))}")
    if limits:
        report += ["", "## Limits"] + [f"- {x}" for x in limits]
    with open(os.path.join(out_dir, "adaptation_report.md"), "w",
              encoding="utf-8") as f:
        f.write("\n".join(report) + "\n")
    # copy validator next to output so the agent can re-check in one command
    try:
        shutil.copyfile(os.path.join(os.path.dirname(os.path.abspath(__file__)),
                                     "validate_output.py"),
                        os.path.join(out_dir, "validate_output.py"))
    except Exception:
        pass
    status = "ok" if not limits and not audit_r.get("errors") else "partial"
    result = base_result(
        case_id, status,
        f"Adapted {audit_r.get('slides', 0)}-slide editable deck on "
        f"{'the given template master/layouts/theme' if template and mode == 'build' else 'a minimal academic master'}"
        f" (mode={mode}, content={spec_src}); native text/tables, unified "
        f"fonts/colors/footer/page numbers; audit errors="
        f"{len(audit_r.get('errors', []))}, warnings={len(warnings)}.",
        limits)
    result.update({
        "pptx": "deck.pptx",
        "files": ["deck.pptx", "result.json", "adaptation_report.md",
                  "audit.json", "inspect.json", "spec_used.json",
                  "validate_output.py"],
        "style_applied": {k: style.get(k) for k in
                          ("title_font", "body_font", "title_color",
                           "body_color", "accent_color", "footer",
                           "page_numbers", "aspect")},
        "adaptation": log.get("slides", []),
        "audit": {"errors": audit_r.get("errors", []),
                  "warnings": warnings,
                  "fonts_seen": audit_r.get("fonts_seen", {}),
                  "slides": audit_r.get("slides", 0),
                  "autofix_rounds": rounds},
        "evidence": ["inspect.json", "spec_used.json", "audit.json",
                     "adaptation_report.md", "deck.pptx.adapt.json"],
        "warnings": warnings,
        "slide_count": audit_r.get("slides", 0),
        "template": os.path.basename(template) if template else None,
        "sources": [os.path.basename(p) for p in
                    ([found["task"]] if found["task"] else []) +
                    found["pptx"] + found["materials"]],
        "uncertainty": "; ".join(limits) if limits else "none",
    })
    write_result(out_dir, result, fields)
    return result

# ---------------- self-test (positive + negative, no python-pptx needed) ----------------
def _check_result(out_dir, fields, expect_status=None):
    r = json.load(open(os.path.join(out_dir, "result.json"), encoding="utf-8"))
    assert r.get("case_id"), r
    for f in fields:
        assert f in r and r[f] not in (None, ""), (f, r)
    if expect_status:
        assert r["status"] in expect_status, r["status"]
    return r

def self_test():
    # footer: generic format mentions must not become literal footer text
    for txt in ("统一页脚和页码格式", "统一页眉页脚，页码格式一致",
                "页脚格式与模板一致", "统一页眉页脚", "每页加页脚",
                "页脚：统一格式", "页脚：与模板一致", "不要页脚"):
        assert "footer" not in parse_constraints(txt), (txt, parse_constraints(txt))
    assert parse_constraints(
        "统一页脚和页码格式，页脚：北京化工大学")["footer"] == "北京化工大学"
    assert parse_constraints(
        "页脚文字为「催化课题组」")["footer"] == "催化课题组"
    assert parse_constraints("footer: BUCT Lab")["footer"] == "BUCT Lab"
    _t, _s, _slides, _i = parse_markdown(
        "# 标题\n## 结论\n- 结论一\n- 统一页脚和页码格式\n统一页眉页脚\n")
    assert _slides[0]["bullets"] == ["结论一"], _slides
    print("PASS footer: generic mention rejected, literal footer kept")
    # instruction sections are directives, not slides (guard: keep if all)
    _t, _s, _slides, _i = parse_markdown(
        "# 汇报\n## 任务要求\n- 套用模板\n## 输入文件\n- template.pptx\n"
        "## 输出要求\n- deck.pptx\n## 研究背景\n- 背景要点\n## 结论\n- 结论一\n")
    assert [s["title"] for s in _slides] == ["研究背景", "结论"], _slides
    _t, _s, _slides, _i = parse_markdown(
        "# 汇报\n## 任务要求\n- 唯一内容要点\n")
    assert _slides and _slides[0]["bullets"] == ["唯一内容要点"], _slides
    print("PASS extraction: instruction sections dropped, content kept")
    fields = ["case_id", "status", "summary", "pptx", "slide_count",
              "style_applied", "audit", "limits", "files", "custom_field_xyz"]
    case = {"case_id": "selftest-1",
            "output_contract": {"fields": fields}}
    with tempfile.TemporaryDirectory() as d:
        # synthetic template with distinctive theme (stdlib-built)
        tpl_spec = {"style": {"title_font": "SimHei", "body_font": "SimSun",
                              "title_color": "7A1F1F", "accent_color": "7A1F1F",
                              "footer": "模板页脚", "page_numbers": True},
                    "slides": [{"layout": "title", "title": "模板样本页",
                                "subtitle": "sample"}]}
        tpl = os.path.join(d, "学院模板.pptx")
        build(None, tpl_spec, tpl)
        task = ("# 催化剂性能研究\n作者 · 北京化工大学\n\n"
                "## 研究背景\n- 背景要点一\n- 背景要点二\n  - 子要点\n\n"
                "## 实验结果\n| 指标 | 对照组 | 实验组 |\n|---|---|---|\n"
                "| 产率 % | 71.2 | 84.6 |\n\n"
                "## 结论\n- 结论一：性能显著提升。\n页脚：北京化工大学 · 学术汇报\n")
        # 1) positive: template + task.md -> ok, audit clean, contract full
        inp, out = os.path.join(d, "in1"), os.path.join(d, "out1")
        os.makedirs(inp)
        shutil.copyfile(tpl, os.path.join(inp, "学院模板.pptx"))
        open(os.path.join(inp, "task.md"), "w", encoding="utf-8").write(task)
        dump_json(case, os.path.join(inp, "case.json"))
        r = run_pipeline(inp, out)
        _check_result(out, fields, ("ok",))
        assert r["slide_count"] >= 4 and not r["audit"]["errors"], r
        assert os.path.getsize(os.path.join(out, "deck.pptx")) > 1000
        print("PASS positive template+task -> ok, audit clean, contract full")
        # 2) deck + template -> content rebuilt onto template
        inp2, out2 = os.path.join(d, "in2"), os.path.join(d, "out2")
        os.makedirs(inp2)
        shutil.copyfile(tpl, os.path.join(inp2, "template.pptx"))
        deck_spec = {"style": {}, "slides": [
            {"layout": "title", "title": "旧汇报标题"},
            {"layout": "title_content", "title": "旧内容页",
             "bullets": ["旧要点 A", "旧要点 B"]}]}
        build(None, deck_spec, os.path.join(inp2, "汇报原稿.pptx"))
        open(os.path.join(inp2, "task.md"), "w", encoding="utf-8").write(
            "把汇报原稿套用到 template.pptx 模板，统一格式。")
        dump_json(case, os.path.join(inp2, "case.json"))
        r = run_pipeline(inp2, out2)
        _check_result(out2, fields)
        from audit_pptx import audit as _audit
        assert _audit(os.path.join(out2, "deck.pptx"))["slides"] == 2
        # paragraph boundaries survive extraction (no glued bullets)
        _ds = extract_deck_spec(os.path.join(inp2, "汇报原稿.pptx"))
        assert _ds[0]["layout"] == "title", _ds
        assert _ds[1]["bullets"] == ["旧要点 A", "旧要点 B"], _ds
        print("PASS deck+template -> rebuilt onto template")
        # 3) restyle single deck
        inp3, out3 = os.path.join(d, "in3"), os.path.join(d, "out3")
        os.makedirs(inp3)
        shutil.copyfile(os.path.join(inp2, "汇报原稿.pptx"),
                        os.path.join(inp3, "汇报原稿.pptx"))
        open(os.path.join(inp3, "task.md"), "w", encoding="utf-8").write(
            "统一现有汇报的格式：字体微软雅黑，加页码。")
        dump_json(case, os.path.join(inp3, "case.json"))
        r = run_pipeline(inp3, out3)
        _check_result(out3, fields)
        print("PASS restyle single deck")
        # 4) negatives: bad pptx / missing template / bad case / empty input
        for name, setup in [
            ("bad pptx", lambda i: (open(os.path.join(i, "模板.pptx"), "wb").write(b"not a zip"),
                                    open(os.path.join(i, "task.md"), "w").write(task),
                                    dump_json(case, os.path.join(i, "case.json")))),
            ("missing template", lambda i: (open(os.path.join(i, "task.md"), "w").write(task),
                                            dump_json(case, os.path.join(i, "case.json")))),
            ("bad case.json", lambda i: (open(os.path.join(i, "case.json"), "w").write(
                '{"case_id": "salvaged-9", broken'),
                open(os.path.join(i, "task.md"), "w").write(task))),
            ("empty input", lambda i: None),
        ]:
            inpN, outN = os.path.join(d, "in_" + name), os.path.join(d, "out_" + name)
            os.makedirs(inpN); setup(inpN)
            r = run_pipeline(inpN, outN)   # must not raise
            rr = _check_result(outN, fields if name != "bad case.json"
                               and name != "empty input" else [])
            assert rr["status"] in ("partial", "failed"), (name, rr)
            assert rr["limits"], (name, rr)
            if name == "bad case.json":
                assert rr["case_id"] == "salvaged-9", rr
            if name in ("bad pptx", "missing template"):
                assert os.path.exists(os.path.join(outN, "deck.pptx")), name
            print(f"PASS negative: {name} -> {rr['status']} with limits, "
                  "result.json contract-complete")
        # 5) long title / many bullets split+shrink, image slide
        spec = {"style": {"footer": "页脚", "page_numbers": True}, "slides": [
            {"layout": "title", "title": "超长标题" * 15, "subtitle": "副标题"},
            {"layout": "title_content", "title": "多要点",
             "bullets": [f"要点 {i}：" + "内容" * 20 for i in range(8)]}]}
        out5 = os.path.join(d, "long.pptx")
        build(tpl, spec, out5)
        from audit_pptx import audit as _audit
        ar = _audit(out5, spec)
        assert not ar["errors"], ar["errors"]
        print("PASS long title/many bullets: shrink-to-fit, audit clean")
    print("self-test OK (pipeline positive/deck+template/restyle + "
          "4 negatives + overflow; python-pptx not used)")
    return 0

def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("mode", nargs="?", choices=["run", "build", "restyle"])
    ap.add_argument("--input", default="/input")
    ap.add_argument("--output", default="/app/output")
    ap.add_argument("--template"); ap.add_argument("--deck")
    ap.add_argument("--spec"); ap.add_argument("--out")
    ap.add_argument("--self-test", action="store_true")
    a = ap.parse_args()
    if a.self_test:
        return self_test()
    if a.mode in ("build", "restyle"):
        spec = json.load(open(a.spec, encoding="utf-8")) if a.spec else {}
        try:
            log = build(a.template, spec, a.out) if a.mode == "build" \
                else restyle(a.deck, spec, a.out)
        except Exception as e:
            if a.mode == "build":
                log = build(None, spec, a.out)
                log["limits"].append(f"template build failed ({e}); "
                                     "built-in master used")
            else:
                print(json.dumps({"error": str(e)}, ensure_ascii=False))
                return 1
        print(json.dumps(log, ensure_ascii=False, indent=2))
        return 0
    # run (default): never crash without result.json
    case_id, fields = "unknown", []
    try:
        found = discover(a.input)
        case, _ = read_case_tolerant(found["case"])
        case_id = case.get("case_id") or "unknown"
        fields = contract_field_names(case)
        result = run_pipeline(a.input, a.output, a.spec)
    except Exception as e:
        try:
            result = emergency(a.output, case_id, fields,
                               f"{type(e).__name__}: {e}")
        except Exception as e2:
            print(f"FATAL: cannot write result.json: {e2}", file=sys.stderr)
            return 1
    print(json.dumps({"case_id": result.get("case_id"),
                      "status": result.get("status"),
                      "pptx": result.get("pptx"),
                      "slide_count": result.get("slide_count"),
                      "limits": result.get("limits", [])},
                     ensure_ascii=False, indent=2))
    return 0

if __name__ == "__main__":
    raise SystemExit(main())
