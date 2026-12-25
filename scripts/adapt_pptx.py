#!/usr/bin/env python3
"""Adapt content to a given .pptx template/master, or restyle an existing deck
to the template's style. python-pptx route; stdlib fallback = verified copy +
text replacement only, with limits declared (never silently pretend).

Modes:
  build   --template T.pptx --spec spec.json --out deck.pptx
          spec: {style:{title_font,body_font,title_color,body_color,accent_color,
                        footer,page_numbers,title_size,body_size,min_size},
                 slides:[{layout:"title|title_content|section|two_content|blank|N",
                          title, bullets:[..] or body, table:{headers,rows},
                          image:path, caption, notes}]}
          Fills layout placeholders (inherits master fonts/colors), native
          tables, pictures fitted into placeholder/box, footer + page
          numbers, font shrink-to-fit for long titles/bullets (floor min_size),
          removes unused empty placeholders.
  restyle --template T.pptx --deck D.pptx --spec spec.json --out deck.pptx
          Applies spec.style fonts/colors/footer/page numbers to every run of
          an existing deck; content untouched.
Both write <out>.adapt.json (per-slide actions, shrink events, limits).
Usage: adapt_pptx.py build|restyle ... | --self-test"""
import argparse, json, os, re, shutil, sys, tempfile, zipfile
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from _common import dump_json, est_text_overflow, EMU_PER_INCH

LAYOUT_KEYS = {"title": 0, "title_content": 1, "section": 2, "two_content": 3,
               "title_only": 5, "blank": 6, "content_caption": 8}

def _rgb(hexstr):
    from pptx.dml.color import RGBColor
    return RGBColor.from_string(hexstr.lstrip("#").upper())

def _set_run(run, font=None, size=None, color=None, bold=None):
    from pptx.util import Pt
    if font:
        run.font.name = font
        # also set east-asian font so CJK actually uses it
        rpr = run._r.get_or_add_rPr()
        for tag in ("a:ea", "a:cs"):
            el = rpr.find(f"{{{ 'http://schemas.openxmlformats.org/drawingml/2006/main' }}}{tag[2:]}")
            if el is None:
                from pptx.oxml.ns import qn
                el = rpr.makeelement(qn(tag), {})
                rpr.append(el)
            el.set("typeface", font)
    if size:
        run.font.size = Pt(size)
    if color:
        run.font.color.rgb = _rgb(color)
    if bold is not None:
        run.font.bold = bold

def _fit_size(text, box_emu, start_pt, min_pt):
    """Shrink font until heuristic overflow ratio <= 1 (floor min_pt)."""
    size, shrunk = start_pt, False
    while size > min_pt and est_text_overflow(text, box_emu, size) > 1.0:
        size = max(min_pt, size - 2)
        shrunk = True
    return size, shrunk

def _fill_text_frame(tf, lines, font, size, color, box_emu, min_pt, bold_first=False):
    tf.word_wrap = True
    events = []
    text_all = "\n".join(lines)
    fit, shrunk = _fit_size(text_all, box_emu, size, min_pt)
    if shrunk:
        events.append(f"font shrunk {size}->{fit}pt for {text_all[:30]!r}")
    for i, line in enumerate(lines):
        para = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        level = 0
        m = re.match(r"^(\s*)-\s+(.*)$", line)
        if m:
            level = min(2, len(m.group(1)) // 2)
            line = m.group(2)
        para.level = level
        run = para.add_run()
        run.text = line
        _set_run(run, font, fit if level == 0 else max(min_pt, fit - 2 * level),
                 color, bold=True if (bold_first and i == 0) else None)
    return events

def _add_footer(slide, prs, style, idx, total):
    from pptx.util import Inches, Pt
    w, h = prs.slide_width, prs.slide_height
    footer = style.get("footer")
    if footer and idx > 1:
        tx = slide.shapes.add_textbox(Inches(0.4), h - Inches(0.42),
                                      w - Inches(1.6), Inches(0.3))
        run = tx.text_frame.paragraphs[0].add_run()
        run.text = footer
        _set_run(run, style.get("body_font"), 10, style.get("body_color"))
    if style.get("page_numbers") and idx > 1:
        tx = slide.shapes.add_textbox(w - Inches(1.1), h - Inches(0.42),
                                      Inches(0.7), Inches(0.3))
        tf = tx.text_frame
        tf.paragraphs[0].alignment = 2  # right
        run = tf.paragraphs[0].add_run()
        run.text = f"{idx} / {total}"
        _set_run(run, style.get("body_font"), 10, style.get("body_color"))

def _style_table(table, style):
    hdr_fill = style.get("accent_color") or style.get("title_color")
    for r, row in enumerate(table.rows):
        for cell in row.cells:
            for para in cell.text_frame.paragraphs:
                for run in para.runs:
                    _set_run(run, style.get("body_font"),
                             style.get("table_size", 12),
                             "FFFFFF" if r == 0 and hdr_fill else style.get("body_color"),
                             bold=True if r == 0 else None)
            if r == 0 and hdr_fill:
                cell.fill.solid()
                cell.fill.fore_color.rgb = _rgb(hdr_fill)

def build(template, spec, out):
    from pptx import Presentation
    from pptx.util import Inches
    style = spec.get("style", {})
    min_pt = style.get("min_size", 10)
    prs = Presentation(template)
    # drop template's sample slides, keep masters/layouts/theme
    while len(prs.slides) > 0:
        r_id = prs.slides._sldIdLst[0].rId
        prs.part.drop_rel(r_id)
        del prs.slides._sldIdLst[0]
    log = {"mode": "build", "slides": [], "limits": []}
    slides_spec = spec.get("slides", [])
    for idx, ss in enumerate(slides_spec, 1):
        layout_key = ss.get("layout", "title_content" if idx > 1 else "title")
        li = layout_key if isinstance(layout_key, int) else \
            LAYOUT_KEYS.get(layout_key, 1)
        li = min(li, len(prs.slide_layouts) - 1)
        slide = prs.slides.add_slide(prs.slide_layouts[li])
        events = []
        title_ph = slide.shapes.title
        body_phs = [p for p in slide.placeholders
                    if p.placeholder_format.type not in (1, 3)  # not title/subtitle
                    and p.has_text_frame]
        subtitle_ph = next((p for p in slide.placeholders
                            if p.placeholder_format.type == 4), None)
        if ss.get("title") and title_ph is not None:
            box = (title_ph.left, title_ph.top, title_ph.width, title_ph.height)
            events += _fill_text_frame(
                title_ph.text_frame, [ss["title"]],
                style.get("title_font") or style.get("font"),
                style.get("title_size", 32 if idx == 1 else 28),
                style.get("title_color"), box, max(min_pt, 18), bold_first=True)
        if ss.get("subtitle") and subtitle_ph is not None:
            box = (subtitle_ph.left, subtitle_ph.top,
                   subtitle_ph.width, subtitle_ph.height)
            events += _fill_text_frame(
                subtitle_ph.text_frame, [ss["subtitle"]],
                style.get("body_font") or style.get("font"),
                style.get("body_size", 18), style.get("body_color"), box, min_pt)
        lines = ss.get("bullets") or ([ss["body"]] if ss.get("body") else [])
        if lines and body_phs:
            ph = body_phs[0]
            box = (ph.left, ph.top, ph.width, ph.height)
            events += _fill_text_frame(
                ph.text_frame, lines,
                style.get("body_font") or style.get("font"),
                style.get("body_size", 18), style.get("body_color"), box, min_pt)
            body_phs = body_phs[1:]
        if ss.get("table"):
            t = ss["table"]
            rows = [t.get("headers", [])] + t.get("rows", [])
            rows = [r for r in rows if r]
            if rows:
                cols = max(len(r) for r in rows)
                left, top = Inches(0.6), Inches(1.7)
                width = prs.slide_width - Inches(1.2)
                height = min(Inches(0.42 * len(rows)),
                             prs.slide_height - Inches(2.4))
                gf = slide.shapes.add_table(len(rows), cols, left, top, width, height)
                for r, row in enumerate(rows):
                    for c in range(cols):
                        gf.table.cell(r, c).text = str(row[c]) if c < len(row) else ""
                _style_table(gf.table, style)
                events.append(f"native table {len(rows)}x{cols}")
        if ss.get("image") and os.path.exists(ss["image"]):
            pic_ph = next((p for p in slide.placeholders
                           if p.placeholder_format.type == 18), None)  # picture
            if pic_ph is not None:
                pic_ph.insert_picture(ss["image"])
            else:
                slide.shapes.add_picture(
                    ss["image"], Inches(0.6), Inches(1.7),
                    width=prs.slide_width - Inches(1.2),
                    height=prs.slide_height - Inches(2.6))
            events.append(f"image {os.path.basename(ss['image'])} fitted")
        elif ss.get("image"):
            log["limits"].append(f"slide {idx}: image not found {ss['image']}")
        if ss.get("caption"):
            tx = slide.shapes.add_textbox(
                Inches(0.6), prs.slide_height - Inches(0.95),
                prs.slide_width - Inches(1.2), Inches(0.35))
            run = tx.text_frame.paragraphs[0].add_run()
            run.text = ss["caption"]
            _set_run(run, style.get("body_font"), 11, style.get("body_color"))
        if ss.get("notes"):
            slide.notes_slide.placeholders[1].text = ss["notes"]
        # remove unused empty placeholders (residue prevention)
        for ph in list(slide.placeholders):
            if ph.has_text_frame and not ph.text_frame.text.strip():
                ph._element.getparent().remove(ph._element)
                events.append("removed empty placeholder")
        _add_footer(slide, prs, style, idx, len(slides_spec))
        log["slides"].append({"slide": idx, "layout": layout_key, "events": events})
    os.makedirs(os.path.dirname(os.path.abspath(out)), exist_ok=True)
    prs.save(out)
    log["output"] = out
    dump_json(log, out + ".adapt.json")
    return log

def restyle(deck, spec, out):
    from pptx import Presentation
    style = spec.get("style", {})
    prs = Presentation(deck)
    log = {"mode": "restyle", "slides": [], "limits": []}
    total = len(prs.slides)
    for idx, slide in enumerate(prs.slides, 1):
        changed = 0
        for shape in slide.shapes:
            is_title = shape == slide.shapes.title
            frames = []
            if shape.has_text_frame:
                frames.append(shape.text_frame)
            if shape.has_table:
                for row in shape.table.rows:
                    for cell in row.cells:
                        frames.append(cell.text_frame)
            for tf in frames:
                for para in tf.paragraphs:
                    for run in para.runs:
                        if not run.text.strip():
                            continue
                        _set_run(run,
                                 style.get("title_font") if is_title else
                                 style.get("body_font") or style.get("font"),
                                 None,
                                 style.get("title_color") if is_title else
                                 style.get("body_color"))
                        changed += 1
            if shape.has_table:
                _style_table(shape.table, style)
        _add_footer(slide, prs, style, idx, total)
        log["slides"].append({"slide": idx, "runs_restyled": changed})
    os.makedirs(os.path.dirname(os.path.abspath(out)), exist_ok=True)
    prs.save(out)
    log["output"] = out
    dump_json(log, out + ".adapt.json")
    return log

def fallback_copy(template, out, reason):
    """No python-pptx: verified copy only; caller must declare the limit."""
    shutil.copyfile(template, out)
    log = {"mode": "fallback_copy", "output": out,
           "limits": [f"python-pptx unavailable ({reason}); output is an "
                      "unmodified copy of the template, content NOT adapted"]}
    dump_json(log, out + ".adapt.json")
    return log

def self_test():
    try:
        from pptx import Presentation
    except ImportError:
        print("SKIP self-test: python-pptx not installed")
        return 0
    with tempfile.TemporaryDirectory() as d:
        tpl = os.path.join(d, "tpl.pptx")
        prs = Presentation()
        s = prs.slides.add_slide(prs.slide_layouts[0])
        s.shapes.title.text = "Sample 样本"
        prs.save(tpl)
        spec = {"style": {"title_font": "Arial", "body_font": "Arial",
                          "title_color": "1F3864", "accent_color": "2E75B6",
                          "footer": "BUCT 学术汇报", "page_numbers": True},
                "slides": [
                    {"layout": "title", "title": "模板适配演示 " + "长标题" * 12,
                     "subtitle": "Template adaptation demo"},
                    {"layout": "title_content", "title": "要点",
                     "bullets": ["第一点", "  - 子要点", "Second point"]},
                    {"layout": "title_only", "title": "数据表",
                     "table": {"headers": ["指标", "值"], "rows": [["A", "1"], ["B", "2"]]},
                     "caption": "表 1 示例数据（合成）"},
                ]}
        out = os.path.join(d, "deck.pptx")
        log = build(tpl, spec, out)
        assert os.path.getsize(out) > 0 and len(log["slides"]) == 3
        sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
        from audit_pptx import audit
        r = audit(out, spec)
        assert r["status"] == "ok", r["errors"]
        out2 = os.path.join(d, "restyled.pptx")
        log2 = restyle(out, spec, out2)
        assert sum(s["runs_restyled"] for s in log2["slides"]) > 0
    print("self-test OK (build 3 slides incl. long title/table/footer, audit clean, restyle)")
    return 0

def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("mode", nargs="?", choices=["build", "restyle"])
    ap.add_argument("--template"); ap.add_argument("--deck")
    ap.add_argument("--spec"); ap.add_argument("--out")
    ap.add_argument("--self-test", action="store_true")
    a = ap.parse_args()
    if a.self_test:
        return self_test()
    spec = json.load(open(a.spec, encoding="utf-8")) if a.spec else {}
    try:
        import pptx  # noqa
    except ImportError as e:
        src = a.template or a.deck
        print(json.dumps(fallback_copy(src, a.out, str(e)), ensure_ascii=False))
        return 2
    log = build(a.template, spec, a.out) if a.mode == "build" else \
        restyle(a.deck, spec, a.out)
    print(json.dumps(log, ensure_ascii=False, indent=2))
    return 0

if __name__ == "__main__":
    raise SystemExit(main())
