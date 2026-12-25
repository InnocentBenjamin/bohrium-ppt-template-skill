#!/usr/bin/env python3
"""Inspect a .pptx template/deck with stdlib only: slide size, masters/layouts,
placeholders per layout, theme fonts/colors, footer/page-number presence.
Usage: inspect_template.py TEMPLATE.pptx [--out inspect.json] | --self-test"""
import argparse, json, os, re, sys, tempfile, zipfile
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from _common import (NS, dump_json, iter_shapes, parse_xml, placeholder_type,
                     shape_text, slide_parts, slide_size, theme_fonts_colors,
                     EMU_PER_INCH)

def inspect(path):
    with zipfile.ZipFile(path) as zf:
        names = zf.namelist()
        size = slide_size(zf)
        fonts, colors = theme_fonts_colors(zf)
        layouts = []
        for n in sorted(x for x in names if re.fullmatch(r"ppt/slideLayouts/slideLayout\d+\.xml", x)):
            root = parse_xml(zf, n)
            phs = []
            for kind, sp in iter_shapes(root):
                t = placeholder_type(sp)
                if t:
                    phs.append(t)
            layouts.append({"layout": n, "placeholders": phs})
        slides = []
        for n in slide_parts(zf):
            root = parse_xml(zf, n)
            texts = [shape_text(sp) for _, sp in iter_shapes(root)]
            slides.append({"slide": n, "shapes": len(texts),
                           "has_page_number_field": bool(re.search(r"slidenum", zf.read(n).decode("utf-8", "ignore"), re.I)),
                           "first_text": next((t for t in texts if t.strip()), "")[:80]})
        return {
            "file": os.path.basename(path),
            "slide_size_in": [round(size[0]/EMU_PER_INCH, 3), round(size[1]/EMU_PER_INCH, 3)] if size else None,
            "aspect": (f"{size[0]/size[1]:.3f}" if size else None),
            "masters": len([n for n in names if re.fullmatch(r"ppt/slideMasters/slideMaster\d+\.xml", n)]),
            "layouts": layouts, "theme_fonts": fonts, "theme_colors": colors,
            "slides": slides, "slide_count": len(slides),
        }

def self_test():
    # Synthesize a template with the stdlib engine (no python-pptx needed).
    from adapt_pptx import build
    with tempfile.TemporaryDirectory() as d:
        p = os.path.join(d, "t.pptx")
        build(None, {"style": {"title_font": "SimHei"},
                     "slides": [{"layout": "title", "title": "Hello 模板",
                                 "subtitle": "sub"}]}, p)
        r = inspect(p)
        assert r["slide_count"] == 1 and r["layouts"], r
        assert r["slides"][0]["first_text"].startswith("Hello")
        assert r["theme_fonts"].get("major") == "SimHei", r["theme_fonts"]
    print("self-test OK (inspect, stdlib-synthesized template)")
    return 0

def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("template", nargs="?")
    ap.add_argument("--out")
    ap.add_argument("--self-test", action="store_true")
    a = ap.parse_args()
    if a.self_test:
        return self_test()
    if not a.template:
        print(json.dumps({"error": "template required"})); return 2
    try:
        r = inspect(a.template)
    except Exception as e:
        print(json.dumps({"error": f"{type(e).__name__}: {e}",
                          "file": a.template}, ensure_ascii=False))
        return 2
    if a.out:
        dump_json(r, a.out)
    print(json.dumps(r, ensure_ascii=False, indent=2))
    return 0

if __name__ == "__main__":
    raise SystemExit(main())
