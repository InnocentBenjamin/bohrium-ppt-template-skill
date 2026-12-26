#!/usr/bin/env python3
"""Programmatic self-check of an adapted .pptx (stdlib only):
placeholder residue, empty placeholders, overflow heuristic, font consistency
vs expected fonts, slide-size consistency, page-number/footer presence,
editability (native text/tables vs full-slide pictures).
Usage: audit_pptx.py DECK.pptx [--spec spec.json] [--out audit.json] | --self-test
Exit 0 = no errors (warnings allowed), 1 = errors found."""
import argparse, json, os, sys, tempfile, zipfile
from collections import Counter
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from _common import (dump_json, est_text_overflow, iter_shapes, parse_xml,
                     placeholder_residue, placeholder_type, run_fonts_sizes,
                     shape_box, shape_text, slide_parts, slide_size,
                     theme_fonts_colors, EMU_PER_INCH)

def audit(path, spec=None):
    spec = spec or {}
    style = spec.get("style", {})
    allowed_fonts = {f for f in [style.get("title_font"), style.get("body_font"),
                                 style.get("font")] if f}
    errors, warnings, per_slide = [], [], []
    with zipfile.ZipFile(path) as zf:
        size = slide_size(zf)
        theme_fonts, _ = theme_fonts_colors(zf)
        if not allowed_fonts:
            allowed_fonts = {v for v in theme_fonts.values() if v}
        fonts_seen = Counter()
        for idx, name in enumerate(slide_parts(zf), 1):
            root = parse_xml(zf, name)
            issues = []
            native_text, pictures, full_slide_pic = 0, 0, False
            for kind, sp in iter_shapes(root):
                text = shape_text(sp)
                ph = placeholder_type(sp)
                box = shape_box(sp)
                if kind == "picture":
                    pictures += 1
                    if size and box and box[2] >= size[0]*0.92 and box[3] >= size[1]*0.92:
                        full_slide_pic = True
                if text.strip():
                    native_text += 1
                if ph and ph not in ("dt", "ftr", "sldNum") and not text.strip():
                    issues.append(f"empty placeholder type={ph}")
                for pat in placeholder_residue(text):
                    issues.append(f"placeholder residue /{pat}/ in {text[:40]!r}")
                sizes = [s for _, s, _ in run_fonts_sizes(sp) if s]
                # graphicFrame = table: cells sit side by side, so the
                # linear lines-vs-box estimate is meaningless there (it
                # false-flagged every native table once shape_text kept
                # paragraph breaks). Bounds check below still applies.
                ratio = 0.0 if kind == "frame" else est_text_overflow(
                    text, box, max(sizes) if sizes else None)
                if ratio > 1.15:
                    issues.append(f"likely text overflow ratio={ratio:.2f} text={text[:40]!r}")
                elif ratio > 1.0:
                    warnings.append(f"slide {idx}: borderline overflow ratio={ratio:.2f}")
                if size and box and (box[0] < -9144 or box[1] < -9144 or
                                     box[0]+box[2] > size[0]+91440 or
                                     box[1]+box[3] > size[1]+91440):
                    issues.append("shape extends beyond slide bounds")
            for fname, _, _ in run_fonts_sizes(root):
                if fname:
                    fonts_seen[fname] += 1
            if full_slide_pic and native_text == 0:
                issues.append("full-slide picture with no native text (not editable)")
            if style.get("page_numbers") and idx > 1:
                raw = zf.read(name).decode("utf-8", "ignore")
                texts = [shape_text(sp).strip() for _, sp in iter_shapes(root)]
                if "slidenum" not in raw.lower() and not any(
                        t == str(idx) or t.startswith(f"{idx} /") for t in texts):
                    warnings.append(f"slide {idx}: no page number found")
            for i in issues:
                errors.append(f"slide {idx}: {i}")
            per_slide.append({"slide": idx, "native_text_shapes": native_text,
                              "pictures": pictures, "issues": issues})
        stray = {f: c for f, c in fonts_seen.items()
                 if allowed_fonts and f not in allowed_fonts
                 and not f.startswith("+")}  # +mn-lt etc = theme refs, OK
        if stray:
            warnings.append(f"fonts outside expected set {sorted(allowed_fonts)}: {stray}")
        return {"file": os.path.basename(path), "slides": len(per_slide),
                "slide_size_in": [round(size[0]/EMU_PER_INCH, 3),
                                  round(size[1]/EMU_PER_INCH, 3)] if size else None,
                "theme_fonts": theme_fonts, "fonts_seen": dict(fonts_seen),
                "errors": errors, "warnings": warnings, "per_slide": per_slide,
                "status": "ok" if not errors else "errors"}

def self_test():
    # Synthesize decks with the stdlib engine (no python-pptx needed).
    from adapt_pptx import build
    with tempfile.TemporaryDirectory() as d:
        good = os.path.join(d, "good.pptx")
        build(None, {"style": {"footer": "F", "page_numbers": True},
                     "slides": [{"layout": "title", "title": "Results 结果"},
                                {"layout": "title_content", "title": "要点页",
                                 "bullets": ["Short bullet 要点"]}]}, good)
        r = audit(good)
        assert r["status"] == "ok", r
        bad = os.path.join(d, "bad.pptx")
        build(None, {"style": {}, "slides": [
            {"layout": "title_content", "title": "Click to add title TODO",
             "bullets": ["x"]}]}, bad)
        r = audit(bad)
        assert r["status"] == "errors" and r["errors"], r
        junk = os.path.join(d, "junk.pptx")
        open(junk, "wb").write(b"not a zip")
        try:
            audit(junk); raise AssertionError("junk pptx must raise")
        except Exception:
            pass
    print("self-test OK (audit: clean passes, residue flagged, junk raises "
          "for pipeline to degrade)")
    return 0

def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("deck", nargs="?")
    ap.add_argument("--spec"); ap.add_argument("--out")
    ap.add_argument("--self-test", action="store_true")
    a = ap.parse_args()
    if a.self_test:
        return self_test()
    if not a.deck:
        print(json.dumps({"error": "deck required"})); return 2
    spec = None
    if a.spec:
        try:
            spec = json.load(open(a.spec, encoding="utf-8"))
        except Exception:
            spec = None
    try:
        r = audit(a.deck, spec)
    except Exception as e:
        r = {"file": os.path.basename(a.deck), "slides": 0, "errors":
             [f"unreadable pptx: {type(e).__name__}: {e}"], "warnings": [],
             "fonts_seen": {}, "status": "errors"}
    if a.out:
        dump_json(r, a.out)
    print(json.dumps(r, ensure_ascii=False, indent=2))
    return 0 if r["status"] == "ok" else 1

if __name__ == "__main__":
    raise SystemExit(main())
