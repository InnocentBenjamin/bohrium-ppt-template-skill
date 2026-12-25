"""Shared helpers: OOXML (pptx) stdlib parsing, spec loading, JSON IO."""
import json, os, re, sys, zipfile
import xml.etree.ElementTree as ET

NS = {
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
}
EMU_PER_INCH = 914400
PLACEHOLDER_PATTERNS = [
    r"lorem ipsum", r"click to (add|edit)", r"点击(此处)?(添加|编辑|输入)",
    r"\bxxx+\b", r"\bTODO\b", r"\bTBD\b", r"待补充", r"占位", r"\[.*?(title|text|标题|内容).*?\]",
    r"your (title|text|name) here", r"在此输入",
]

def load_json(path):
    with open(path, encoding="utf-8") as f:
        return json.load(f)

def dump_json(obj, path):
    os.makedirs(os.path.dirname(os.path.abspath(path)), exist_ok=True)
    with open(path, "w", encoding="utf-8") as f:
        json.dump(obj, f, ensure_ascii=False, indent=2)
    return path

def slide_parts(zf):
    names = [n for n in zf.namelist()
             if re.fullmatch(r"ppt/slides/slide\d+\.xml", n)]
    return sorted(names, key=lambda n: int(re.search(r"(\d+)", n).group(1)))

def parse_xml(zf, name):
    return ET.fromstring(zf.read(name))

def shape_text(sp):
    return "".join(t.text or "" for t in sp.iter(f"{{{NS['a']}}}t"))

def iter_shapes(root):
    """Yield (kind, element) for sp/pic/graphicFrame on a slide."""
    for tag, kind in (("sp", "shape"), ("pic", "picture"), ("graphicFrame", "frame")):
        for el in root.iter(f"{{{NS['p']}}}{tag}"):
            yield kind, el

def placeholder_type(sp):
    ph = sp.find(f".//{{{NS['p']}}}ph")
    return ph.get("type", "body") if ph is not None else None

def shape_box(sp):
    off = sp.find(f".//{{{NS['a']}}}off")
    ext = sp.find(f".//{{{NS['a']}}}ext")
    if off is None or ext is None:
        return None
    return (int(off.get("x", 0)), int(off.get("y", 0)),
            int(ext.get("cx", 0)), int(ext.get("cy", 0)))

def run_fonts_sizes(root):
    """All (font_name, size_pt) from runs + endParaRPr defaults."""
    out = []
    for r in root.iter(f"{{{NS['a']}}}r"):
        rpr = r.find(f"{{{NS['a']}}}rPr")
        name, size = None, None
        if rpr is not None:
            latin = rpr.find(f"{{{NS['a']}}}latin")
            ea = rpr.find(f"{{{NS['a']}}}ea")
            name = (latin.get("typeface") if latin is not None else None) or \
                   (ea.get("typeface") if ea is not None else None)
            if rpr.get("sz"):
                size = int(rpr.get("sz")) / 100.0
        text = "".join(t.text or "" for t in r.iter(f"{{{NS['a']}}}t"))
        if text.strip():
            out.append((name, size, text))
    return out

def theme_fonts_colors(zf):
    fonts, colors = {}, {}
    for name in zf.namelist():
        if re.fullmatch(r"ppt/theme/theme\d+\.xml", name):
            root = parse_xml(zf, name)
            for tag, key in (("majorFont", "major"), ("minorFont", "minor")):
                el = root.find(f".//{{{NS['a']}}}{tag}/{{{NS['a']}}}latin")
                ea = root.find(f".//{{{NS['a']}}}{tag}/{{{NS['a']}}}ea")
                fonts[key] = (el.get("typeface") if el is not None else None) or \
                             (ea.get("typeface") if ea is not None else None)
            scheme = root.find(f".//{{{NS['a']}}}clrScheme")
            if scheme is not None:
                for child in scheme:
                    srgb = child.find(f"{{{NS['a']}}}srgbClr")
                    sysc = child.find(f"{{{NS['a']}}}sysClr")
                    val = (srgb.get("val") if srgb is not None else
                           sysc.get("lastClr") if sysc is not None else None)
                    colors[child.tag.split("}")[1]] = val
            break
    return fonts, colors

def slide_size(zf):
    root = parse_xml(zf, "ppt/presentation.xml")
    sz = root.find(f".//{{{NS['p']}}}sldSz")
    if sz is None:
        return None
    return int(sz.get("cx")), int(sz.get("cy"))

def est_text_overflow(text, box, font_pt):
    """Heuristic: est. lines needed vs lines that fit. Returns ratio >1 = overflow."""
    if not box or not text.strip():
        return 0.0
    _, _, cx, cy = box
    w_in, h_in = cx / EMU_PER_INCH, cy / EMU_PER_INCH
    if w_in <= 0 or h_in <= 0:
        return 0.0
    pt = font_pt or 18.0
    char_w = pt * 0.0075  # inches per avg char (CJK wider, handled below)
    lines = 0
    for para in text.split("\n"):
        width = sum(2.0 if ord(c) > 0x2E7F else 1.0 for c in para) * char_w
        lines += max(1, -(-int(width * 100) // max(1, int(w_in * 92))))  # 8% inset
    line_h = pt * 1.25 / 72.0
    fit = max(1.0, h_in / line_h)
    return lines / fit

def placeholder_residue(text):
    low = text.lower()
    return [p for p in PLACEHOLDER_PATTERNS if re.search(p, low)]

def fail(msg):
    print(f"ERROR: {msg}", file=sys.stderr)
    return 1
