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
    # Paragraph boundaries are content structure: joining runs with ""
    # glued a body shape's bullets (and table cells) into one unreadable
    # string when a deck was rebuilt onto a template. Keep "\n" between
    # paragraphs so callers can split bullets/cells back apart.
    paras = ["".join(t.text or "" for t in p.iter(f"{{{NS['a']}}}t"))
             for p in sp.iter(f"{{{NS['a']}}}p")]
    if paras:
        return "\n".join(paras)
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

# ---------- contract / crash-proof delivery helpers (v2) ----------
def atomic_dump_json(obj, path):
    """Write JSON via tmp+os.replace so a killed run never leaves half a file."""
    d = os.path.dirname(os.path.abspath(path))
    os.makedirs(d, exist_ok=True)
    tmp = path + ".tmp"
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(obj, f, ensure_ascii=False, indent=2)
    os.replace(tmp, path)
    return path

def read_case_tolerant(path):
    """Parse case.json tolerantly. Returns (case_dict, error_or_None).
    On bad JSON, regex-salvage case_id so delivery can still be addressed."""
    if not path or not os.path.exists(path):
        return {}, "case.json not found"
    try:
        raw = open(path, "rb").read()
    except OSError as e:
        return {}, f"case.json unreadable: {e}"
    for enc in ("utf-8-sig", "utf-8", "gbk", "latin-1"):
        try:
            text = raw.decode(enc)
            break
        except UnicodeDecodeError:
            continue
    else:
        text = raw.decode("utf-8", "replace")
    try:
        case = json.loads(text)
        if isinstance(case, dict):
            return case, None
        return {"_raw_case": case}, "case.json root is not an object"
    except Exception as e:
        m = re.search(r'"case_id"\s*:\s*"([^"]+)"', text)
        salvaged = {"case_id": m.group(1)} if m else {}
        return salvaged, f"case.json invalid JSON ({e}); salvaged case_id={salvaged.get('case_id')}"

def contract_field_names(case):
    """Extract output_contract field names from the many shapes seen in cases."""
    fields = []
    def add(x):
        if isinstance(x, str) and x and x not in fields:
            fields.append(x)
        elif isinstance(x, dict):
            for k in ("name", "field", "key"):
                if x.get(k):
                    add(x[k]); return
            for k in x:
                add(k)
        elif isinstance(x, (list, tuple)):
            for i in x:
                add(i)
    oc = (case or {}).get("output_contract") if isinstance(case, dict) else None
    if isinstance(oc, dict):
        for key in ("fields", "required_fields", "required", "properties", "outputs"):
            if key in oc:
                add(oc[key])
        if not fields:
            add([k for k in oc if k not in ("type", "description", "format")])
    elif oc is not None:
        add(oc)
    for key in ("required_fields", "output_fields"):
        if isinstance(case, dict) and key in case:
            add(case[key])
    return fields

_PLURAL = ("files", "limits", "warnings", "evidence", "sources", "slides",
           "adaptation", "errors", "items", "results", "notes", "images",
           "tables", "changes", "checkpoints", "assumptions")
_DICTISH = ("style", "audit", "inspect", "metadata", "details", "metrics",
            "fonts", "colors", "summary_stats", "diagnostics")

def fill_contract(result, fields):
    """Guarantee every contract field exists with a sensible non-empty value.
    Known keys are already in result; unknown keys get a typed placeholder,
    never a fabricated fact."""
    for f in fields or []:
        if f in result and result[f] not in (None, ""):
            continue
        low = f.lower()
        if low == "case_id":
            result[f] = result.get("case_id") or "unknown"
        elif low in ("status", "result_status"):
            result[f] = result.get("status") or "partial"
        elif any(k in low for k in ("pptx", "deck", "output_file", "file_path")):
            result[f] = result.get("pptx") or "not_reported"
        elif any(low.endswith(k) or k in low for k in _PLURAL):
            result[f] = result.get(f) or []
        elif any(k in low for k in _DICTISH):
            result[f] = result.get(f) or {}
        elif low.startswith(("is_", "has_", "page_numbers")):
            result[f] = bool(result.get(f))
        elif any(k in low for k in ("count", "number", "total", "pages")):
            result[f] = result.get("slide_count", 0)
        elif "summary" in low or "conclusion" in low:
            result[f] = result.get("summary") or "not_reported"
        elif "method" in low:
            result[f] = result.get("method") or "not_reported"
        else:
            result[f] = "not_reported"
    return result
