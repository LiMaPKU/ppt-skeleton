"""Read slide-local DrawingML geometry and representative styles, without modifying XML.

Boxes are axis-aligned bounds in slide points. Connector points follow the stored
path direction, independent of the arrowheads. Theme references stay symbolic.
"""
from math import cos, sin, radians
from lxml import etree

_EMU = 12700
_SHAPES = {"sp", "grpSp", "cxnSp", "pic", "graphicFrame", "contentPart"}


def _tag(e):
    return etree.QName(e).localname if e is not None and isinstance(e.tag, str) else ""


def _find(e, path):
    if e is not None:
        return e.find("/".join("{*}" + n for n in path.split("/")))


def _number(e, key, default=None):
    try:
        return int(e.get(key)) if e is not None else default
    except (TypeError, ValueError):
        return default


def _true(value):
    return value in ("1", "true", "on")


def _tree(root):
    return root if _tag(root) == "spTree" else _find(root, "cSld/spTree")


def _shapes(tree):
    if tree is None:
        return
    for shape in tree:
        kind = _tag(shape)
        if kind in _SHAPES:
            yield shape
        elif kind == "AlternateContent":
            # Only one representation of a native ID is used.
            branches = [b for b in shape if _tag(b) in ("Choice", "Fallback")]
            for b in branches:
                parts = list(_shapes(b))
                if parts:
                    yield from parts
                    break


def _ph(shape):
    return _find(shape, "*/nvPr/ph")


def _role(t):
    if t in ("title", "ctrTitle"):
        return "title"
    if t in ("obj", "subTitle", "pic", "chart", "tbl", "dgm", "clipArt", "media"):
        return "body"
    return t


def _match(ph, candidates, master=False):
    """Slides inherit by placeholder index, layouts by master placeholder type."""
    if ph is None:
        return None
    kind, idx = ph.get("type", "obj"), ph.get("idx", "0")
    options = []
    for s in candidates:
        p = _ph(s)
        if p is None:
            continue
        target = p.get("type", "obj")
        same_index = idx == p.get("idx", "0")
        same_role = _role(kind) == _role(target)
        if master:
            if not same_role:
                continue
            score = (kind == target, same_index)
        else:
            if not same_index and (ph.get("idx") is not None or not same_role):
                continue
            score = (same_index, kind == target, same_role)
        options.append((score, s))
    return max(options, key=lambda x: x[0])[1] if options else None


def _properties(s):
    return _find(s, "grpSpPr" if _tag(s) == "grpSp" else "spPr")


def _transform(s):
    return _find(s, "xfrm") if _tag(s) == "graphicFrame" else _find(_properties(s), "xfrm")


def _rect(xfrm, prefix=""):
    pos = _find(xfrm, "chOff" if prefix else "off")
    ext = _find(xfrm, "chExt" if prefix else "ext")
    vals = (_number(pos, "x"), _number(pos, "y"), _number(ext, "cx"), _number(ext, "cy"))
    return None if None in vals else vals


def _identity(x, y):
    return x, y


def _position(ancestors, parent, result, is_line):
    """Apply local flips, then rotation about the centre, then ancestor transforms."""
    for source, s in ancestors:
        xf = _transform(s)
        rect = _rect(xf)
        if rect is not None:
            break
    else:
        result.update(box=None, placement="unknown")
        return parent
    x, y, w, h = rect
    cx, cy = x + w/2, y + h/2
    degrees = _number(xf, "rot", 0) / 60000
    c, sn = cos(radians(degrees)), sin(radians(degrees))
    sx, sy = (-1 if _true(xf.get(k)) else 1 for k in ("flipH", "flipV"))

    def world(u, v):
        dx, dy = (u-cx)*sx, (v-cy)*sy
        return parent(cx + c*dx - sn*dy, cy + sn*dx + c*dy)

    pts = [world(x, y), world(x+w, y), world(x+w, y+h), world(x, y+h)]
    xs, ys = zip(*pts)
    bounds = [min(xs), min(ys), max(xs)-min(xs), max(ys)-min(ys)]
    result.update(box=[round(v/_EMU, 3) for v in bounds], placement=source)
    if is_line:
        ends = (3, 1) if result["geometry"] == "lineInv" else (0, 2)
        result["points"] = [[round(v/_EMU, 3) for v in pts[i]] for i in ends]
    if degrees:
        result["rotationDeg"] = degrees
    if sx < 0:
        result["flipH"] = True
    if sy < 0:
        result["flipV"] = True
    # Map the group's child coordinate system into its unrotated rectangle.
    child = _rect(xf, "ch")
    if child is None:
        return world
    ox, oy, cw, ch = child
    kx, ky = (w/cw if cw else 1), (h/ch if ch else 1)
    return lambda u, v: world(x + (u-ox)*kx, y + (v-oy)*ky)


def _color(e):
    if e is None:
        return None
    for child in e:
        name, val = _tag(child), child.get("val")
        if name == "srgbClr" and val:
            return "#" + val.upper()
        if name == "sysClr" and child.get("lastClr"):
            return "#" + child.get("lastClr").upper()
        if name in ("schemeClr", "prstClr", "sysClr") and val:
            return name[:-3] + ":" + val


def _paint(e):
    if e is not None:
        for child in e:
            kind = _tag(child)
            if kind == "solidFill":
                return _color(child)
            if kind == "noFill":
                return "none"
            if kind in ("gradFill", "blipFill", "pattFill", "grpFill"):
                return kind


def _text_defaults(body, level):
    for key in (f"lvl{level+1}pPr", "defPPr"):
        yield _find(body, key)


def _style(shapes, master, role):
    out = {}

    def put(k, v):
        if v is not None and v != "":
            out.setdefault(k, v)

    for s in shapes:
        props = _properties(s)
        put("fill", _paint(props))
        ln = _find(props, "ln")
        put("line", _paint(ln))
        width = _number(ln, "w")
        if width is not None:
            put("linePt", round(width/_EMU, 3))
        for tag, field, key in (("prstDash", "val", "dash"), ("headEnd", "type", "headEnd"),
                                ("tailEnd", "type", "tailEnd")):
            elem = _find(ln, tag)
            if elem is not None:
                put(key, elem.get(field))
    for s in shapes:
        for tag, key in (("fillRef", "fill"), ("lnRef", "line")):
            ref = _find(s, "style/" + tag)
            if ref is not None and ref.get("idx") != "0":
                put(key, _color(ref))

    body = _find(shapes[0], "txBody")
    if body is None:
        body = _find(shapes[0], "graphic/graphicData/tbl/tr/tc/txBody")
    if body is None and _ph(shapes[0]) is None:
        return out
    paras = [] if body is None else body.findall("{*}p")
    para = next((p for p in paras if any(t.text for t in p.iterfind("*/{*}t"))),
                paras[0] if paras else None)
    run = next((r for r in para if _find(r, "t") is not None), None) if para is not None else None
    pp = _find(para, "pPr")
    level = min(8, max(0, _number(pp, "lvl", 0)))
    defaults = [pp]
    for b in [body] + [_find(s, "txBody") for s in shapes[1:]]:
        bp = _find(b, "bodyPr")
        if bp is not None:
            put("anchor", bp.get("anchor"))
            put("wrap", bp.get("wrap"))
        defaults.extend(_text_defaults(_find(b, "lstStyle"), level))
    style = {"title": "titleStyle", "body": "bodyStyle"}.get(role, "otherStyle")
    defaults.extend(_text_defaults(_find(master, "txStyles/" + style), level))
    runs = [_find(run, "rPr") if run is not None else _find(para, "endParaRPr")]
    for d in defaults:
        if d is not None:
            put("align", d.get("algn"))
            runs.append(_find(d, "defRPr"))
    for r in runs:
        if r is None:
            continue
        sz = _number(r, "sz")
        if sz and sz > 0:
            put("fontPt", sz/100)
        put("color", _paint(r))
        for field, key in (("b", "bold"), ("i", "italic")):
            if r.get(field) is not None:
                put(key, _true(r.get(field)))
        for field in ("ea", "latin", "cs"):
            font = _find(r, field)
            if font is not None:
                put("font", font.get("typeface"))
    for s in shapes:
        put("color", _color(_find(s, "style/fontRef")))
    return out


def scan_geometry(slide_root, layout_root=None, master_root=None):
    """Return {native ID: properties} for shapes on a slide, including nested groups."""
    layout = list(_shapes(_tree(layout_root)))
    master = list(_shapes(_tree(master_root)))
    result = {}

    def visit(parent, transform):
        for shape in _shapes(parent):
            nv = _find(shape, "*/cNvPr")
            ph = _ph(shape)
            ls = _match(ph, layout)
            inherited = _ph(ls) if ls is not None else ph
            ms = _match(inherited, master, master=True)
            role = _role(inherited.get("type", "obj")) if inherited is not None else None
            chain = [("slide", shape), ("layout", ls), ("master", ms)]
            chain = [(key, s) for key, s in chain if s is not None]
            kind = _tag(shape)
            geom = {"grpSp": "group", "pic": "picture", "graphicFrame": "graphicFrame",
                    "cxnSp": "connector"}.get(kind, "unknown")
            for _, s in chain:
                props = _properties(s)
                preset = _find(props, "prstGeom")
                if preset is not None:
                    geom = preset.get("prst", geom)
                    break
                if _find(props, "custGeom") is not None:
                    geom = "custom"
                    break
            fields = {"geometry": geom, "style": _style([s for _, s in chain], master_root, role)}
            nested = _position(chain, transform, fields, kind == "cxnSp" or geom in ("line", "lineInv"))
            if nv is not None and nv.get("id") is not None:
                result[nv.get("id")] = fields
            if kind == "grpSp":
                visit(shape, nested)

    visit(_tree(slide_root), _identity)
    return result
