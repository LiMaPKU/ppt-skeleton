"""Editable media frames and conservative cleanup for PPTX packages."""
import posixpath as pp
from urllib.parse import unquote, urlsplit
from lxml import etree as ET


def make_frame(shape, label, *, is_picture=False):
    """Replace a picture or graphic frame without copying its data or references."""
    p = '{' + ET.QName(shape).namespace + '}'
    a = ('{http://purl.oclc.org/ooxml/drawingml/main}' if 'purl.oclc.org' in p
         else '{http://schemas.openxmlformats.org/drawingml/2006/main}')
    sub = ET.SubElement
    nv = shape.find('./*/{*}cNvPr')
    if nv is None or not nv.get('id'):
        raise ValueError('对象缺少 cNvPr ID，无法安全替换')
    label = label or ('图片' if is_picture else '图示')
    sp = ET.Element(p + 'sp', nsmap={'p': p[1:-1], 'a': a[1:-1]})
    meta = sub(sp, p + 'nvSpPr')
    cnv = sub(meta, p + 'cNvPr', id=nv.get('id'), name=f"{label} {nv.get('id')}")
    if nv.get('hidden'):
        cnv.set('hidden', nv.get('hidden'))
    sub(meta, p + 'cNvSpPr')
    app = sub(meta, p + 'nvPr')
    ph = shape.find('./*/{*}nvPr/{*}ph')
    if ph is not None:
        sub(app, p + 'ph', {k: ph.get(k) for k in ('type', 'idx', 'sz', 'orient') if k in ph.attrib})
    props = sub(sp, p + 'spPr')
    # Pictures use a:xfrm, graphic frames p:xfrm. Never flatten group-local values.
    xf = shape.find('./{*}xfrm')
    if xf is None:
        xf = shape.find('./{*}spPr/{*}xfrm')
    if xf is not None:
        new = sub(props, a + 'xfrm', {k: xf.get(k) for k in ('rot', 'flipH', 'flipV') if k in xf.attrib})
        for tag, attrs in [('off', ('x', 'y')), ('ext', ('cx', 'cy'))]:
            item = xf.find('{*}' + tag)
            if item is not None:
                sub(new, a + tag, {k: item.get(k) for k in attrs if k in item.attrib})
    sub(sub(props, a + 'prstGeom', prst='rect'), a + 'avLst')
    sub(sub(props, a + 'solidFill'), a + 'srgbClr', val='F2F2F2')
    line = sub(props, a + 'ln', w='9525')
    sub(sub(line, a + 'solidFill'), a + 'srgbClr', val='A8ADB3')
    sub(line, a + 'prstDash', val='dash')
    text = sub(sp, p + 'txBody')
    body = sub(text, a + 'bodyPr', anchor='ctr', lIns='0', rIns='0', tIns='0', bIns='0')
    sub(body, a + 'normAutofit')
    sub(text, a + 'lstStyle')
    para = sub(text, a + 'p')
    sub(sub(para, a + 'pPr', algn='ctr'), a + 'buNone')
    run = sub(para, a + 'r')
    rp = sub(run, a + 'rPr', lang='zh-CN', sz='1100', b='0')
    sub(sub(rp, a + 'solidFill'), a + 'srgbClr', val='666666')
    for script in ('latin', 'ea'):
        sub(rp, a + script, typeface='Microsoft YaHei')
    sub(run, a + 't').text = label
    return sp


_MEDIA = set('image chart chartEx diagramData diagramLayout diagramQuickStyle '
             'diagramColors diagramDrawing oleObject package control media audio video'.split())
_DIRS = ('ppt/media/', 'ppt/charts/', 'ppt/diagrams/', 'ppt/embeddings/',
         'ppt/activeX/', 'ppt/ctrlProps/')


def _xml(data):
    root = ET.fromstring(data, parser=ET.XMLParser(resolve_entities=False, no_network=True, load_dtd=False))
    if root.getroottree().docinfo.doctype:
        raise ValueError('不接受包含 DTD 的演示文稿 XML')
    return root


def _part(owner, target, files):
    """Resolve OPC targets without interpreting them as filesystem paths."""
    uri = urlsplit(target)
    if uri.scheme or uri.netloc:
        return None
    for path in (uri.path, unquote(uri.path)):
        name = pp.normpath(pp.join(pp.dirname(owner), path)).lstrip('/')
        if name in files:
            return name
    return None


def prune_media(files):
    """Drop unused slide media links, then remove unreachable payloads in place."""
    graph, rels = {}, {}
    candidates = {n for n in files if n.startswith(_DIRS) and not n.endswith(('/', '.rels'))}
    for name, data in files.items():
        folder, leaf = pp.split(name)
        if pp.basename(folder) != '_rels' or not leaf.endswith('.rels'):
            continue
        owner = pp.join(pp.dirname(folder), leaf[:-5])
        rels[owner] = name
        root = _xml(data)
        refs = None
        if pp.dirname(owner) == 'ppt/slides' and owner in files and owner.endswith('.xml'):
            refs = {value for node in _xml(files[owner]).iter() for value in node.attrib.values()}
        changed = False
        for rel in list(root.findall('{*}Relationship')):
            kind = rel.get('Type', '').rsplit('/', 1)[-1]
            if refs is not None and kind in _MEDIA and rel.get('Id') not in refs:
                root.remove(rel)
                changed = True
                continue
            if rel.get('TargetMode') == 'External':
                continue
            target = _part(owner, rel.get('Target', ''), files)
            if target:
                graph.setdefault(owner, set()).add(target)
                if owner.startswith(_DIRS) and kind in ('chartUserShapes', 'themeOverride'):
                    candidates.add(target)
        if changed:
            files[name] = ET.tostring(root, encoding='UTF-8', xml_declaration=True)
    # Keep every link from outside the removable set, including masters, layouts,
    # backgrounds, other slides and transitive dependencies of retained charts.
    queue = [n for n in graph if n not in candidates and (not n or n in files)]
    while queue:
        for target in graph.get(queue.pop(), ()):
            if target in candidates:
                candidates.remove(target)
                queue.append(target)
    types = '[Content_Types].xml'
    if candidates and types in files:
        root = _xml(files[types])
        stale = [x for x in root.findall('{*}Override') if _part('', x.get('PartName', ''), files) in candidates]
        for node in stale:
            root.remove(node)
        if stale:
            files[types] = ET.tostring(root, encoding='UTF-8', xml_declaration=True)
    for name in candidates:
        files.pop(name)
        if name in rels:
            files.pop(rels[name], None)
    return len(candidates)
