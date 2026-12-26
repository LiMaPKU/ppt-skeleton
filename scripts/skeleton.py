#!/usr/bin/env python3
"""Inspect or templatize an editable PPTX package without re-drawing slides."""
from __future__ import annotations
import argparse, json, math, re, sys, unicodedata, zipfile
from collections import Counter
from pathlib import Path
from posixpath import dirname, basename, normpath, join
from urllib.parse import unquote
from lxml import etree as E

sys.dont_write_bytecode = True
from geometry import scan_geometry
from placeholders import make_frame, prune_media

SHAPES = {'sp','pic','graphicFrame','grpSp','cxnSp','contentPart'}
NAMES = dict(group='组合', shape='图形', line='分隔线', connector='连接线', picture='图片',
             chart='图表', table='表格', diagram='示意图', media='媒体', object='嵌入对象',
             field='自动字段', text='正文', cell='单元格')
PH = dict(title='主标题', ctrTitle='主标题', subTitle='副标题', body='正文', sldNum='页码',
          dt='日期', ftr='页脚', hdr='页眉', pic='图片')
RULES = [('副标题|subtitle','副标题'),('主标题|headline|slide.title','主标题'),
         ('总结|结论|takeaway|conclusion','结论'),('来源|source','来源'),
         ('页脚|footer','页脚'),('挑战|challenge','挑战'),('说明|caption|description','说明'),
         ('标题|title|heading','标题'),('输出|output','输出'),('输入|input','输入'),
         ('反馈|feedback','反馈'),('指标|metric','指标'),('要点|bullet','要点')]
def check(cond, message):
    if not cond: raise ValueError(message)

def parse(data):
    doc=E.fromstring(data,E.XMLParser(resolve_entities=False,no_network=True,load_dtd=False))
    check(not doc.getroottree().docinfo.doctype, '不支持 XML DTD。')
    return doc

def dump(doc):
    return E.tostring(doc,encoding='UTF-8',xml_declaration=True,standalone=True)

def tag(n):
    return E.QName(n).localname if isinstance(n.tag,str) else ''

def first(n,k):
    return n.find('{*}'+k) if n is not None else None

def deep(n,k):
    return n.find('.//{*}'+k) if n is not None else None

def rawtext(tx):
    if tx is None: return ''
    return '\n'.join(''.join(t.text or '' for t in p.iter('{*}t')) for p in tx.findall('{*}p')).strip()

def save_json(path,data):
    # Keep leaves on one line so readers can scan the tree without expanding style properties.
    def fmt(obj,level=0):
        enc=lambda v:json.dumps(v,ensure_ascii=False,allow_nan=False,separators=(',',':'))
        if not isinstance(obj,(dict,list)) or not obj:return enc(obj)
        if isinstance(obj,dict) and not any(k in obj for k in ('children','regions','edges')):return enc(obj)
        if isinstance(obj,list) and not any(isinstance(i,dict) for i in obj):return enc(obj)
        if isinstance(obj,dict):
            start,end='{','}'
            rows=[enc(k)+': '+fmt(v,level+1) for k,v in obj.items()]
        else:
            start,end='[',']'
            rows=[fmt(v,level+1) for v in obj]
        pad='  '*level; br='\n'+pad+'  '
        return start+br+(','+br).join(rows)+'\n'+pad+end
    with path.open('x',encoding='utf8') as handle:handle.write(fmt(data)+'\n')

def open_parts(src):
    with zipfile.ZipFile(src) as z:
        members=z.infolist()
        check(len(members)<50000 and sum(i.file_size for i in members)<=1024**3,'请拆分过大的文稿。')
        check(len(members)==len(set(z.namelist())) and not any(i.flag_bits&1 for i in members),'存在重复部件或加密数据。')
        parts={i.filename:z.read(i) for i in members if not i.is_dir()}
    check('ppt/presentation.xml' in parts,'需要未加密的 PPTX。')
    check(not any('vbaproject' in k.lower() or k.startswith('_xmlsignatures/') for k in parts),'请提供无宏、未签名的副本。')
    return parts

def relations(parts,path):
    rel=join(dirname(path),'_rels',basename(path)+'.rels')
    if rel not in parts: return {}
    ret={}
    for r in parse(parts[rel]):
        if tag(r)!='Relationship' or r.get('TargetMode')=='External':continue
        t=unquote(r.get('Target','')).split('#')[0]
        ret[r.get('Id')]=(r.get('Type','').split('/')[-1],normpath(join(dirname(path),t)).lstrip('/'))
    return ret

def linked(parts,path,typ):
    return next((p for t,p in relations(parts,path).values() if t==typ and p in parts),None) if path else None

def page_paths(parts):
    path='ppt/presentation.xml'
    pres=parse(parts[path]); size=first(pres,'sldSz')
    canvas=[round(int(size.get(k))/12700,3) for k in ('cx','cy')] if size is not None else None
    rel=relations(parts,path); paths=[]
    for s in pres.findall('./{*}sldIdLst/{*}sldId'):
        rid=next((v for k,v in s.attrib.items() if k.endswith('}id')),None)
        check(rid in rel and rel[rid][0]=='slide' and rel[rid][1] in parts,'幻灯片顺序或引用无效。')
        paths.append(rel[rid][1])
    check(paths and len(paths)==len(set(paths)),'空文稿或重复页面引用。')
    return canvas,paths

def rewrite_text(tx,text):
    """Keep native paragraphs and run formatting where possible. Discard old business copy."""
    ps=tx.findall('{*}p')
    if not ps:return
    lines=text.split('\n')
    for i,p in enumerate(ps):
        if i>=len(lines):
            tx.remove(p);continue
        runs=p.findall('{*}r')
        run=next((r for r in runs if raw_run(r)),runs[0] if runs else None)
        for r in list(p):
            if tag(r) in ('r','br','fld') and r is not run:p.remove(r)
        ns='{'+E.QName(p).namespace+'}'
        if run is None:
            run=E.Element(ns+'r')
            p.insert(1 if first(p,'pPr') is not None else 0,run)
        t=first(run,'t')
        if t is None:t=E.SubElement(run,ns+'t')
        t.text=lines[i]
    for link in list(tx.iter()):
        if tag(link) in ('hlinkClick','hlinkMouseOver'):link.getparent().remove(link)

def raw_run(r):
    t=first(r,'t')
    return t is not None and bool((t.text or '').strip())

def auto_role(kind,nv,ph,box,canvas,style):
    if kind not in ('text','group','shape'):return NAMES[kind]
    if kind=='text':
        if ph in PH:return PH[ph]
        for rule,label in RULES:
            if re.search(rule,nv,re.I):return label
        if box and canvas:
            x,y,w,h=box;W,H=canvas
            if y<.15*H and w>.44*W:return '主标题' if y<.08*H else '副标题'
            if y>.92*H:return '页脚'
            if w<.24*W:return '标签'
            if style.get('bold'):return '小标题'
    return NAMES[kind]

def get_kind(s,tx,geo):
    typ=tag(s)
    if typ=='grpSp':return 'group'
    if typ=='cxnSp':return 'connector'
    if typ=='pic':
        return 'media' if any(deep(s,x) is not None for x in ('videoFile','audioFile','media')) else 'picture'
    if typ in ('graphicFrame','contentPart'):
        for child,k in [('tbl','table'),('chart','chart'),('relIds','diagram')]:
            if deep(s,child) is not None:return k
        return 'object'
    if tx is not None and deep(tx,'fld') is not None and not any(raw_run(r) for r in tx.iter('{*}r')):return 'field'
    if rawtext(tx):return 'text'
    return 'line' if geo.get('geometry') in ('line','lineInv') else 'shape'

def hint(n,text):
    box=n.get('box')
    size=n.get('style',{}).get('fontPt')
    if box and size and size>0 and box[2]>0:
        return max(1,int((box[2]-min(12,box[2]*.12))/size))
    return max(1,max((math.ceil(sum(1 if unicodedata.east_asian_width(c) in ('W','F') else .56 for c in line)) for line in text.splitlines()),default=4))

def nearest(point,nodes,skip=None):
    def dist(n):
        x,y,w,h=n['box'];u,v=point
        if x<=u<=x+w and y<=v<=y+h:return min(u-x,x+w-u,v-y,y+h-v)
        return math.hypot(max(x-u,0,u-x-w),max(y-v,0,v-y-h))
    pool=sorted((dist(n),n['id']) for n in nodes if n.get('box') and n['type'] not in ('line','connector','group','cell') and n['id']!=skip)
    if pool and pool[0][0]<=4 and (len(pool)==1 or pool[1][0]-pool[0][0]>.75):return pool[0][1]

def connect(page,nodes):
    ids={n['id'] for n in nodes}
    for edge in page['edges']:
        pts=edge.pop('_points',None)
        for i,k in enumerate(('from','to')):
            if edge[k] in ids:
                edge[k+'Source']='native'
            else:
                edge[k]=nearest(pts[i],nodes,edge['from' if i else 'to']) if pts else None
                edge[k+'Source']='inferred' if edge[k] else 'unknown'
        if pts:edge['points']=pts

def all_shapes(tree):
    for node in tree:
        if tag(node) in SHAPES:yield node
        elif tag(node)=='AlternateContent':
            choice=first(node,'Choice')
            if choice is None:choice=first(node,'Fallback')
            if choice is not None:yield from all_shapes(choice)

def prepare_notes(parts):
    # Notes are separate from the visible page tree. Preserve slide numbers and thumbnails.
    for k in list(parts):
        if re.fullmatch(r'ppt/notesSlides/notesSlide\d+\.xml',k):
            rt=parse(parts[k])
            for sp in rt.iter('{*}sp'):
                ph=deep(sp,'ph')
                if ph is None or ph.get('type') not in ('sldImg','sldNum'):
                    for t in sp.iter('{*}t'):t.text=''
            parts[k]=dump(rt)

def clean_preview(parts):
    if '_rels/.rels' not in parts:return
    root=parse(parts['_rels/.rels'])
    for r in list(root):
        if r.get('Type','').endswith('/thumbnail'):
            target=unquote(r.get('Target','')).lstrip('/')
            if target.lower().startswith('docprops/thumbnail'):
                parts.pop(target,None);root.remove(r)
                ct=parse(parts['[Content_Types].xml'])
                for item in list(ct):
                    if item.get('PartName','').lstrip('/')==target:ct.remove(item)
                parts['[Content_Types].xml']=dump(ct)
    parts['_rels/.rels']=dump(root)

class Page:
    def __init__(self,parts,path,i,canvas,args,roles,used,values):
        self.args=args;self.roles=roles;self.used=used;self.values=values
        self.path=path;self.canvas=canvas;self.inspect=args.command=='inspect'
        self.root=parse(parts[path])
        self.page_id='p'+str(i)
        layout=linked(parts,path,'slideLayout');master=linked(parts,layout,'slideMaster')
        self.geo=scan_geometry(self.root,parse(parts[layout]) if layout else None,parse(parts[master]) if master else None)
        self.nodes=[];self.ids=set();self.slots=set()
        opt=self.option(self.page_id)
        self.page={'id':self.page_id,'type':'slide','role':opt.get('role','第 %d 页'%i),
                   'hidden':self.root.get('show') in ('0','false'),'regions':opt.get('regions',[]),
                   'children':[],'edges':[],'warnings':[]}
        if deep(self.root,'AlternateContent') is not None:self.warn('检测到兼容分支，结构树取主分支，备用显示内容需复核。')
        if deep(self.root,'bg') is not None and deep(deep(self.root,'bg'),'blip') is not None:self.warn('保留了页面背景图。')
        self.page['children']=self.walk(deep(self.root,'spTree'))
        connect(self.page,self.nodes)
        for status,desc in [('inferred','有端点根据几何位置推断'),('unknown','有端点无法可靠确定')]:
            links=[e['id'] for e in self.page['edges'] if status in (e['fromSource'],e['toSource'])]
            if links:self.warn(f'{len(links)} 条连接线{desc}，请核对。'+', '.join(links[:12]))
        for region in self.page['regions']:
            check(region.get('role') and region.get('refs') and set(region['refs'])<=self.ids,'语义区域缺少名称或对象引用无效 '+self.page_id)
        self.page['counts']={'groups':sum(n['type']=='group' for n in self.nodes),'slots':len(self.slots),'edges':len(self.page['edges'])}
        if not self.inspect:
            cs=first(self.root,'cSld')
            if cs is not None:cs.attrib.pop('name',None)
            parts[path]=dump(self.root)

    def warn(self,msg):
        if msg not in self.page['warnings']:self.page['warnings'].append(msg)

    def option(self,key):
        self.used.add(key)
        opt=self.roles.get(key,{})
        if isinstance(opt,str):opt={'role':opt}
        check(isinstance(opt,dict) and set(opt)<={'role','label','keep','slot','regions'},'标注格式错误 '+key)
        return opt

    def text_slot(self,n,tx,opt,fixed):
        text=rawtext(tx)
        if self.inspect:n['sample']=text[:220]
        if fixed or (not text and not n.get('placeholder')):
            n['fixed']=True;return
        slot=opt.get('slot',n['id'])
        check(isinstance(slot,str) and slot and slot not in self.slots,'字段名重复或为空 '+str(slot))
        self.slots.add(slot)
        n['slot']=slot
        n['maxParagraphs']=len(tx.findall('{*}p'))
        n['approxCjkPerLine']=hint(n,text)
        label=opt.get('label',n['role'])
        if 'label' not in opt and len(label)>n['approxCjkPerLine']:
            label='文本' if n['approxCjkPerLine']>=2 else '字'
        pars=tx.findall('{*}p')
        levels=[int(pp.get('lvl','0')) if (pp:=first(par,'pPr')) is not None else 0 for par in pars]
        if len(pars)>1:
            n['paragraphLevels']=levels
            bullet=any(tag(e) in ('buChar','buAutoNum','buBlip') for e in tx.iter())
            if 'label' not in opt and (bullet or max(levels)>0 or n.get('placeholder') in ('body','obj')):
                label='\n'.join(('子项' if lev else '要点')+str(i+1) for i,lev in enumerate(levels))
        n['label']=label
        value=self.values.get(slot,label)
        check(isinstance(value,str) and len(value.split('\n'))<=n['maxParagraphs'],'文字超过段落限制 '+slot)
        if not self.inspect:rewrite_text(tx,value)

    def table(self,shape,n,fixed):
        tbl=deep(shape,'tbl')
        rows=tbl.findall('{*}tr')
        n['columnWidthsPt']=[round(int(c.get('w','0'))/12700,3) for c in tbl.findall('./{*}tblGrid/{*}gridCol')]
        n['rowHeightsPt']=[round(int(r.get('h','0'))/12700,3) for r in rows]
        n['children']=[]
        for i,r in enumerate(rows,1):
            for j,c in enumerate(r.findall('{*}tc'),1):
                key=n['id']+'.r%dc%d'%(i,j); opt=self.option(key); self.ids.add(key)
                role='列名' if i==1 else '行名' if j==1 else '数值' if re.fullmatch(r'[+0-9., ×%％−-]+',rawtext(first(c,'txBody'))) else '内容'
                cell={'id':key,'type':'cell','role':opt.get('role',role),'row':i,'col':j}
                cell.update({k:c.get(k) for k in ('gridSpan','rowSpan','vMerge','hMerge') if c.get(k)})
                tx=first(c,'txBody')
                if tx is not None and rawtext(tx):self.text_slot(cell,tx,opt,fixed or opt.get('keep',False))
                n['children'].append(cell)

    def walk(self,parent,inherited_fixed=False):
        out=[]
        if parent is None:return out
        for z,s in enumerate(list(all_shapes(parent))):
            nv=s.find('./*/{*}cNvPr')
            if nv is None or not nv.get('id'):
                self.warn('存在没有原生 ID 的对象，已原样保留。');continue
            sid=nv.get('id');key=self.page_id+'.s'+sid
            check(key not in self.ids,'同页对象 ID 重复 '+key)
            self.ids.add(key)
            geo=self.geo.get(sid,{'box':None,'placement':'unknown'})
            tx=first(s,'txBody');kind=get_kind(s,tx,geo)
            ph=s.find('./*/{*}nvPr/{*}ph');ptype=ph.get('type','obj') if ph is not None else None
            if kind=='shape' and ptype in ('title','ctrTitle','subTitle','body','obj') and first(tx,'p') is not None:
                kind='text'
            nm=nv.get('name','');opt=self.option(key)
            fixed=inherited_fixed or opt.get('keep',False)
            role=opt.get('role') or auto_role(kind,nm,ptype,geo.get('box'),self.canvas,geo.get('style',{}))
            n={'id':key,'type':kind,'role':role,'z':z,**geo}
            if ptype:n['placeholder']=ptype
            if nv.get('hidden') in ('1','true'):n['hidden']=True
            if self.inspect:n['sourceName']=nm
            if fixed:n['fixed']=True
            if not self.inspect and not fixed:
                nv.set('name',role+'_'+sid)
                for k in ('title','descr'):nv.attrib.pop(k,None)
            if not geo.get('box'):self.warn('部分对象的几何信息暂缺，沿用原稿。')
            out.append(n);self.nodes.append(n)
            if kind=='group':n['children']=self.walk(s,fixed)
            elif kind=='connector':
                edge={'id':key,'_points':geo.get('points')}
                for k,term in [('from','stCxn'),('to','endCxn')]:
                    ref=deep(s,term);edge[k]=self.page_id+'.s'+ref.get('id') if ref is not None and ref.get('id') else None
                    if ref is not None:edge[k+'Site']=ref.get('idx')
                self.page['edges'].append(edge)
            elif kind=='text':self.text_slot(n,tx,opt,fixed)
            elif kind=='table':self.table(s,n,fixed)
            elif kind in ('picture','chart','object','diagram','media'):
                replace=not fixed and not self.args.keep_media
                n['mode']='frame' if replace else 'keep'
                if replace:
                    n['slot']=opt.get('slot',key);n['label']=opt.get('label',role)
                    check(n['slot'] not in self.slots,'字段名重复 '+n['slot'])
                    self.slots.add(n['slot'])
                    if not self.inspect:
                        s.getparent().replace(s,make_frame(s,n['label'],is_picture=kind=='picture'))
                else:self.warn('保留的媒体或图表可能包含原始内容。')
            elif kind=='field':n['fixed']=True
            if tag(s)=='sp' and deep(first(s,'spPr'),'blipFill') is not None:
                self.warn('形状中的图片填充需复核。')
        return out

def walk_nodes(n):
    for child in n.get('children',[]):
        yield child
        yield from walk_nodes(child)

def verify(src_paths,tree,pptx):
    parts=open_parts(pptx);canvas,paths=page_paths(parts)
    check(src_paths==paths and canvas==tree['sizePt'],'输出页面尺寸或顺序不符。')
    for path,page in zip(paths,tree['children']):
        root=parse(parts[path])
        native={page['id']+'.s'+nv.get('id') for nv in root.iter('{*}cNvPr') if nv.get('id')}
        check(all(n['id'] in native for n in walk_nodes(page) if n['type']!='cell'),'输出丢失原生对象 '+page['id'])
        for e in page['edges']:
            check(all(e[k] is None or e[k] in native for k in ('from','to')),'连接线端点失效。')
        check(sum(1 for n in walk_nodes(page) if n['type']=='group')<=len(list(root.iter('{*}grpSp'))),'组合丢失。')

def main():
    p=argparse.ArgumentParser(description=__doc__)
    p.add_argument('command',choices=['inspect','extract'])
    p.add_argument('input',type=Path);p.add_argument('--out',type=Path,required=True)
    p.add_argument('--roles',type=Path);p.add_argument('--values',type=Path)
    p.add_argument('--tree-only',action='store_true');p.add_argument('--keep-media',action='store_true')
    p.add_argument('--keep-notes',action='store_true')
    args=p.parse_args()
    src=args.input;check(src.suffix.lower()=='.pptx','请先将原件的副本另存为 .pptx。')
    load=lambda f:json.loads(f.read_text(encoding='utf-8-sig')) if f else {}
    roles,values=load(args.roles),load(args.values)
    check(isinstance(roles,dict) and isinstance(values,dict),'标注和文案必须是 JSON 对象。')
    parts=open_parts(src);canvas,paths=page_paths(parts);used=set()
    if roles.get('format')=='SlideTree/1.0':
        check(roles.get('sizePt')==canvas and len(roles.get('children',[]))==len(paths),'结构树的画幅或页数与原稿不符。')
        mapped={}
        for n in walk_nodes(roles):
            spec={k:n[k] for k in ('role','label','slot','regions') if k in n}
            if n.get('fixed') or n.get('mode')=='keep':spec['keep']=True
            mapped[n['id']]=spec
        roles=mapped
    inspect=args.command=='inspect';out=args.out
    out.mkdir(parents=True,exist_ok=True)
    dest=out/(src.stem+('_回填' if args.values else '_骨架')+'.pptx')
    info=out/('inventory.json' if inspect else src.stem+'_结构树.json')
    write_pptx=not inspect and not args.tree_only
    check(not info.exists() and (not write_pptx or not dest.exists()),'目标已存在，请指定新的输出目录。')
    tree={'format':'SlideTree/1.0','type':'presentation','sizePt':canvas,
          'coordinates':'box = [x, y, width, height] in slide pt. z is local back-to-front order.',
          'children':[]}
    for i,path in enumerate(paths,1):
        pg=Page(parts,path,i,canvas,args,roles,used,values)
        tree['children'].append(pg.page)
    check(not set(roles)-used,'不存在的标注 ID '+str(sorted(set(roles)-used)[:10]))
    nodes=[n for page in tree['children'] for n in walk_nodes(page)]
    slots=[n['slot'] for n in nodes if 'slot' in n]
    check(len(slots)==len(set(slots)),'请使用整份文稿唯一的字段名。')
    unknown=set(values)-{n['slot'] for n in nodes if 'slot' in n and n['type'] in ('text','cell')}
    check(not unknown,'不支持的文案字段 '+str(sorted(unknown)[:10]))
    if write_pptx:
        if not args.keep_notes:prepare_notes(parts)
        clean_preview(parts);prune_media(parts)
        zip_out=zipfile.ZipFile(dest,'x',zipfile.ZIP_DEFLATED)
        try:
            with zip_out as z:
                for name,data in parts.items():z.writestr(name,data)
            verify(paths,tree,dest)
        except Exception:
            dest.unlink(missing_ok=True)
            raise
    save_json(info,tree)
    print(json.dumps(dict(pages=len(paths),slots=len(slots),types=dict(Counter(n['type'] for n in nodes)),
        warnings=sum(len(pg['warnings']) for pg in tree['children']),tree=str(info),pptx=str(dest) if write_pptx else None),ensure_ascii=False))

if __name__=='__main__':
    try:main()
    except (OSError,ValueError,E.XMLSyntaxError,zipfile.BadZipFile) as e:sys.exit('未能提取骨架。'+str(e))
