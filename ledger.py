"""Academic Slide Ledger 1.0. Run with Python 3.10+."""
import collections.abc
import hashlib, json, os, re, shutil, subprocess, sys, tempfile, zipfile
from pathlib import Path
from pptx import Presentation
from pptx.util import Inches, Pt
from lxml import etree as ET

def dump(path, data):
    path.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding='utf8')

def sha(b):
    return hashlib.sha256(b).hexdigest()

def norm(s):
    return re.sub(r'\s+', '', s).replace('−','-')

def dims(s):
    return [round((v or 0)/914400, 3) for v in (s.left,s.top,s.width,s.height)]

def snapshot(s):
    d={'id':s.shape_id,'name':s.name,'box':dims(s),'hash':sha(ET.tostring(s._element,method='c14n'))}
    if s.is_placeholder:
        d['slot']=s.placeholder_format.idx
        d['type']=str(s.placeholder_format.type)
    if s.has_text_frame: d['text']=s.text
    if s.has_table: d['cells']=[[c.text for c in r.cells] for r in s.table.rows]
    if s.has_chart: d['chart']=sha(s.chart.part.blob)
    if hasattr(s,'image'):
        d['image']=sha(s.image.blob)
    return d

def inventory(p):
    return dict(size=[p.slide_width/914400,p.slide_height/914400],
                layouts=[dict(master=m,layout=i,name=l.name,slots=[snapshot(s) for s in l.placeholders])
                         for m,master in enumerate(p.slide_masters) for i,l in enumerate(master.slide_layouts)],
                slides=[dict(page=i,uid=s.slide_id,layout=s.slide_layout.name,shapes=[snapshot(x) for x in s.shapes],
                             notes=s.notes_slide.notes_text_frame.text if s.has_notes_slide and s.notes_slide.notes_text_frame is not None else '')
                        for i,s in enumerate(p.slides,1)])

def write_text(frame,value,size=None):
    # Preserve first run formatting and paragraph properties for each line.
    lines=str(value).split('\n')
    for i,line in enumerate(lines):
        p=frame.paragraphs[i] if i<len(frame.paragraphs) else frame.add_paragraph()
        r=p.runs[0] if p.runs else p.add_run()
        r.text=line
        if size: r.font.size=Pt(size)
        for e in list(p._p):
            if e.tag.split('}')[-1] in ('r','br','fld') and e is not r._r:
                p._p.remove(e)
    for p in frame.paragraphs[len(lines):]: frame._txBody.remove(p._p)

def apply(slide,b):
    shapes=slide.shapes
    if 'id' in b or 'slot' in b:
        s=next(x for x in shapes if x.shape_id==b['id']) if 'id' in b else slide.placeholders[b['slot']]
        if b.get('remove'):
            s._element.getparent().remove(s._element)
            return
        if 'box' in b: s.left,s.top,s.width,s.height=map(Inches,b['box'])
    else:
        x,y,w,h=map(Inches,b['box'])
        if 'image' in b:
            from PIL import Image
            with Image.open(b['image']) as im:
                scale=min(w/im.width,h/im.height)
                iw,ih=int(im.width*scale),int(im.height*scale)
            s=shapes.add_picture(b['image'],x+(w-iw)//2,y+(h-ih)//2,iw,ih)
        elif 'rows' in b:
            s=shapes.add_table(len(b['rows']),len(b['rows'][0]),x,y,w,h)
        else: s=shapes.add_textbox(x,y,w,h)
        s.name=b.get('name','Evidence')
    if 'text' in b:
        s.text_frame.word_wrap=True
        write_text(s.text_frame,b['text'],b.get('pt'))
    if 'rows' in b:
        t=s.table
        if len(b['rows'])!=len(t.rows) or any(len(row)!=len(t.columns) for row in b['rows']):
            raise ValueError('table shape mismatch')
        for i,row in enumerate(b['rows']):
            for j,v in enumerate(row): write_text(t.cell(i,j).text_frame,v,b.get('pt'))
    if 'run' in b:
        i,j,value=b['run']
        s.text_frame.paragraphs[i].runs[j].text=value

def build(plan,out):
    p=Presentation(plan['base'])
    original=list(p.slides)
    ids=p.slides._sldIdLst
    chosen=[]
    for n,page in enumerate(plan['pages'],1):
        if 'from' in page:
            if not 1<=page['from']<=len(original): raise ValueError(n)
            s=original[page['from']-1]
        else:
            layout=p.slide_masters[page.get('master',0)].slide_layouts[page['layout']]
            s=p.slides.add_slide(layout)
        if s.slide_id in chosen: raise ValueError('duplicated source page')
        chosen.append(s.slide_id)
        for b in page.get('blocks',[]):
            try: apply(s,b)
            except Exception as e: raise ValueError(f'page {n}, block {b}') from e
        if 'notes' in page:
            s.notes_slide.notes_text_frame.text=page['notes']
    for node in list(ids):
        if node.id not in chosen:
            if not plan.get('allow_drop'): raise ValueError('explicit allow_drop required to omit originals')
            p.part.drop_rel(node.rId)
            ids.remove(node)
    index={node.id:node for node in ids}
    for uid in chosen: ids.append(index[uid])
    temp=out/'draft.tmp'
    p.save(temp)
    Presentation(temp)
    temp.replace(out/'deck.pptx')

def source(e):
    f=Path(e['file'])
    if f.suffix.lower()=='.pdf':
        n=int(e['page'])
        if n<1: raise ValueError(n)
        try:
            import fitz
            with fitz.open(f) as doc: return doc[n-1].get_text()
        except ImportError:
            return subprocess.check_output(['pdftotext','-f',str(n),'-l',str(n),str(f),'-']).decode()
    return f.read_text(encoding='utf-8-sig')

def render(deck,out,issues):
    exe=os.getenv('SOFFICE') or shutil.which('soffice') or shutil.which('libreoffice')
    with tempfile.TemporaryDirectory() as tmp:
        root=Path(tmp)
        subprocess.run([exe,'-env:UserInstallation='+(root/'profile').as_uri(),'--headless','--convert-to','pdf',
                        '--outdir',tmp,str(deck.resolve())],timeout=100,check=True)
        shutil.copyfile(root/'deck.pdf',out/'deck.pdf')
    try:
        import fitz
    except ImportError:
        raw=subprocess.check_output(['pdftotext','-enc','UTF-8',str(out/'deck.pdf'),'-']).decode()
        if shutil.which('pdftoppm'):
            subprocess.run(['pdftoppm','-scale-to','1440','-png',str(out/'deck.pdf'),str(out/'page')],check=True)
        return raw.rstrip('\r\n').removesuffix('\f').split('\f')
    texts=[]
    with fitz.open(out/'deck.pdf') as doc:
        for i,page in enumerate(doc,1):
            texts.append(page.get_text())
            page.get_pixmap(matrix=fitz.Matrix(1.5,1.5)).save(str(out/f'page-{i:02}.png'))
            for word in page.get_text('words'):
                if not page.rect.contains(fitz.Rect(word[:4])): issues.append([i,'edge',word[4]])
    return texts

def audit(plan,out,preview):
    deck=out/'deck.pptx'
    base=Path(plan['base'])
    before=inventory(Presentation(base))
    after=inventory(Presentation(deck))
    issues=[]
    records=[]
    with zipfile.ZipFile(base) as a, zipfile.ZipFile(deck) as b:
        if b.testzip(): issues.append('CRC failure')
        for k in a.namelist():
            if k.startswith(('ppt/slideMasters/','ppt/slideLayouts/','ppt/theme/')):
                if k not in b.namelist() or a.read(k)!=b.read(k): issues.append(['template part changed',k])
    if len(after['slides'])!=plan['count'] or len(plan['pages'])!=plan['count']: issues.append('page count')
    texts=[]
    if preview:
        for f in [out/'deck.pdf',*out.glob('page-[0-9]*.png')]:
            if f.exists(): f.unlink()
        try: texts=render(deck,out,issues)
        except Exception as ex: issues.append(['render or extraction',str(ex)])
        if len(texts)!=len(after['slides']): issues.append('preview count unavailable or mismatch')
    else: issues.append('preview pending')
    for n,(page,s) in enumerate(zip(plan['pages'],after['slides']),1):
        old=before['slides'][page['from']-1] if 'from' in page else {}
        prior={x['id']:x for x in old.get('shapes',[])}
        now={x['id']:x for x in s['shapes']}
        changed=[k for k in sorted(prior.keys()|now.keys()) if prior.get(k)!=now.get(k)]
        if old and old['uid']!=s['uid']: issues.append([n,'source slide identity'])
        if page.get('locked') and old!=s: issues.append([n,'locked slide changed'])
        visible=[]
        for k,v in now.items():
            x,y,w,h=v['box']
            if min(x,y)<-.01 or x+w>after['size'][0]+.01 or y+h>after['size'][1]+.01:
                issues.append([n,'bounds',k])
            visible.extend(v.get('text','').splitlines()+[c for row in v.get('cells',[]) for c in row])
        if not s['notes'].strip(): issues.append([n,'missing notes'])
        if not page.get('evidence'): issues.append([n,'missing evidence'])
        if not page.get('claim') or not page.get('role'): issues.append([n,'missing claim or role'])
        for e in page.get('evidence',[]):
            try:
                raw=source(e)
                if not e['quote'].strip() or norm(e['quote']) not in norm(raw):
                    issues.append([n,'verify excerpt',e.get('loc')])
                if not e.get('loc'): issues.append([n,'locator'])
                e['sha256']=sha(Path(e['file']).read_bytes())
                for t in e.get('exact',[]):
                    # Avoid accepting 5% as a match inside 15%.
                    pat=r'(?<![\d.])'+re.escape(norm(t))+r'(?!\d)'
                    if not re.search(pat,norm(e['quote'])) or not any(re.search(pat,norm(v)) for v in visible):
                        issues.append([n,'literal mismatch',t])
            except Exception as ex: issues.append([n,'manual source check',str(ex)])
        if n<=len(texts):
            for v in visible:
                if norm(v) and norm(v) not in norm(texts[n-1]): issues.append([n,'check PDF text',v[:100]])
        records.append(dict(page=n,source_page=page.get('from'),role=page.get('role'),claim=page.get('claim'),
                            seconds=page.get('seconds'),evidence=page.get('evidence'),limits=page.get('limits'),
                            changed_ids=changed,notes_changed=old.get('notes')!=s['notes'],reason=page.get('reason'),
                            before=old,after=s))
    if 'seconds' in plan and sum(x['seconds'] or 0 for x in records)!=plan['seconds']: issues.append('time allocation')
    report=dict(case_id=plan['case_id'],base_sha256=sha(base.read_bytes()),deck_sha256=sha(deck.read_bytes()),
                removed=[x['page'] for x in before['slides'] if x['uid'] not in {y['uid'] for y in after['slides']}],
                pages=records,review=issues)
    dump(out/'ledger.json',report)
    print(json.dumps(issues,ensure_ascii=False)[:2400])

if __name__=='__main__':
    sys.stdout.reconfigure(encoding='utf-8')
    cmd,arg=sys.argv[1:3]
    if cmd=='scan':
        print(json.dumps(inventory(Presentation(arg)),ensure_ascii=False,indent=2))
    else:
        plan=json.loads(Path(arg).read_text(encoding='utf-8-sig'))
        out=Path(sys.argv[3])
        out.mkdir(parents=True,exist_ok=True)
        if cmd=='build': build(plan,out)
        elif cmd!='audit': raise SystemExit('use scan, build or audit')
        audit(plan,out,'--render' in sys.argv)

