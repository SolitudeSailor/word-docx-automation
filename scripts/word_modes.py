"""Word editing on a private output copy."""
import time
START=time.perf_counter()
import argparse,hashlib,importlib.util,os,sys,time,tempfile,shutil,subprocess,site
from pathlib import Path
here=Path(__file__).resolve().parent
CURSOR = here.parent / '.local' / 'cursors.py'
import win32com.client as com

def overlay():
    p=CURSOR
    if hashlib.sha256(p.read_bytes()).hexdigest()!='48a6668b263abd9a45b57d1826061b0c3cd94ef85cab26357c2761ea99cfef66':
        raise RuntimeError('Cursor source changed')
    spec=importlib.util.spec_from_file_location('upstream_cursors',p)
    mod=importlib.util.module_from_spec(spec)
    spec.loader.exec_module(mod)
    return mod.Cursors

import json,win32gui,zipfile,xml.etree.ElementTree as ET
from speed_cursor import Feed

def plan(doc,rules):
    todo=[]
    objects=rules.pop('$objects',{})
    missing=set(rules)
    if not rules and not objects:return []
    for p in doc.Paragraphs:
        r=p.Range
        text=r.Text.rstrip('\r\x07')
        if text not in rules or r.Information(12) or any(t.Range.Start<=r.Start<t.Range.End for t in doc.TablesOfContents):continue
        if text not in missing:raise ValueError('Ambiguous paragraph: '+text[:20])
        missing.remove(text)
        if r.Fields.Count or r.OMaths.Count or r.Hyperlinks.Count or r.ContentControls.Count or r.ListFormat.ListType or r.InlineShapes.Count:raise ValueError('Protected structure: '+text[:20])
        fmt=rules[text]
        todo.append((fmt['role'],dict(start=r.Start,end=r.End),r,fmt))
    if missing:raise ValueError('Unmatched plan: '+str(len(missing)))
    for j,t in enumerate(doc.Tables,1):
        r=t.Range
        todo.append(('table',dict(start=r.Start,end=r.End),r,objects.pop("table"+str(j),None)))
    for j,f in enumerate(doc.InlineShapes,1):
        r=f.Range
        todo.append(('figure',dict(start=r.Start,end=r.End+1),r,objects.pop('figure'+str(j),None)))
    for f in doc.OMaths:
        r=f.Range
        todo.append(('equation',dict(start=r.Start,end=r.End+1),r,None))
    if objects:raise ValueError("Unmatched object")
    return sorted(todo,key=lambda x:x[1]['start'])

def edit(r,fmt,role):
    if role=='table':
        row=r.Tables(1).Rows(1)
        if fmt!={'repeat':True}:raise ValueError('Unsupported table plan')
        if not row.HeadingFormat:row.HeadingFormat=-1;return 1
        return 0
    if role=='figure':
        if fmt!={'center':True}:raise ValueError('Unsupported image plan')
        if r.ParagraphFormat.Alignment!=1:r.ParagraphFormat.Alignment=1;return 1
        return 0
    font=r.Font; para=r.ParagraphFormat
    allowed={'NameFarEast','NameAscii','Size','Bold','Color'}
    other={'Alignment','SpaceBefore','SpaceAfter','LineSpacingRule','LineSpacing','FirstLineIndent','KeepWithNext','CharacterUnitFirstLineIndent'}
    changes=0
    for k,v in fmt.items():
        if k=='role':continue
        if k not in allowed|other:raise ValueError(k)
        obj=font if k in allowed else para
        if k=='Bold' and font.Bold==9999999:continue
        if getattr(obj,k)!=v:
            setattr(obj,k,v)
            changes+=1
    return changes

def verify(src,dst):
    def signature(path):
        with zipfile.ZipFile(path) as z:
            root=ET.fromstring(z.read('word/document.xml'))
            loc=lambda e:e.tag.split('}')[-1]
            depth=0; words=[]; counts=dict.fromkeys(['tbl','drawing','oMath','hyperlink','footnoteReference','endnoteReference'],0)
            for x in root.iter():
                k=loc(x)
                if k=='fldChar':
                    kind=next((v for a,v in x.attrib.items() if a.endswith('}fldCharType')),None)
                    depth+=int(kind=='begin')-int(kind=='end')
                if depth:continue
                if k in counts:counts[k]+=1
                if k=='t':words.append((x.text or '').replace('−','-') if '/math}' in x.tag else x.text or '')
            return counts,''.join(words)
    if signature(src)!=signature(dst):raise ValueError('Structure changed, review required')

def retry(fn):
    for n in range(30):
        try:return fn()
        except PermissionError:
            if n==29:raise
            time.sleep(.1)

def run(args,src,out,pdf):
    rules=json.loads(args.plan.read_text(encoding='utf-8-sig')) if args.plan else {}
    marks={}
    def mark(name):
        marks[name]=round(time.perf_counter()-START,3)
    if args.lab:
        import lab_form
        lab=lab_form.prepare(src)
    mark('prepare')
    retained=False
    show=None
    app=com.DispatchEx('Word.Application')
    saved=False
    tmp=out.with_name('.'+out.stem+'-'+os.urandom(4).hex()+'.docx')
    try:
        mark("Word")
        security,alerts=app.AutomationSecurity,app.DisplayAlerts
        app.AutomationSecurity=3
        app.DisplayAlerts=0
        app.Visible=False
        shutil.copyfile(src,tmp)
        doc=app.Documents.Open(str(tmp),AddToRecentFiles=False,Visible=False)
        if doc.ProtectionType!=-1 or doc.TrackRevisions or doc.Revisions.Count:raise ValueError('Review protection or tracked changes first')
        app.Visible=True
        w=doc.Windows(1);w.Visible=True;doc.Activate();w.WindowState=1
        h=int(w.Hwnd)
        win32gui.SetWindowPos(h,-1,0,0,0,0,3)
        try:win32gui.SetForegroundWindow(h)
        except Exception:pass
        win32gui.SetWindowPos(h,-2,0,0,0,0,3)
        w.View.Zoom.Percentage=105
        try:show=Feed(h) if CURSOR.is_file() else None
        except OSError:pass
        mark("open")
        tasks=lab_form.locate(doc,lab) if args.lab else plan(doc,rules)
        mark("located")
        hits=changed=0
        start=time.perf_counter()
        for role,x,r,fmt in tasks:
            if not fmt:continue
            if show:show.post(role,x)
            changed+=edit(r,fmt,role)
        if show:
            hits=show.close()
            show=None
        print('edit_seconds',round(time.perf_counter()-start,3),'cursor_events',hits,flush=True)
        mark("edited")
        for toc in doc.TablesOfContents:toc.Update()
        if doc.TablesOfContents.Count or doc.Fields.Count:doc.Repaginate()
        for f in doc.Fields:
            if f.Type in (26,33,37,66):f.Update()
        for toc in doc.TablesOfContents:toc.UpdatePageNumbers()
        doc.Save()
        verify(src,tmp)
        mark("verified")
        if args.pdf:doc.ExportAsFixedFormat(str(tmp.with_suffix('.pdf')),17)
        mark("exported")
        if args.close:
            doc.Close(0)
            retry(lambda:tmp.rename(out))
        else:
            # Keep the live document; reserve a new filename without overwriting an existing file.
            with out.open('xb'):pass
            try:
                doc.SaveAs2(str(out),FileFormat=16,AddToRecentFiles=False)
                verify(src,out)
            except Exception:
                if out.exists() and not out.stat().st_size:out.unlink()
                raise
            app.AutomationSecurity=security
            app.DisplayAlerts=alerts
            retained=True
            retry(lambda:tmp.unlink(missing_ok=True))
        if args.pdf:tmp.with_suffix('.pdf').rename(pdf)
        saved=True
        print('steps',len(tasks),'properties_changed',changed,flush=True)
    finally:
        if show:show.close()
        if not retained:
            try:app.Quit(0)
            except Exception:pass
        if not saved:
            retry(lambda:tmp.unlink(missing_ok=True));tmp.with_suffix('.pdf').unlink(missing_ok=True)

    mark("total")
    print("elapsed_s",marks)

def main():
    p=argparse.ArgumentParser()
    p.add_argument('source',type=Path)
    p.add_argument('output',type=Path)
    p.add_argument('--pdf',action='store_true')
    group=p.add_mutually_exclusive_group()
    group.add_argument('--lab',action='store_true')
    group.add_argument('--plan',type=Path)
    p.add_argument('--close',action='store_true')
    args=p.parse_args()
    src,out=args.source.resolve(),args.output.resolve()
    pdf=out.with_suffix('.pdf')
    if src.suffix.lower()!='.docx' or out.suffix.lower()!='.docx' or out.exists() or (args.pdf and pdf.exists()): p.error('Use DOCX and new output paths')
    run(args,src,out,pdf)
if __name__=='__main__': main()
