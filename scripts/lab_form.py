"""Local formatting plan for Chinese lab reports in a school grading form."""
import re,zipfile,xml.etree.ElementTree as ET
def prepare(path):
    with zipfile.ZipFile(path) as z:root=ET.fromstring(z.read('word/document.xml'))
    w='{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
    table=root.find(w+'body/'+w+'tbl')
    if table is None:raise ValueError('Expected a school lab form')
    rows=table.findall(w+'tr')
    if len(rows)<2 or '成绩评定' not in ''.join(n.text or '' for n in rows[-1].iter(w+'t')).replace(' ',''):raise ValueError('Unknown grading form')
    ps=rows[0].find(w+'tc').findall(w+'p')
    texts=[''.join(n.text or '' for n in p.iter(w+'t')).strip() for p in ps]
    if '一、实验名称' not in texts or '八、实验总结' not in texts:raise ValueError('Unknown lab structure')
    narrative=set()
    for j,p in enumerate(ps):
        if not any(True for _ in p.iter(w+'drawing')):continue
        k=j-1
        while k>=0 and len(texts[k])>=24 and re.match(r'^[\u4e00-\u9fff]',texts[k]) and not re.search(r'[{};=＝]',texts[k]):
            narrative.add(k);k-=1
    section=''; result=[]
    for i,(p,t) in enumerate(zip(ps,texts)):
        if not t or any(e.tag.split('}')[-1] in ('drawing','fldChar','hyperlink','sdt','object','oMath','tab','br','numPr') for e in p.iter()):continue
        if re.match(r'^[一二三四五六七八九十]+、实验',t) and len(t)<24:
            role='heading1';section=t
        elif section=='三、实验原理' and re.match(r'^\d+[.．]',t) and len(t)<70:role='heading2'
        elif re.match(r'^图\s*\d+',t) and len(t)<52:role='figure_caption'
        elif section=='八、实验总结' or (section=='七、实验结果' and i in narrative):role='body'
        else:continue
        if len(t)<4 or texts.count(t)!=1:continue
        fmt=dict(NameAscii='Times New Roman',Color=0)
        if role=='body':fmt.update(NameFarEast='宋体',Size=12,Alignment=3,LineSpacingRule=4,LineSpacing=22,SpaceAfter=0)
        elif role=='figure_caption':fmt.update(NameFarEast='宋体',Size=10.5,Bold=-1,Alignment=1,SpaceAfter=4)
        else:fmt.update(NameFarEast='黑体',Size=16 if role=='heading1' else 14,Bold=-1,KeepWithNext=-1,SpaceBefore=8,SpaceAfter=4,LineSpacingRule=4,LineSpacing=26)
        result.append((t,role,fmt))
    return result

def locate(doc,items):
    cell=doc.Tables(1).Cell(1,1).Range
    text=cell.Text
    base=cell.Start
    result=[];fallback=None
    for t,role,fmt in items:
        pos=text.find(t)
        if pos<0 or text.find(t,pos+1)>=0:raise ValueError('Text not unique in form')
        a=base+len(text[:pos].encode('utf-16-le'))//2
        b=a+len(t.encode('utf-16-le'))//2
        r=doc.Range(a,b)
        if r.Text!=t:
            if fallback is None:
                fallback={}
                for para in cell.Paragraphs:
                    rr=para.Range
                    fallback.setdefault(rr.Text.rstrip('\r\x07').strip(),[]).append(rr)
            found=fallback.get(t,[])
            if len(found)!=1:raise ValueError('Unmatched paragraph')
            r=found[0]
            if r.Text.endswith('\x07'):r.End-=2
            a,b=r.Start,r.End
        result.append((role,dict(start=a,end=b),r,fmt))
    return result

