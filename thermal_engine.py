"""SmartView report automation for the established two-column Excel template."""
from io import BytesIO
from zipfile import ZipFile, ZIP_DEFLATED
from collections import Counter
from decimal import Decimal
from copy import deepcopy
import re, posixpath, math
from lxml import etree as E
from openpyxl import load_workbook
from PIL import Image
W='http://schemas.openxmlformats.org/wordprocessingml/2006/main'
A='http://schemas.openxmlformats.org/drawingml/2006/main'
R='http://schemas.openxmlformats.org/officeDocument/2006/relationships'
S='http://schemas.openxmlformats.org/spreadsheetml/2006/main'
P='http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing'
PK='http://schemas.openxmlformats.org/package/2006/relationships'
CT='http://schemas.openxmlformats.org/package/2006/content-types'
CX,CY,OFFSET=2184400,1651000,127000
q=lambda n,t:f'{{{n}}}{t}'
def xml(b): return E.fromstring(b,parser=E.XMLParser(resolve_entities=False,no_network=True))
def dump(e): return E.tostring(e,encoding='UTF-8',xml_declaration=True)
def archive(data):
    z=ZipFile(BytesIO(data))
    if sum(i.file_size for i in z.infolist())>750_000_000 or len(z.infolist())>15000:
        z.close(); raise ValueError('파일 내부 용량 제한 초과')
    return z
def _extract_smartview(data):
    entries={}; dates=set()
    with archive(data) as z:
        if 'word/document.xml' not in z.namelist(): raise ValueError('XML 기반 Word 파일만 지원합니다. 구형 DOC는 DOCX로 저장하세요.')
        root=xml(z.read('word/document.xml'))
        paths={x.get('Id'):posixpath.normpath(posixpath.join('word',x.get('Target'))) if not x.get('Target').startswith('/') else x.get('Target').lstrip('/') for x in xml(z.read('word/_rels/document.xml.rels')) if x.get('TargetMode')!='External'}
        tables=root.xpath('.//w:tbl',namespaces={'w':W})
        for i,t in enumerate(tables):
            text=''.join(t.xpath('.//w:t/text()',namespaces={'w':W}))
            m=re.search(r'IR_(\d{8})_(\d+)\.jpe?g',text,re.I)
            if not m: continue
            n=int(m[2]); dates.add(m[1])
            if n in entries: raise ValueError(f'Word 사진 번호 중복: {n}')
            # Identify photos by their labelled table columns, never by remaining image order.
            rows=t.xpath('./w:tr',namespaces={'w':W})
            def celltext(c): return ''.join(c.xpath('.//w:t/text()',namespaces={'w':W})).strip()
            labels={'infrared thermal image':0,'visible light reference photo':1}
            columns={}; photos=[None,None]; consumed=0
            for row in rows:
                cells=row.xpath('./w:tc',namespaces={'w':W}); col=0
                for cell in cells:
                    span=cell.find('./'+q(W,'tcPr')+'/'+q(W,'gridSpan'))
                    width=int(span.get(q(W,'val'))) if span is not None else 1
                    label=celltext(cell).lower()
                    if label in labels:
                        for k in range(col,col+width): columns[k]=labels[label]
                    ids=cell.xpath('.//a:blip/@r:embed',namespaces={'a':A,'r':R})
                    if ids:
                        kinds={columns.get(k) for k in range(col,col+width)}
                        if len(ids)!=1 or len(kinds)!=1 or None in kinds: raise ValueError(f'사진 종류 구분 불가: {n}')
                        idx=kinds.pop()
                        if photos[idx] is not None: raise ValueError(f'동일 종류 사진 중복: {n}')
                        photos[idx]=z.read(paths[ids[0]]); consumed+=1
                    col+=width
            if consumed!=len(t.xpath('.//a:blip',namespaces={'a':A})): raise ValueError(f'사진 구조 오류: {n}')
            vals={}
            # Search only within this capture block, never the next capture.
            for temp in tables[i+1:]:
                text=''.join(temp.xpath('.//w:t/text()',namespaces={'w':W}))
                if re.search(r'IR_(\d{8})_(\d+)\.jpe?g',text,re.I): break
                for tr in temp.xpath('./w:tr',namespaces={'w':W}):
                    cs=[celltext(c) for c in tr.xpath('./w:tc',namespaces={'w':W})]
                    if 'Max. temperature' in cs:
                        maxcol=cs.index('Max. temperature'); break
                else: continue
                for tr in temp.xpath('./w:tr',namespaces={'w':W}):
                    cs=[celltext(c) for c in tr.xpath('./w:tc',namespaces={'w':W})]
                    if len(cs)>maxcol and cs[0].lower() in ('sp1','sp2','sp3') and cs[maxcol] not in ('','-','—','–'):
                        v=float(cs[maxcol])
                        if not math.isfinite(v): raise ValueError(f'유효하지 않은 온도: {n}')
                        vals[cs[0].lower()]=v
                break
            entries[n]=(*photos,vals)
    if not entries or len(dates)!=1: raise ValueError('사진이 없거나 촬영 날짜가 여러 개입니다.')
    return entries,dates.pop()

class ReportEntries(dict):
    """Keep the existing tuple contract; store reference metadata separately."""
    def __init__(self, *args, format_name='', **kwargs):
        super().__init__(*args, **kwargs)
        self.format_name = format_name
        self.extras = {}

IS2_PATTERN = re.compile(r'IR_(\d+)\.IS2', re.I)
JPG_PATTERN = re.compile(r'IR_(\d{8})_(\d+)\.jpe?g', re.I)

def _cell_text(cell):
    return ''.join(cell.xpath('.//w:t/text()', namespaces={'w':W})).strip()

def extract_word(data):
    with archive(data) as z:
        if 'word/document.xml' not in z.namelist():
            raise ValueError('XML 기반 Word 파일만 지원합니다. 구형 DOC는 DOCX로 저장하세요.')
        root=xml(z.read('word/document.xml'))
        text=_cell_text(root)
        is2=bool(IS2_PATTERN.search(text)); jpg=bool(JPG_PATTERN.search(text))
        if is2 and jpg: raise ValueError('서로 다른 장비 양식이 혼합되어 있습니다. 장비별로 등록하세요.')
        if is2: return _extract_is2(z,root)
    entries,date=_extract_smartview(data)
    return ReportEntries(entries,format_name='장비 1 (SP1·SP2·SP3)'),date

def _extract_is2(z,root):
    from datetime import date as calendar_date
    entries=ReportEntries(format_name='장비 2 (P0·P1·P2)')
    dates=set()
    paths={x.get('Id'):posixpath.normpath(posixpath.join('word',x.get('Target'))) if not x.get('Target').startswith('/') else x.get('Target').lstrip('/') for x in xml(z.read('word/_rels/document.xml.rels')) if x.get('TargetMode')!='External'}
    tables=root.xpath('.//w:tbl',namespaces={'w':W})
    current=None; temp_seen=False
    for t in tables:
        matches=IS2_PATTERN.findall(_cell_text(t))
        if matches:
            numbers={int(x) for x in matches}
            if len(numbers)!=1: raise ValueError('한 표에 여러 사진 번호가 있습니다.')
            n=numbers.pop()
            if n in entries: raise ValueError(f'Word 사진 번호 중복: {n}')
            photos=[None,None]; labels=set(); consumed=0
            for row in t.xpath('./w:tr',namespaces={'w':W}):
                for cell in row.xpath('./w:tc',namespaces={'w':W}):
                    text=_cell_text(cell)
                    thermal=bool(IS2_PATTERN.search(text)); visible='가시광선 이미지' in text
                    ids=cell.xpath('.//a:blip/@r:embed',namespaces={'a':A,'r':R})
                    if thermal and visible: raise ValueError(f'사진 종류 구분 불가: {n}')
                    if thermal:
                        ds=re.findall(r'(\d{4})-(\d{2})-(\d{2})',text)
                        for y,m,d in ds: dates.add(calendar_date(int(y),int(m),int(d)).strftime('%Y%m%d'))
                        if not ds: raise ValueError(f'촬영 날짜 없음: {n}')
                    if thermal or visible: labels.add(0 if thermal else 1)
                    if not ids: continue
                    if not (thermal or visible) or len(ids)!=1: raise ValueError(f'사진 종류 구분 불가: {n}')
                    idx=0 if thermal else 1
                    if photos[idx] is not None: raise ValueError(f'동일 종류 사진 중복: {n}')
                    photos[idx]=z.read(paths[ids[0]]); consumed+=1
            if consumed!=len(t.xpath('.//a:blip',namespaces={'a':A})): raise ValueError(f'사진 구조 오류: {n}')
            entries[n]=(*photos,{})
            current=n; temp_seen=False
            continue
        if current is None: continue
        rows=[[_cell_text(c) for c in tr.xpath('./w:tc',namespaces={'w':W})] for tr in t.xpath('./w:tr',namespaces={'w':W})]
        header=next((i for i,cs in enumerate(rows) if '이름' in cs and '온도' in cs),None)
        if header is None: continue
        if temp_seen: raise ValueError(f'온도 표 중복: {current}')
        temp_seen=True
        namecol=rows[header].index('이름'); valcol=rows[header].index('온도')
        vals=entries[current][2]; seen=set()
        for cs in rows[header+1:]:
            if len(cs)<=max(namecol,valcol): continue
            name=cs[namecol].strip(); raw=cs[valcol].strip()
            if not name: continue
            key={'P0':'sp1','P1':'sp2','P2':'sp3'}.get(name.upper())
            if key and key in seen: raise ValueError(f'측정 지점 중복: {current} / {name}')
            if key: seen.add(key)
            if raw in ('','-','—','–'):
                if not key: entries.extras.setdefault(current,[]).append((name,'-'))
                continue
            match=re.fullmatch(r'([+-]?(?:\d+(?:\.\d*)?|\.\d+))\s*(?:°\s*C|℃)?',raw,re.I)
            if not match: raise ValueError(f'온도 형식 오류: {current} / {name} / {raw}')
            value=float(match[1])
            if not math.isfinite(value): raise ValueError(f'유효하지 않은 온도: {current}')
            if key: vals[key]=value
            else: entries.extras.setdefault(current,[]).append((name,raw))
    if not entries or len(dates)!=1: raise ValueError('사진이 없거나 촬영 날짜가 여러 개입니다.')
    return entries,dates.pop()

def extract_report(data, progress=None):
    """Dispatch by actual file signature, not the filename."""
    if data.startswith(b'%PDF-'):
        return extract_pdf(data, progress=progress)
    return extract_word(data)


def extract_pdf(data, progress=None):
    import pymupdf as fitz
    from datetime import date as calendar_date
    entries=ReportEntries(format_name='장비 3 (Sp1·Sp2·Sp3)')
    dates=set()
    with fitz.open(stream=data, filetype='pdf') as doc:
        if doc.needs_pass: raise ValueError('암호화된 PDF는 지원하지 않습니다.')
        if progress: progress(0, len(doc))
        for page in doc:
            p=page.number+1
            if page.rotation or abs(page.rect.width-595.276)>2 or abs(page.rect.height-841.89)>2:
                raise ValueError(f'PDF {p}페이지: 지원하지 않는 페이지 크기/회전')
            text=page.get_text()
            numbers={int(x) for x in re.findall(r'IR_(\d+)\.jpe?g',text,re.I)}
            if len(numbers)!=1 or not re.search(r'FLIR\s+T540',text,re.I):
                raise ValueError(f'PDF {p}페이지: 장비 또는 사진 번호 확인 불가')
            n=numbers.pop()
            if n in entries: raise ValueError(f'PDF 사진 번호 중복: {n}')
            ds=set(re.findall(r'\b(\d{4})-(\d{2})-(\d{2})\b',text))
            if len(ds)!=1: raise ValueError(f'PDF {p}페이지: 촬영일 확인 불가')
            dates.update(calendar_date(*map(int,d)).strftime('%Y%m%d') for d in ds)
            words=page.get_text('words')
            left=[w for w in words if 45<=w[0]<210 and 85<=w[1]<350]
            headers=[w for w in left if w[4]=='측정']
            if len(headers)!=1: raise ValueError(f'PDF {p}페이지: 측정 표 확인 불가')
            start=headers[0][3]
            ends=[w[1] for w in left if w[1]>start and (w[4].startswith('알람') or w[4].startswith('매개변수'))]
            if not ends: raise ValueError(f'PDF {p}페이지: 측정 표 경계 확인 불가')
            end=min(ends)
            rows=[]
            for w in sorted((w for w in left if start<=w[1]<end),key=lambda w:(w[1],w[0])):
                if rows and abs(rows[-1][0][1]-w[1])<4: rows[-1].append(w)
                else: rows.append([w])
            vals={}; seen=set()
            for row in rows:
                label=' '.join(w[4] for w in sorted(row,key=lambda w:w[0]) if w[0]<140).strip()
                raw=' '.join(w[4] for w in sorted(row,key=lambda w:w[0]) if w[0]>=140).strip()
                if not label: continue
                key=label.lower()
                if key in seen: raise ValueError(f'PDF {p}페이지: 측정 지점 중복 {label}')
                seen.add(key)
                value='-'
                if raw not in ('','-','—','–'):
                    m=re.fullmatch(r'([+-]?(?:\d+(?:\.\d*)?|\.\d+))\s*(?:°\s*C|℃)?',raw,re.I)
                    if not m: raise ValueError(f'PDF {p}페이지: 온도 형식 오류 {label} / {raw}')
                    value=float(m[1])
                    if not math.isfinite(value): raise ValueError(f'PDF {p}페이지: 유효하지 않은 온도')
                if key in ('sp1','sp2','sp3'):
                    if value!='-': vals[key]=value
                else: entries.extras.setdefault(n,[]).append((label,value))
            # Render the actual page region so vector spot markers and scale labels survive.
            # Detect the large image separately from the logo and narrow color scale.
            images=[fitz.Rect(i['bbox']) for i in page.get_image_info() if i['width']>=100 and i['height']>=100]
            photos=[]
            for top,bottom,thermal in ((105,344,True),(377,616,False)):
                candidates=[r for r in images if r.x0>210 and r.width>200 and top<=r.y0<=top+8 and r.y1<=bottom]
                if len(candidates)>1: raise ValueError(f'PDF {p}페이지: 사진 종류 구분 불가')
                if not candidates:
                    photos.append(None); continue
                r=candidates[0]
                clip=fitz.Rect(r.x0,97,r.x1+22,r.y1) if thermal else r
                if thermal:
                    # Include °C and both scale endpoints, but exclude the filename and timestamp.
                    # Mask the timestamp above the thermal image, leaving the scale unit intact.
                    pix=page.get_pixmap(matrix=fitz.Matrix(3,3),clip=clip,alpha=False)
                    im=Image.open(BytesIO(pix.tobytes('png'))).convert('RGB')
                    from PIL import ImageDraw
                    ImageDraw.Draw(im).rectangle((0,0,round((r.x1-r.x0)*3)-1,round((r.y0-clip.y0)*3)-1),fill='white')
                    b=BytesIO(); im.save(b,format='PNG'); photos.append(b.getvalue())
                else:
                    photos.append(page.get_pixmap(matrix=fitz.Matrix(3,3),clip=clip,alpha=False).tobytes('png'))
            entries[n]=(*photos,vals)
            if progress: progress(p, len(doc))
    if not entries or len(dates)!=1: raise ValueError('사진이 없거나 촬영 날짜가 여러 개입니다.')
    return entries,dates.pop()


class SlotList(list):
    def __init__(self, slots, total):
        super().__init__(slots); self.total=total

def drawing_parts(files):
    sheet=xml(files['xl/worksheets/sheet1.xml'])
    rp='xl/worksheets/_rels/sheet1.xml.rels'
    sr=xml(files[rp]) if rp in files else E.Element(q(PK,'Relationships'),nsmap={None:PK})
    nodes=sheet.findall(q(S,'drawing'))
    if len(nodes)>1: raise ValueError('복수 drawing 미지원')
    if not nodes: return None,None,None
    rid=nodes[0].get(q(R,'id'))
    rel=next(x for x in sr if x.get('Id')==rid)
    target=rel.get('Target'); path=target.lstrip('/') if target.startswith('/') else posixpath.normpath(posixpath.join('xl/worksheets',target))
    dp=posixpath.join(posixpath.dirname(path),'_rels',posixpath.basename(path)+'.rels')
    return path,dp,rid

def drawing_regions(data):
    with archive(data) as z: files={n:z.read(n) for n in z.namelist()}
    path,_,_=drawing_parts(files)
    if not path: return []
    regions=[]
    for anchor in xml(files[path]):
        frm=anchor.find(q(P,'from')); to=anchor.find(q(P,'to'))
        if frm is None: raise ValueError('위치 확인 불가 도형: 부분 수정 중단')
        r=int(frm.findtext(q(P,'row'))); c=int(frm.findtext(q(P,'col')))
        # One-cell anchors in the established template occupy one photo block.
        rr=int(to.findtext(q(P,'row'))) if to is not None else r+8
        cc=int(to.findtext(q(P,'col'))) if to is not None else c+12
        regions.append((r,rr,c,cc))
    return regions

def assess_temperature(values):
    points = [Decimal(str(values[k])) for k in ('sp1','sp2','sp3') if k in values and values[k] is not None and values[k] != '-']
    points = [v for v in points if v.is_finite()]
    if len(points) < 2:
        return (float(min(points)) if points else '-', float(max(points)) if points else '-', '-', '적합')
    low, high = min(points), max(points)
    delta = high - low
    status = '부적합' if delta >= 10 else '요주의' if delta >= 5 else '적합'
    return float(low), float(high), float(delta), status

def judgment(values):
    status = assess_temperature(values)[3]
    return {'적합': ('적   합','FF000000'), '요주의': ('요 주 의','FFFF0000'), '부적합': ('부 적 합','FFFF0000')}[status]

def inspect_excel(data,entries):
    wb=load_workbook(BytesIO(data),read_only=False,data_only=False)
    try:
        if len(wb.worksheets)!=1: raise ValueError('단일 시트 양식만 지원합니다.')
        ws=wb.active; slots=[]; errors=[]; total=0
        occupied=drawing_regions(data)
        for row in ws.iter_rows():
            for c in row:
                if not isinstance(c.value,str) or re.sub(r'\s','',c.value)!='실물사진': continue
                if c.column not in (1,23): raise ValueError(f'지원하지 않는 양식: {c.coordinate}')
                r=c.row-8; col=c.column+3; v=ws.cell(r,col).value; total+=1
                if v is None or (isinstance(v,str) and not v.strip()): continue
                if any(a<r+18 and b>=r-1 and x<col+18 and y>=col-4 for a,b,x,y in occupied):
                    errors.append(f'{c.coordinate}: 기존 사진 또는 도형과 사진 번호 동시 존재'); continue
                try:
                    n=int(v); assert float(v)==n and n>0 and not isinstance(v,bool)
                except (ValueError,TypeError,AssertionError,OverflowError): errors.append(f'{c.coordinate}: 사진 번호 없음/오류'); continue
                invalid = False
                for j in range(3):
                    point = ws.cell(r+19+j,col+1)
                    if str(point.value).strip().upper() not in (f'SP{j+1}',f'P{j}'):
                        current = '공란' if point.value is None or not str(point.value).strip() else repr(point.value)
                        errors.append(f'온도 측정 지점 명칭 불일치 · 사진 번호 {n} · 검사 위치 {c.coordinate} · 오류 셀 {point.coordinate} · 현재 입력값 {current} · 허용 명칭 SP{j+1} / P{j} / Sp{j+1}')
                        invalid = True
                label = ws.cell(r+26,col-3)
                target = ws.cell(r+26,col+3)
                if re.sub(r'\s','',str(label.value)) != '판정' or target.__class__.__name__ == 'MergedCell':
                    errors.append(f'{c.coordinate}: 판정 양식 확인 필요 ({label.coordinate}, {target.coordinate})')
                    invalid = True
                if not invalid: slots.append((r,col,n))
        if errors: raise ValueError('\n'.join(errors))
        if not slots: raise ValueError('입력할 사진 번호가 없습니다.')
        missing=sorted({n for _,_,n in slots if n not in entries})
        dup=sorted(n for n,k in Counter(n for _,_,n in slots).items() if k>1)
        return SlotList(slots,total),missing,dup
    finally: wb.close()
def make_excel(data,entries,allow_duplicates=False,progress=None):
    if progress: progress(0, 1, "엑셀 양식 확인 중")
    slots,missing,dup=inspect_excel(data,entries)
    if missing: raise ValueError(f'매칭 누락: {missing}')
    if dup and not allow_duplicates: raise ValueError(f'중복 번호 확인 필요: {dup}')
    with archive(data) as z: files={n:z.read(n) for n in z.namelist()}
    path='xl/worksheets/sheet1.xml'; sheet=xml(files[path]); cells={c.get('r'):c for c in sheet.iter(q(S,'c'))}
    from openpyxl.utils import get_column_letter
    def setcell(r,c,v):
        addr=f'{get_column_letter(c)}{r}'; target=cells.get(addr)
        if target is None: raise ValueError(f'양식 셀 없음: {addr}')
        for child in list(target):
            if child.tag in (q(S,'v'),q(S,'is'),q(S,'f')): target.remove(child)
        target.attrib.pop('t',None)
        if isinstance(v,str):
            target.set('t','inlineStr'); E.SubElement(E.SubElement(target,q(S,'is')),q(S,'t')).text=v
        elif v is not None: E.SubElement(target,q(S,'v')).text=str(v)
    styles=xml(files['xl/styles.xml'])
    fonts=styles.find(q(S,'fonts')); xfs=styles.find(q(S,'cellXfs')); style_cache={}
    def set_judgment(r,c,values):
        value,color=judgment(values)
        addr=f'{get_column_letter(c)}{r}'; target=cells.get(addr)
        if target is None: raise ValueError(f'판정 셀 없음: {addr}')
        old=int(target.get('s','0')); key=(old,color)
        if key not in style_cache:
            xf=deepcopy(xfs[old]); font=deepcopy(fonts[int(xf.get('fontId','0'))])
            node=font.find(q(S,'color'))
            if node is None: node=E.SubElement(font,q(S,'color'))
            node.attrib.clear(); node.set('rgb',color)
            xf.set('fontId',str(len(fonts))); xf.set('applyFont','1'); fonts.append(font)
            style_cache[key]=len(xfs); xfs.append(xf)
        target.set('s',str(style_cache[key])); setcell(r,c,value)
    labels={'장비 2 (P0·P1·P2)':('P0','P1','P2'), '장비 3 (Sp1·Sp2·Sp3)':('Sp1','Sp2','Sp3')}.get(getattr(entries,'format_name',''),('SP1','SP2','SP3'))
    oldpath,oldrp,oldrid=drawing_parts(files)
    drawing=xml(files[oldpath]) if oldpath else E.Element(q(P,'wsDr'),nsmap={'xdr':P,'a':A,'r':R})
    rels=xml(files[oldrp]) if oldrp and oldrp in files else E.Element(q(PK,'Relationships'),nsmap={None:PK})
    oldanchors=[E.tostring(a,method='c14n') for a in drawing]; oldrels=[E.tostring(a,method='c14n') for a in rels]
    original_files=files.copy(); added=0
    usedids={x.get('Id') for x in rels}; picid=max([int(x.get('id')) for x in drawing.iter(q(P,'cNvPr'))]+[0])
    for slot_index,(r,c,n) in enumerate(slots,1):
        setcell(r,c,None)
        for j in range(3): setcell(r+19+j,c+1,labels[j])
        for j,k in enumerate(('sp1','sp2','sp3')): setcell(r+19+j,c+7,entries[n][2].get(k,'-'))
        set_judgment(r+26,c+3,entries[n][2])
        for top,idx,kind in ((r,1,'visible'),(r+9,0,'infrared')):
            if entries[n][idx] is None: continue
            i=1
            while f'rId{i}' in usedids or f'xl/media/thermal_auto_{i}.jpg' in files: i+=1
            usedids.add(f'rId{i}'); picid+=1; added+=1; name=f'thermal_auto_{i}.jpg'; b=BytesIO()
            with Image.open(BytesIO(entries[n][idx])) as im: im.convert('RGB').save(b,format='JPEG',quality=94)
            files['xl/media/'+name]=b.getvalue(); E.SubElement(rels,q(PK,'Relationship'),Id=f'rId{i}',Type=R+'/image',Target=posixpath.relpath('xl/media/'+name,posixpath.dirname(oldpath or 'xl/drawings/drawing1.xml')))
            anchor=E.SubElement(drawing,q(P,'oneCellAnchor')); frm=E.SubElement(anchor,q(P,'from'))
            for k,v in [('col',c-1),('colOff',OFFSET),('row',top-1),('rowOff',OFFSET)]: E.SubElement(frm,q(P,k)).text=str(v)
            E.SubElement(anchor,q(P,'ext'),cx=str(CX),cy=str(CY)); pic=E.SubElement(anchor,q(P,'pic')); nv=E.SubElement(pic,q(P,'nvPicPr'))
            E.SubElement(nv,q(P,'cNvPr'),id=str(picid),name=f'{n}_{kind}.jpg'); E.SubElement(nv,q(P,'cNvPicPr'))
            bf=E.SubElement(pic,q(P,'blipFill')); E.SubElement(bf,q(A,'blip'),{q(R,'embed'):f'rId{i}'}); E.SubElement(E.SubElement(bf,q(A,'stretch')),q(A,'fillRect'))
            sp=E.SubElement(pic,q(P,'spPr')); xf=E.SubElement(sp,q(A,'xfrm')); E.SubElement(xf,q(A,'off'),x='0',y='0'); E.SubElement(xf,q(A,'ext'),cx=str(CX),cy=str(CY)); E.SubElement(E.SubElement(sp,q(A,'prstGeom'),prst='rect'),q(A,'avLst')); E.SubElement(anchor,q(P,'clientData'))
        if progress: progress(slot_index, len(slots), "사진 및 온도 입력 중")
    if progress: progress(1, 1, "엑셀 저장 및 최종 검증 중")
    if oldpath and added:
        files[oldpath]=dump(drawing); files[oldrp]=dump(rels)
        types=xml(files['[Content_Types].xml'])
        if not any(x.get('Extension')=='jpg' for x in types): E.SubElement(types,q(CT,'Default'),Extension='jpg',ContentType='image/jpeg')
        files['[Content_Types].xml']=dump(types)
    elif added:
        files['xl/drawings/drawing1.xml']=dump(drawing); files['xl/drawings/_rels/drawing1.xml.rels']=dump(rels)
        rp='xl/worksheets/_rels/sheet1.xml.rels'; sr=xml(files[rp]) if rp in files else E.Element(q(PK,'Relationships'),nsmap={None:PK}); rid='rIdThermalAuto'
        E.SubElement(sr,q(PK,'Relationship'),Id=rid,Type=R+'/drawing',Target='../drawings/drawing1.xml'); files[rp]=dump(sr)
        node=E.Element(q(S,'drawing'),{q(R,'id'):rid}); after={'legacyDrawing','legacyDrawingHF','picture','oleObjects','controls','webPublishItems','tableParts','extLst'}
        for i,child in enumerate(sheet):
            if E.QName(child).localname in after: sheet.insert(i,node); break
        else: sheet.append(node)
        types=xml(files['[Content_Types].xml'])
        if not any(x.get('Extension')=='jpg' for x in types): E.SubElement(types,q(CT,'Default'),Extension='jpg',ContentType='image/jpeg')
        E.SubElement(types,q(CT,'Override'),PartName='/xl/drawings/drawing1.xml',ContentType='application/vnd.openxmlformats-officedocument.drawing+xml'); files['[Content_Types].xml']=dump(types)
    fonts.set('count',str(len(fonts))); xfs.set('count',str(len(xfs))); files['xl/styles.xml']=dump(styles)
    files[path]=dump(sheet)
    # Force recalculation of existing temperature difference formulas on opening.
    wp='xl/workbook.xml'; wr=xml(files[wp]); calc=wr.find(q(S,'calcPr'))
    if calc is not None: calc.set('fullCalcOnLoad','1'); files[wp]=dump(wr)
    out=BytesIO()
    with ZipFile(out,'w',ZIP_DEFLATED,compresslevel=3) as z:
        for name,b in files.items(): z.writestr(name,b)
    result=out.getvalue(); check=load_workbook(BytesIO(result)); ws=check.active
    try:
        if added!=sum(entries[n][idx] is not None for _,_,n in slots for idx in (0,1)): raise ValueError('사진 수 검증 실패')
        expected={}
        for r,c,n in slots:
            for top,idx in ((r,1),(r+9,0)):
                if entries[n][idx] is None: continue
                b=BytesIO()
                with Image.open(BytesIO(entries[n][idx])) as im: im.convert('RGB').save(b,format='JPEG',quality=94)
                expected[(top-1,c-1)]=b.getvalue()
        for image in ws._images:
            anchor=image.anchor._from
            key=(anchor.row,anchor.col)
            if key not in expected: continue
            if image._data()!=expected.pop(key): raise ValueError(f'사진 위치 또는 내용 검증 실패: {key}')
        if expected: raise ValueError('사진 삽입 누락')
        for r,c,n in slots:
            value,color=judgment(entries[n][2]); cell=ws.cell(r+26,c+3)
            if cell.value!=value or cell.font.color is None or cell.font.color.type!='rgb' or cell.font.color.rgb!=color: raise ValueError(f'판정 검증 실패: {cell.coordinate}')
            for j,k in enumerate(('sp1','sp2','sp3')):
                if ws.cell(r+19+j,c+1).value!=(labels[j]): raise ValueError('측정 지점 명칭 검증 실패')
                if ws.cell(r+19+j,c+7).value!=entries[n][2].get(k,'-'): raise ValueError('온도 검증 실패')
    finally: check.close()
    if oldpath:
        with archive(result) as z:
            if [E.tostring(a,method='c14n') for a in xml(z.read(oldpath))][:len(oldanchors)]!=oldanchors: raise ValueError('기존 도형 보존 실패')
            if oldrp in original_files and [E.tostring(a,method='c14n') for a in xml(z.read(oldrp))][:len(oldrels)]!=oldrels: raise ValueError('기존 사진 관계 보존 실패')
            for name,b in original_files.items():
                if name.startswith('xl/media/') and z.read(name)!=b: raise ValueError('기존 사진 보존 실패')
    return result,slots


def inspect_batch(books, entries, date, progress=None):
    """Validate all uploaded workbooks before generating any output."""
    from collections import defaultdict
    from openpyxl.utils import get_column_letter
    locations=defaultdict(list)
    errors=[]; prepared=[]
    for i,(name,data) in enumerate(books,1):
        if progress: progress(i-1,len(books),name)
        label=f'[{i}] {name}'
        try:
            m=re.search(r'(\d{4})(?:\(\d+\))?\.xlsx$',name)
            slots,missing,dup=inspect_excel(data,entries)
            if m and m[1]!=date[-4:] and slots.total==len(slots): raise ValueError('엑셀 파일명과 원본 촬영일 불일치')
            prepared.append((name,data,slots))
            for r,c,n in slots:
                addr=f'{get_column_letter(c)}{r}'
                locations[n].append((i,label,addr))
                if n in missing: errors.append(f'원본에 없는 사진 번호 {n}: {label} / {addr}')
        except Exception as e:
            errors.append(f'{label}: {e}')
    for n,places in sorted(locations.items()):
        counts=Counter(i for i,_,_ in places)
        detail=' / '.join(f'{label} ({addr})' for _,label,addr in places)
        if any(k>1 for k in counts.values()): errors.append(f'파일 내부 중복 번호 {n}: {detail}')
        if len(counts)>1: errors.append(f'파일 간 중복 번호 {n}: {detail}')
    return prepared,errors
