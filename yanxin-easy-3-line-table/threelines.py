from docx import Document
from docx.shared import Pt, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

def make_table(data, headers=None, *, caption="", footer_note="",
               num_format=None, output_path="三线表.docx"):
    if isinstance(data, list) and data and isinstance(data[0], dict):
        if headers is None: headers = list(data[0].keys())
        _h = [str(h) for h in headers]
        _d = [[str(row.get(h,"")) for h in _h] for row in data]
    else:
        if headers is None: headers = [f"C{i+1}" for i in range(len(data[0]) if data else 0)]
        _h = [str(h).strip() for h in headers]
        _d = [[str(c).strip() for c in row] for row in data]
    n = len(_h)
    for i,row in enumerate(_d):
        if len(row)!=n: raise ValueError(f"第{i+1}行列数({len(row)})!=表头({n})")
    def fmt(cell, ci):
        if ci in (num_format or {}) and cell.strip():
            try: return f"{float(cell):{num_format[ci]}}"
            except: pass
        return cell
    doc = Document()
    sec = doc.sections[0]
    sec.page_width=Cm(21); sec.page_height=Cm(29.7)
    sec.top_margin=Cm(2.54); sec.bottom_margin=Cm(2.54)
    sec.left_margin=Cm(3.18); sec.right_margin=Cm(3.18)
    if caption:
        p=doc.add_paragraph(); p.alignment=WD_ALIGN_PARAGRAPH.CENTER
        r=p.add_run(caption); r.bold=True
        r.font.name="Times New Roman"; r._element.rPr.rFonts.set(qn('w:eastAsia'),'宋体'); r.font.size=Pt(10.5)
        p.paragraph_format.space_after=Pt(2)
    tbl=doc.add_table(rows=len(_d)+1, cols=n)
    avail=14.64
    mc=[max(len(_h[i]),*[len(str(r[i])) for r in _d]) for i in range(n)]
    cw=[max(avail*c/sum(mc),0.5) for c in mc]; cw[-1]+=avail-sum(cw)
    def sc(cell,txt,bold=False):
        cell.text=""; p=cell.paragraphs[0]; p.alignment=WD_ALIGN_PARAGRAPH.CENTER
        r=p.add_run(txt); r.bold=bold
        r.font.name="Times New Roman"; r._element.rPr.rFonts.set(qn('w:eastAsia'),'宋体'); r.font.size=Pt(10.5)
        pf=p.paragraph_format; pf.space_before=Pt(0); pf.space_after=Pt(0); pf.line_spacing=Pt(15)
    for j,h in enumerate(_h): sc(tbl.rows[0].cells[j],h)
    for i,row in enumerate(_d):
        for j,c in enumerate(row): sc(tbl.rows[i+1].cells[j],fmt(c,j))
    for row in tbl.rows:
        for j,cell in enumerate(row.cells): cell.width=Cm(cw[j])
    tp=tbl._tbl.tblPr
    if tp is None:
        tp=OxmlElement('w:tblPr'); tbl._tbl.insert(0,tp)
    old=tp.find(qn('w:tblBorders'))
    if old is not None: tp.remove(old)
    bd=OxmlElement('w:tblBorders')
    for e in['top','bottom']:
        b=OxmlElement(f'w:{e}'); b.set(qn('w:val'),'single'); b.set(qn('w:sz'),'16')
        b.set(qn('w:color'),'000000'); b.set(qn('w:space'),'0'); bd.append(b)
    tp.append(bd)
    for cell in tbl.rows[0].cells:
        tc=cell._tc; tcp=tc.get_or_add_tcPr()
        ob=tcp.find(qn('w:tcBorders'))
        if ob is not None: tcp.remove(ob)
        tb=OxmlElement('w:tcBorders'); b=OxmlElement('w:bottom')
        b.set(qn('w:val'),'single'); b.set(qn('w:sz'),'4')
        b.set(qn('w:color'),'000000'); b.set(qn('w:space'),'0')
        tb.append(b); tcp.append(tb)
    if footer_note:
        p=doc.add_paragraph(); p.alignment=WD_ALIGN_PARAGRAPH.LEFT
        r=p.add_run(footer_note); r.font.name="Times New Roman"
        r._element.rPr.rFonts.set(qn('w:eastAsia'),'宋体'); r.font.size=Pt(9)
        p.paragraph_format.space_before=Pt(2)
    doc.save(output_path)
    return __import__('os').path.abspath(output_path)
