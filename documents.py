"""Scan and edit the same objects; no duplicated location/index matching."""
from dataclasses import dataclass, field
from pathlib import Path
from io import BytesIO
from copy import copy
from typing import Callable
import re
from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor
from docx.text.run import Run
from openpyxl import load_workbook
from openpyxl.styles import Color
import pymupdf
from structure import normalize_title, COMMON_HEADINGS

@dataclass
class Item:
    location: str
    category: str
    text: str
    values: dict
    change: Callable | None = None
    approximate: set = field(default_factory=set)
    provenance: dict = field(default_factory=dict)

@dataclass
class Scan:
    items: list = field(default_factory=list)
    warnings: list = field(default_factory=list)
    document: object = None
    format: str = ""
    headings: list = field(default_factory=list)
    structure_lines: list = field(default_factory=list)
    structure_complete: bool = True
    def close(self):
        if hasattr(self.document,'close'): self.document.close()

W = lambda s: qn('w:'+s)
A = lambda s: qn('a:'+s)
XML_ALIGN={'left':'left','right':'right','center':'center','both':'justify','distribute':'distributed','mediumKashida':'justifyMedium','highKashida':'justifyHigh','lowKashida':'justifyLow','thaiDistribute':'thaiJustify'}
TO_XML={v:k for k,v in XML_ALIGN.items()}

def attr(node, tag, key='val'):
    child=node.find(W(tag)) if node is not None else None
    return child.get(W(key)) if child is not None else None

def first_attr(chain, tag, key='val'):
    for node, source in chain:
        val=attr(node,tag,key)
        if val is not None: return val,source
    return None,'По умолчанию Word'

def switch(chain, tag):
    for node,source in chain:
        child=node.find(W(tag)) if node is not None else None
        if child is not None: return child.get(W('val'),'1').lower() not in ('0','false','off'),source
    return False,'По умолчанию Word'

def style_chain(style,tag):
    seen=set()
    while style is not None and style.style_id not in seen:
        seen.add(style.style_id)
        yield style.element.find(W(tag)),f'Стиль: {style.name}'
        style=style.base_style

def resolve_alignment(chain):
    val,origin=first_attr(chain,'jc')
    rtl,_=switch(chain,'bidi')
    if val is None: return ('right' if rtl else 'left'),origin
    if val in ('start','end'): return ('right' if (val=='start')==rtl else 'left'),origin+' ('+val+')'
    return XML_ALIGN.get(val),origin+' ('+val+')'

def is_toc(p):
    # Exclude entries in an actual table of contents, including custom styles
    # inherited from TOC 1 etc. The TOC heading itself may be a real heading.
    style=p.style; seen=set()
    while style is not None and style.style_id not in seen:
        seen.add(style.style_id)
        for name in (style.name,style.style_id):
            if re.match(r'^(?:toc|оглавление|содержание)\s*[1-9]', (name or '').casefold()): return True
        style=style.base_style
    return bool(p._p.xpath('.//w:instrText[contains(., "PAGEREF")]'))


def category(p, table=False, text=None):
    if table: return 'table'
    if is_toc(p): return 'body'
    name=(p.style.name or '').casefold() if p.style else ''
    if name.startswith(('heading','заголовок','title','subtitle','название')): return 'heading'
    outline,_=first_attr([(p._p.pPr,'')]+list(style_chain(p.style,'pPr')),'outlineLvl')
    if outline is not None and outline in tuple(map(str,range(9))): return 'heading'
    if name.startswith(('caption','подпись')) or re.match(r'^\s*(рисунок|рис\.|таблица)\s+\d+\s*[.\-–:]',p.text,re.I): return 'caption'
    if normalize_title(text if text is not None else p.text) in COMMON_HEADINGS: return 'heading'
    return 'body'

def paragraph_walk(doc):
    for i,p in enumerate(doc.paragraphs,1): yield p,f'Абзац {i}',False
    seen=set()
    def walk_table(t,loc):
        for ri,row in enumerate(t.rows,1):
            for ci,cell in enumerate(row.cells,1):
                if cell._tc in seen: continue
                seen.add(cell._tc)
                base=f'{loc}, строка {ri}, ячейка {ci}'
                for pi,p in enumerate(cell.paragraphs,1): yield p,f'{base}, абзац {pi}',True
                for ti,child in enumerate(cell.tables,1): yield from walk_table(child,f'{base}, таблица {ti}')
    for i,t in enumerate(doc.tables,1): yield from walk_table(t,f'Таблица {i}')

def run_list(p):
    # Includes hyperlink runs, but excludes drawing/text-box internals and tracked deletions.
    for node in p._p.xpath('./w:r | ./w:hyperlink/w:r | ./w:fldSimple/w:r | ./w:ins/w:r'):
        yield Run(node,p)

def theme_fonts(doc):
    from lxml import etree
    for rel in doc.part.rels.values():
        if rel.reltype.endswith('/theme'):
            root=etree.fromstring(rel.target_part.blob)
            result={}
            for major in ('major','minor'):
                n=root.find('.//'+A(major+'Font')+'/'+A('latin'))
                if n is not None:
                    for suffix in ('Ascii','HAnsi'): result[major+suffix]=n.get('typeface')
            return result
    return {}

def font_name(chain,theme):
    for node,_ in chain:
        rf=node.find(W('rFonts')) if node is not None else None
        if rf is None: continue
        for key in ('asciiTheme','hAnsiTheme'):
            if rf.get(W(key)): return theme.get(rf.get(W(key)))
        for key in ('ascii','hAnsi','cs','eastAsia'):
            if rf.get(W(key)): return rf.get(W(key))
    return None

def set_word_paragraph(p,key,v):
    if key=='alignment':
        pp=p._p.get_or_add_pPr(); jc=pp.get_or_add_jc(); jc.set(W('val'),TO_XML[v])
    elif key=='line_spacing': p.paragraph_format.line_spacing=float(v)
    elif key=='first_line_indent_cm':
        pf=p.paragraph_format; pf.first_line_indent=Cm(v)
        ind=p._p.pPr.find(W('ind'))
        for k in ('firstLineChars','hangingChars'): ind.attrib.pop(W(k),None)
    else: raise ValueError('Не поддерживается изменение '+key)

def set_word_run(r,key,v):
    if key=='font_name':
        r.font.name=v; rf=r._r.get_or_add_rPr().get_or_add_rFonts()
        for k in ('asciiTheme','hAnsiTheme','eastAsiaTheme','cstheme','csTheme'): rf.attrib.pop(W(k),None)
        for k in ('ascii','hAnsi','eastAsia','cs'): rf.set(W(k),v)
    elif key=='font_size': r.font.size=Pt(v)
    elif key=='color': r.font.color.rgb=RGBColor.from_string(v)
    elif key in ('bold','italic'): setattr(r.font,key,v)
    else: raise ValueError('Не поддерживается изменение '+key)

def scan_word(raw):
    doc=Document(BytesIO(raw)); result=Scan(document=doc,format=".docx"); root=doc.styles.element
    dp=root.find('.//'+W('docDefaults')+'/'+W('pPrDefault')+'/'+W('pPr'))
    dr=root.find('.//'+W('docDefaults')+'/'+W('rPrDefault')+'/'+W('rPr'))
    theme=theme_fonts(doc)
    for p,loc,in_table in paragraph_walk(doc):
        runs=list(run_list(p)); text=''.join(r.text for r in runs)
        if not text.strip(): continue
        cat=category(p,in_table,text)
        if not in_table and not is_toc(p):
            result.structure_lines.append((loc,text))
            if cat=='heading': result.headings.append((loc,text))
        chain=[(p._p.pPr,'Прямое форматирование')]+list(style_chain(p.style,'pPr'))+[(dp,'Настройки документа')]
        al,origin=resolve_alignment(chain)
        line,lsource=first_attr(chain,'spacing','line'); rule,_=first_attr(chain,'spacing','lineRule')
        spacing=float(line)/240 if line is not None and rule in (None,'auto') else 1.0 if line is None else None
        indent=0.0
        for node,_ in chain:
            if node is None: continue
            ix=node.find(W('ind'))
            if ix is None: continue
            if ix.get(W('firstLineChars')) is not None or ix.get(W('hangingChars')) is not None: indent=None; break
            if ix.get(W('hanging')) is not None: indent=-float(ix.get(W('hanging')))*2.54/1440; break
            if ix.get(W('firstLine')) is not None: indent=float(ix.get(W('firstLine')))*2.54/1440; break
        result.items.append(Item(loc,cat,text,{'alignment':al,'line_spacing':spacing,'first_line_indent_cm':indent},lambda k,v,p=p:set_word_paragraph(p,k,v),provenance={'alignment':origin,'line_spacing':lsource}))
        for j,r in enumerate(runs,1):
            if not r.text.strip(): continue
            rc=[(r._r.rPr,'Прямое форматирование')]+list(style_chain(r.style,'rPr'))+list(style_chain(p.style,'rPr'))+[(dr,'Настройки документа')]
            sz,_=first_attr(rc,'sz'); rgb,_=first_attr(rc,'color'); bold,_=switch(rc,'b'); italic,_=switch(rc,'i')
            color=None
            for node,_ in rc:
                c=node.find(W('color')) if node is not None else None
                if c is not None:
                    val=c.get(W('val'))
                    if not c.get(W('themeColor')) and val and re.fullmatch('[0-9A-Fa-f]{6}',val): color=val.upper()
                    break
            if rgb is None and not any(node is not None and node.find(W('color')) is not None for node,_ in rc): color='000000'
            result.items.append(Item(f'{loc}, фрагмент {j}',cat,r.text,{'font_name':font_name(rc,theme),'font_size':float(sz)/2 if sz else None,'bold':bold,'italic':italic,'color':color},lambda k,v,r=r:set_word_run(r,k,v)))
    for i,s in enumerate(doc.sections,1):
        vals={k+'_cm':getattr(s,k).cm if getattr(s,k) is not None else None for k in ('page_width','page_height','left_margin','right_margin','top_margin','bottom_margin')}
        result.items.append(Item(f'Раздел {i}','page','',vals,lambda k,v,s=s:setattr(s,k[:-3],Cm(v))))
    result.warnings.append('Word: анализируются обычные абзацы, гиперссылки и таблицы. Колонтитулы, текстовые поля, сложное условное оформление таблиц, темы цвета и списки требуют ручной проверки. Номер абзаца не равен номеру страницы.')
    return result

def set_cell(c,k,v):
    font_fields={'font_name':'name','font_size':'size','bold':'bold','italic':'italic','color':'color'}
    if k in font_fields:
        f=copy(c.font); setattr(f,font_fields[k],Color(rgb='FF'+v) if k=='color' else v); c.font=f
    elif k in ('alignment','wrap_text'):
        a=copy(c.alignment); setattr(a,'horizontal' if k=='alignment' else k,v); c.alignment=a
    elif k=='number_format': c.number_format=v
    else: raise ValueError('Не поддерживается изменение '+k)

def scan_excel(raw):
    wb=load_workbook(BytesIO(raw)); result=Scan(document=wb,format=".xlsx")
    for sheet in wb.worksheets:
        # Only instantiated cells, not every coordinate in a possibly huge styled range.
        for c in sorted(sheet._cells.values(),key=lambda c:(c.row,c.column)):
            if c.value is None: continue
            f=c.font; rgb=f.color
            vals={'font_name':f.name,'font_size':f.sz,'bold':bool(f.b),'italic':bool(f.i),'color':rgb.rgb[-6:] if rgb and rgb.type=='rgb' else None,'alignment':c.alignment.horizontal or 'general','wrap_text':bool(c.alignment.wrap_text),'number_format':c.number_format}
            result.items.append(Item(f'{sheet.title}!{c.coordinate}','cell',str(c.value),vals,lambda k,v,c=c:set_cell(c,k,v)))
        result.items.append(Item(sheet.title,'page','',{k+'_margin_cm':getattr(sheet.page_margins,k)*2.54 for k in ('left','right','top','bottom')},lambda k,v,s=sheet:setattr(s.page_margins,k.split('_')[0],v/2.54)))
    result.warnings.append('Excel: анализируются заполненные ячейки и поля печати. Условное форматирование, темы цвета и графические объекты не вычисляются; некоторые сложные объекты Excel могут теряться при сохранении через openpyxl.')
    return result

def scan_pdf(raw):
    result=Scan(format=".pdf")
    with pymupdf.open(stream=raw,filetype='pdf') as pdf:
        for i,p in enumerate(pdf,1):
            result.items.append(Item(f'Страница {i}','page','',{'page_width_cm':p.rect.width*2.54/72,'page_height_cm':p.rect.height*2.54/72}))
            n=0
            for bi,b in enumerate(p.get_text('dict')['blocks'],1):
                for li,l in enumerate(b.get('lines',[]),1):
                    line_text=''.join(span['text'] for span in l['spans']).strip()
                    if line_text: result.structure_lines.append((f'Стр. {i}, блок {bi}, строка {li}',line_text))
                    for si,s in enumerate(l['spans'],1):
                        if not s['text'].strip(): continue
                        n+=1
                        vals={'font_name':s['font'],'font_size':s['size'],'bold':bool(s['flags']&16),'italic':bool(s['flags']&2),'color':f"{s['color']:06X}"}
                        result.items.append(Item(f'Стр. {i}, блок {bi}, строка {li}, фрагмент {si}','body',s['text'],vals,approximate={'font_name','font_size','bold','italic'}))
            if not n:
                result.structure_complete=False
                result.warnings.append(f'Страница {i}: нет текстового слоя; OCR не поддерживается.')
    result.warnings.append('PDF: выравнивание, поля и межстрочный интервал достоверно не определяются. Автоисправление PDF отключено.')
    return result

def scan_bytes(raw,ext):
    fn={'.docx':scan_word,'.xlsx':scan_excel,'.pdf':scan_pdf}.get(ext.lower())
    if not fn: raise ValueError('Поддерживаются DOCX, XLSX и PDF.')
    return fn(raw)
def scan_file(path):
    p=Path(path); return scan_bytes(p.read_bytes(),p.suffix)
