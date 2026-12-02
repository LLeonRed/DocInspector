"""Validate content types, without inventing or replacing user data."""
from collections import Counter, defaultdict
from datetime import date, datetime, time, timedelta
import re
from openpyxl.styles.numbers import is_date_format
from openpyxl.cell.cell import MergedCell

TYPES = {'number':'Число','text':'Текст','formula':'Формула','date':'Дата / время',
         'boolean':'Логическое значение','error':'Ошибка Excel','empty':'Пусто'}
ALLOWED = {k:v for k,v in TYPES.items() if k not in ('error','empty')}
NUMBER_RE = re.compile(r'[+\-−]?(?:\d+(?:[.,]\d+)?|\d{1,3}(?:[ \u00a0\u202f]\d{3})+(?:[.,]\d+)?|[.,]\d+)(?:[eE][+\-]?\d+)?\s*%?')

def word_type(text):
    text=text.strip()
    if not text:return 'empty'
    for fmt in ('%d.%m.%Y','%d/%m/%Y','%Y-%m-%d','%H:%M','%H:%M:%S'):
        try: datetime.strptime(text,fmt);return 'date'
        except ValueError: pass
    if NUMBER_RE.fullmatch(text):return 'number'
    return 'text'

def excel_type(cell):
    v=cell.value
    if v is None or isinstance(v,str) and not v.strip():return 'empty'
    if cell.data_type=='f':return 'formula'
    if cell.data_type=='e':return 'error'
    if isinstance(v,bool):return 'boolean'
    if isinstance(v,(datetime,date,time,timedelta)):return 'date'
    if isinstance(v,(int,float)):return 'number'
    return 'text'

def records(scan):
    """location -> (type, full text, column group or None, row, numeric format hint)."""
    out={}
    if scan.format=='.xlsx':
        for sheet in scan.document.worksheets:
            for c in sheet._cells.values():
                if isinstance(c,MergedCell):continue
                typ=excel_type(c)
                # Explicit numeric format (not General or literal text); strip quoted literals.
                fmt=re.sub(r'"[^"]*"|\\.', '', c.number_format or 'General')
                hint='date' if is_date_format(c.number_format) else 'number' if re.search(r'[0#?]',fmt) else None
                out[f'{sheet.title}!{c.coordinate}']=(typ,'' if c.value is None else str(c.value),(sheet.title,c.column),c.row,hint)
    elif scan.format=='.docx':
        from documents import paragraph_walk, run_list
        cells=defaultdict(list)
        for p,loc,in_table in paragraph_walk(scan.document):
            text=''.join(r.text for r in run_list(p))
            if in_table:cells[loc.rsplit(', абзац ',1)[0]].append(text)
            else:out[loc]=(word_type(text),text,None,0,None)
        for loc,parts in cells.items():
            text='\n'.join(parts).strip();match=re.fullmatch(r'(.+), строка (\d+), ячейка (\d+)',loc)
            group=(match[1],int(match[3])) if match else None
            out[loc]=(word_type(text),text,group,int(match[2]) if match else 0,None)
    return out

def infer_data(scan):
    # Compare exact cells, not literal values. Ordinary prose may differ freely.
    return [{'location':loc,'type':typ} for loc,(typ,text,group,row,hint) in records(scan).items()
            if typ in ALLOWED and (group is not None or typ in ('number','date'))]

def evaluate_data(scan,profile):
    if scan.format not in ('.docx','.xlsx'):return []
    data=records(scan);findings=[];explicit=set()
    def add(loc,prop,expected,actual,status,text,source):
        findings.append(dict(location=loc,category='data',property=prop,expected=expected,actual=actual,status=status,text=text[:180],source=source))
    for rule in profile.get('data_rules',[]):
        loc,want=rule['location'],rule['type'];explicit.add(loc)
        typ,text,*_=data.get(loc,('empty','',None,0,None))
        add(loc,'data_type',TYPES[want],TYPES[typ] if typ==want or not text else f'{TYPES[typ]}: {text[:80]}','pass' if typ==want else 'error',text,'Правило типа данных. Значение следует исправить вручную; исходное число или формулу программа не угадывает.')
    if profile.get('detect_data'):
        groups=defaultdict(list)
        for loc,(typ,text,group,row,hint) in data.items():
            if typ=='error':add(loc,'excel_error','Без ошибки Excel',text,'error',text,'В ячейке хранится значение ошибки Excel. Формулы не пересчитываются.')
            if group is not None and typ!='empty':groups[group].append((loc,typ,text,row,hint))
        for entries in groups.values():
            entries.sort(key=lambda x:x[3]);counts=Counter(t for _,t,_,_,_ in entries if t in ('number','date','formula'))
            if not counts:continue
            dominant,n=counts.most_common(1)[0]
            # At least two matching entries and a majority after leading text headers.
            # Treat only the first textual row as a possible header, not all
            # text before the first valid numeric value.
            tail=entries[1:] if entries[0][1]=='text' else entries
            start=tail[0][3] if tail else entries[0][3]
            for loc,typ,text,row,hint in entries:
                if loc in explicit or typ!='text':continue
                if row>=start and (n>=2 and n>len(tail)/2 or hint in ('number','date') and n>=1):
                    add(loc,'data_type',TYPES[hint or dominant],f'{TYPES[typ]}: {text[:80]}','warning',text,'Вероятное несоответствие типу столбца. Без явного правила это только предупреждение; проверьте вручную.')
    for loc,(typ,text,*_) in data.items():
        if not text or typ=='formula':continue
        for word in profile.get('forbidden_words',[]):
            if re.search(r'(?<!\w)'+re.escape(word)+r'(?!\w)',text,re.I):
                add(loc,'forbidden_word','Без выражения: '+word,word,'error',text,'Выражение запрещено пользовательским правилом. Автоматическая замена отключена.')
    return findings
