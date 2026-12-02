"""Deterministic extraction, checking and safe formatting of a separate copy."""
from collections import Counter, defaultdict
from pathlib import Path
import hashlib, os, re, tempfile
from documents import scan_bytes, scan_file
from rules import clean, for_format, CATEGORIES, LABELS, display
from structure import normalize_title, unique_titles
from data_checks import infer_data, evaluate_data

def equal(key,a,b):
    if a is None or b is None: return a is b
    if key=='font_name':
        def norm(s): return re.sub(r'[^\w]','',re.sub(r'(?i)([- ,]?(bolditalic|bold|italic|regular|psmt|mt))+$','',re.sub(r'^[A-Z]{6}\+','',s)).casefold())
        return norm(a)==norm(b)
    if key=='color': return a.upper()==b.upper()
    if isinstance(a,bool) or isinstance(b,bool): return type(a)==type(b) and a==b
    if isinstance(a,(int,float)) and isinstance(b,(int,float)):
        return abs(a-b)<=(0.05 if key.endswith('_cm') else 0.1 if key=='font_size' else 0.01)
    return a==b

def infer(scan):
    counters=defaultdict(Counter); notes=[]
    for item in scan.items:
        for k,v in item.values.items():
            if v is None or k not in CATEGORIES[item.category][1]: continue
            if isinstance(v,float): v=round(v,3)
            # Alignment is counted once per paragraph, not per run or line.
            counters[item.category,k][v]+=max(1,len(item.text)) if k in ('font_name','font_size','bold','italic','color') else 1
    profile={'rules':{},'required_sections':unique_titles(t for _,t in scan.headings),'require_heading':bool(scan.headings)}
    for (cat,k),counter in counters.items():
        top=counter.most_common(); v,n=top[0]; label=f'{CATEGORIES[cat][0]} / {LABELS[k]}'
        if len(top)>1:
            evidence=', '.join(f'{display(k,x)}: {c}' for x,c in top)
            # Do not silently choose an arbitrary value when competing styles tie.
            if top[1][1]==n:
                notes.append(f'{label}: нет однозначного значения ({evidence}). Правило отключено.'); continue
            notes.append(f'{label}: выбрано {display(k,v)} ({evidence}). Проверьте неоднородный образец.')
        profile['rules'].setdefault(cat,{})[k]=v
    if profile['required_sections']:
        notes.append('Из образца извлечены названия заголовков и разделов. Удалите из списка необязательные или зависящие от темы названия.')
    profile['data_rules']=infer_data(scan)
    profile['detect_data']=scan.format in ('.docx','.xlsx')
    if profile['data_rules']: notes.append('Типы данных извлечены по адресам ячеек и числовых абзацев. Проверьте правила, если расположение данных в работе отличается от образца.')
    if scan.format=='.pdf': notes.append('PDF: названия обязательных разделов укажите вручную; надёжного извлечения заголовков из образца нет.')
    return clean(profile),notes

def alignment_rows(scan):
    return [{'location':i.location,'category':i.category,'value':i.values['alignment'],'source':i.provenance.get('alignment','Явное свойство ячейки или значение по умолчанию'),'text':i.text[:180]} for i in scan.items if 'alignment' in i.values]

def sample_snapshot(path,previous=None):
    p=Path(path).expanduser().resolve(); raw=p.read_bytes(); token=(str(p),hashlib.sha256(raw).hexdigest())
    if previous==token: return None
    scan=scan_bytes(raw,p.suffix)
    try:
        profile,notes=infer(scan)
        if not profile['rules'] and not profile['required_sections'] and not profile['require_heading']: raise ValueError('Не удалось извлечь параметры образца.')
        return {'token':token,'profile':profile,'notes':notes+scan.warnings,'mixed':[n for n in notes if 'неоднородный образец' in n or 'нет однозначного значения' in n],'alignment':alignment_rows(scan)}
    finally: scan.close()

def evaluate(scan,profile):
    findings=[]; seen=set(); operations=[]
    for item in scan.items:
        for k,want in profile['rules'].get(item.category,{}).items():
            if k not in item.values: continue
            seen.add((item.category,k)); actual=item.values[k]
            status='unknown' if actual is None else ('approximate_pass' if equal(k,actual,want) else 'warning') if k in item.approximate else ('pass' if equal(k,actual,want) else 'error')
            f={'location':item.location,'category':item.category,'property':k,'expected':want,'actual':actual,'status':status,'text':item.text[:180],'source':item.provenance.get(k,'')}
            findings.append(f)
            if status in ('error','unknown') and item.change: operations.append((item,k,want,f))
    existing_categories = {item.category for item in scan.items}
    for cat,props in profile['rules'].items():
        # A formatting rule is conditional on an optional element existing.
        # Presence is checked separately by explicit structural requirements.
        if cat in {'heading','caption','table'} and cat not in existing_categories: continue
        for k,want in props.items():
            if (cat,k) not in seen: findings.append(dict(location='Документ',category=cat,property=k,expected=want,actual=None,status='unknown',text='Нет подходящих элементов или параметр не поддерживается.',source=''))
    # Match whole heading paragraphs, never arbitrary words/runs or table cells.
    headings={normalize_title(text):(loc,text) for loc,text in scan.headings}
    lines={normalize_title(text):(loc,text) for loc,text in scan.structure_lines}
    missing=[]
    def structural(prop,expected,actual,status,location,text,source):
        findings.append(dict(location=location,category='structure',property=prop,expected=expected,actual=actual,status=status,text=text,source=source))
        if status=='error': missing.append(expected)
    if profile.get('require_heading'):
        if scan.headings:
            loc,text=scan.headings[0]
            structural('required_heading','Хотя бы один заголовок','Есть','pass',loc,text,'Заголовок найден.')
        else:
            structural('required_heading','Хотя бы один заголовок','Отсутствует','error','Документ','Не найден ни один заголовок.','Нужна ручная проверка: создайте заголовок или назначьте стиль заголовка Word.')
    for section in profile['required_sections']:
        key=normalize_title(section)
        if key in headings:
            loc,text=headings[key]
            structural('required_section',section,text,'pass',loc,text,'Найден заголовок раздела.')
        elif key in lines:
            loc,text=lines[key]
            if scan.format=='.pdf':
                structural('required_section',section,text,'warning',loc,text,'Строка найдена, но PDF не позволяет достоверно подтвердить, что это заголовок раздела.')
            else:
                structural('required_section',section,text,'error',loc,text,'Текст найден отдельным абзацем, но не распознан как заголовок. Назначьте стиль заголовка Word.')
        elif scan.format=='.pdf' and not scan.structure_complete:
            structural('required_section',section,None,'unknown','Документ','','Нет полного текстового слоя PDF; отсутствие раздела не подтверждено.')
        else:
            structural('required_section',section,'Отсутствует','error','Документ','Обязательный раздел не найден.','Требуется ручное добавление раздела; содержание автоматически не создаётся.')
    data_findings=evaluate_data(scan,profile); findings.extend(data_findings)
    data_errors=sum(f['status']=='error' for f in data_findings)
    counts=Counter(f['status'] for f in findings); exact=counts['pass']+counts['error']
    score=round(100*counts['pass']/exact,1) if exact else None
    if counts['error'] and score==100: score=99.9
    warnings=list(scan.warnings)
    if data_errors: warnings.append('Ошибки данных исправляются вручную: программа не угадывает значения и не заменяет текст или формулы.')
    if missing: warnings.append('Ошибки структуры (не исправляются автоматически): '+ '; '.join(dict.fromkeys(missing))+'.')
    return {'summary':{'score':score,**dict(counts),'structure_errors':len(missing),'data_errors':data_errors},'findings':findings,'warnings':warnings,'alignment':alignment_rows(scan),'profile_used':profile},operations

def check(path,profile):
    p=Path(path); profile=for_format(profile,p.suffix.lower()); require_rules(profile)
    scan=scan_file(p)
    try: return evaluate(scan,profile)[0]
    finally: scan.close()

def require_rules(profile):
    if not profile['rules'] and not profile['required_sections'] and not profile.get('require_heading') and not profile.get('data_rules') and not profile.get('detect_data') and not profile.get('forbidden_words'): raise ValueError('Нет включённых правил для этого формата. Выберите подходящий образец или включите параметры.')

def next_output(source):
    source=Path(source); p=source.with_name(source.stem+'_fixed'+source.suffix); i=2
    while p.exists(): p=source.with_name(f'{source.stem}_fixed_{i}{source.suffix}'); i+=1
    return p

def fix(source,destination,profile):
    source,destination=Path(source).resolve(),Path(destination).resolve()
    if source==destination or destination.exists(): raise ValueError('Выберите новый путь: перезапись файлов отключена.')
    ext=source.suffix.lower()
    if ext not in ('.docx','.xlsx'): raise ValueError('Автоисправление доступно только для DOCX и XLSX.')
    if destination.suffix.lower()!=ext: raise ValueError('Расширения файлов должны совпадать.')
    profile=for_format(profile,ext); require_rules(profile); scan=scan_file(source); tmp=None
    try:
        before,operations=evaluate(scan,profile); failed=[]
        for item,k,v,f in operations:
            try: item.change(k,v)
            except Exception as e: failed.append(f'{item.location}: {LABELS[k]}: {e}')
        fd,tmp=tempfile.mkstemp(suffix=ext,dir=destination.parent); os.close(fd)
        scan.document.save(tmp)
        after=check(tmp,profile)
        # Never overwrite an existing destination, including races. On Windows rename is no-replace.
        try: os.link(tmp,destination)
        except OSError:
            # Some filesystems disallow hard links. Reserve the path exclusively before replacing it.
            with destination.open('xb'): pass
            try: os.replace(tmp,destination); tmp=None
            except BaseException:
                destination.unlink(missing_ok=True); raise
        pass_keys={(f['location'],f['property'],str(f['expected'])) for f in after['findings'] if f['status']=='pass'}
        errors={(f['location'],f['property'],str(f['expected'])) for f in before['findings'] if f['status']=='error'}
        unknown={(f['location'],f['property'],str(f['expected'])) for f in before['findings'] if f['status']=='unknown'}
        after['fix']={'output':str(destination),'before':before['summary'],'fixed':len(errors&pass_keys),'resolved_unknown':len(unknown&pass_keys),'failed_operations':failed,'remaining_errors':after['summary'].get('error',0)}
        after['warnings'].extend(failed); return after
    finally:
        scan.close()
        if tmp: Path(tmp).unlink(missing_ok=True)
