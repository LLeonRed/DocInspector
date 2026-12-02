"""One profile schema shared by UI, CLI, scanner and formatter."""
from copy import deepcopy
from pathlib import Path
import json, math, re

ALIGN = {'left':'По левому краю','right':'По правому краю','center':'По центру','justify':'По ширине','distributed':'Распределённое','general':'Автоматически','fill':'Заполнение','centerContinuous':'По центру выделения','justifyMedium':'По ширине (кашиды средние)','justifyHigh':'По ширине (кашиды длинные)','justifyLow':'По ширине (кашиды короткие)','thaiJustify':'Тайское распределение'}
WORD_ALIGN = ('left','right','center','justify','distributed','justifyMedium','justifyHigh','justifyLow','thaiJustify')
CELL_ALIGN = ('left','right','center','justify','distributed','general','fill','centerContinuous')
LABELS = {'font_name':'Шрифт','font_size':'Размер, пт','alignment':'Выравнивание','line_spacing':'Межстрочный интервал','first_line_indent_cm':'Абзацный отступ, см','bold':'Полужирный','italic':'Курсив','color':'Цвет RGB','page_width_cm':'Ширина, см','page_height_cm':'Высота, см','left_margin_cm':'Левое поле, см','right_margin_cm':'Правое поле, см','top_margin_cm':'Верхнее поле, см','bottom_margin_cm':'Нижнее поле, см','number_format':'Формат числа','wrap_text':'Перенос текста','required_section':'Обязательный раздел','required_heading':'Наличие заголовка','data_type':'Тип данных','forbidden_word':'Запрещённое выражение','excel_error':'Ошибка значения Excel'}
TEXT = ('font_name','font_size','alignment','line_spacing','first_line_indent_cm','bold','italic','color')
CELL = ('font_name','font_size','alignment','bold','italic','color','wrap_text','number_format')
PAGE = ('page_width_cm','page_height_cm','left_margin_cm','right_margin_cm','top_margin_cm','bottom_margin_cm')
CATEGORIES = {'body':('Основной текст',TEXT),'heading':('Заголовки',TEXT),'caption':('Подписи',TEXT),'table':('Таблицы Word',TEXT),'cell':('Ячейки Excel',CELL),'page':('Страница',PAGE)}
BOOL = {'bold','italic','wrap_text'}
NUM = {'font_size','line_spacing',*PAGE,'first_line_indent_cm'}
NUMBER = {'General':'Общий (General)','0':'Целое число (0)','0.00':'Два знака (0.00)','0%':'Проценты (0%)','0.00%':'Проценты (0.00%)','@':'Текст (@)'}
FORMAT_CATS = {'.docx':{'body','heading','caption','table','page'},'.xlsx':{'cell','page'},'.pdf':{'body','page'}}
BASE = dict(font_name='Times New Roman',font_size=14,alignment='justify',line_spacing=1.5,first_line_indent_cm=1.25,bold=False,italic=False,color='000000')
DEFAULT = {'body':BASE,'heading':dict(BASE,alignment='center',first_line_indent_cm=0,bold=True),'caption':dict(BASE,font_size=12,alignment='center',line_spacing=1,first_line_indent_cm=0),'table':dict(BASE,font_size=12,alignment='center',line_spacing=1,first_line_indent_cm=0),'cell':dict(font_name='Times New Roman',font_size=12,alignment='center',bold=False,italic=False,color='000000',wrap_text=True),'page':dict(zip(PAGE,(21,29.7,3,1.5,2,2)))}

def defaults(): return {'rules':deepcopy(DEFAULT),'required_sections':[],'require_heading':False,'data_rules':[],'detect_data':True,'forbidden_words':[]}
def choices(cat,key):
    if key in BOOL: return {True:'Да',False:'Нет'}
    if key=='alignment': return {x:ALIGN[x] for x in (CELL_ALIGN if cat=='cell' else WORD_ALIGN)}
    return {}
def display(key,value):
    if value is None: return 'Не определено'
    if isinstance(value,bool): return 'Да' if value else 'Нет'
    if key=='alignment': return ALIGN.get(value,str(value))
    if key=='number_format': return NUMBER.get(value,str(value))
    if isinstance(value,float): return f'{value:.4f}'.rstrip('0').rstrip('.').replace('.',',')
    return str(value)
def clean(profile):
    if not isinstance(profile,dict) or not isinstance(profile.get('rules'),dict): raise ValueError('Профиль должен содержать объект rules.')
    out={}
    for cat, props in profile['rules'].items():
        if cat not in CATEGORIES or not isinstance(props,dict): raise ValueError(f'Некорректная категория {cat}.')
        for k,v in props.items():
            if k not in CATEGORIES[cat][1]: raise ValueError(f'Неизвестный параметр {cat}.{k}')
            if k in NUM:
                if isinstance(v,bool) or not isinstance(v,(int,float)) or not math.isfinite(v): raise ValueError(f'{LABELS[k]}: требуется число.')
                if k in {'font_size','line_spacing','page_width_cm','page_height_cm'} and v<=0 or k in PAGE and v<0: raise ValueError(f'{LABELS[k]}: недопустимое число.')
            elif k in BOOL:
                if not isinstance(v,bool): raise ValueError(f'{LABELS[k]}: выберите Да или Нет.')
            elif k=='alignment':
                if v not in choices(cat,k): raise ValueError(f'{CATEGORIES[cat][0]}: неизвестное выравнивание.')
            elif not isinstance(v,str) or not v.strip(): raise ValueError(f'{LABELS[k]}: укажите значение.')
            elif k=='color':
                v=v.lstrip('#').upper()
                if not re.fullmatch('[0-9A-F]{6}',v): raise ValueError('Цвет: шесть цифр RGB, например 000000.')
            out.setdefault(cat,{})[k]=v
    sections=profile.get('required_sections',[])
    if not isinstance(sections,list) or any(not isinstance(x,str) or not x.strip() for x in sections): raise ValueError('Обязательные разделы должны быть непустыми строками.')
    require_heading=profile.get('require_heading',False)
    if not isinstance(require_heading,bool): raise ValueError('Наличие заголовка: выберите Да или Нет.')
    from structure import unique_titles
    from data_checks import ALLOWED
    data_rules=profile.get('data_rules',[])
    if not isinstance(data_rules,list): raise ValueError('Правила данных должны быть списком.')
    locations=set(); data=[]
    for rule in data_rules:
        if not isinstance(rule,dict) or not isinstance(rule.get('location'),str) or not rule['location'].strip() or rule.get('type') not in ALLOWED: raise ValueError('Некорректное правило типа данных.')
        loc=rule['location'].strip()
        if loc in locations: raise ValueError('Повтор правила данных: '+loc)
        locations.add(loc);data.append({'location':loc,'type':rule['type']})
    detect=profile.get('detect_data',False); words=profile.get('forbidden_words',[])
    if not isinstance(detect,bool) or not isinstance(words,list) or any(not isinstance(w,str) or not w.strip() for w in words): raise ValueError('Некорректные настройки проверки данных.')
    return {'rules':out,'required_sections':unique_titles(sections),'require_heading':require_heading,'data_rules':data,'detect_data':detect,'forbidden_words':list(dict.fromkeys(w.strip() for w in words))}
def for_format(profile,ext):
    profile=clean(profile); cats=FORMAT_CATS.get(ext)
    if cats is None: raise ValueError('Поддерживаются DOCX, XLSX и PDF.')
    profile['rules']={c:p for c,p in profile['rules'].items() if c in cats}
    if ext=='.pdf':
        profile.update(data_rules=[],detect_data=False,forbidden_words=[])
    if ext!='.docx': profile['require_heading']=False
    if ext=='.xlsx':
        profile['rules']['page']={k:v for k,v in profile['rules'].get('page',{}).items() if 'margin' in k}
        profile['required_sections']=[]
    profile['rules']={c:p for c,p in profile['rules'].items() if p}
    return profile
def save_json(path,value): Path(path).write_text(json.dumps(value,ensure_ascii=False,indent=2),encoding='utf-8')


def without_structure(profile):
    """Parameter-only mode: even imported legacy profiles cannot demand sections."""
    p = clean(profile)
    p['required_sections'] = []
    p['require_heading'] = False
    return p
