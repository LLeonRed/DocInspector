import argparse, json
from pathlib import Path
from engine import check,fix,sample_snapshot,next_output
from rules import save_json, without_structure

def main():
    p=argparse.ArgumentParser(description='DocInspector v1.4');p.add_argument('document',nargs='?');g=p.add_mutually_exclusive_group();g.add_argument('--profile');g.add_argument('--sample');p.add_argument('--fix',nargs='?',const='AUTO',metavar='DESTINATION');p.add_argument('--save-profile');p.add_argument('--output',default='report.json');a=p.parse_args()
    if not a.document:
        from gui import launch
        launch();return 0
    try:
        notes=[]
        if a.sample:
            if Path(a.sample).resolve()==Path(a.document).resolve():raise ValueError('Образец и работа должны быть разными файлами.')
            if Path(a.sample).suffix.lower()!=Path(a.document).suffix.lower():raise ValueError('Образец должен быть того же формата.')
            snap=sample_snapshot(a.sample);profile=snap['profile'];notes=snap['notes']
        elif a.profile:profile=without_structure(json.loads(Path(a.profile).read_text(encoding='utf-8-sig')))
        else:raise ValueError('Укажите --profile или --sample.')
        if a.save_profile:save_json(a.save_profile,profile)
        result=fix(a.document,next_output(a.document) if a.fix=='AUTO' else a.fix,profile) if a.fix else check(a.document,profile)
        result['warnings'].extend(notes);save_json(a.output,result);print(json.dumps(result['summary'],ensure_ascii=False))
        if 'fix' in result:print('Копия:',result['fix']['output'])
        return 1 if any(result['summary'].get(k) for k in ('error','warning','unknown')) else 0
    except Exception as e:print('Ошибка:',e);return 2
if __name__=='__main__':raise SystemExit(main())
