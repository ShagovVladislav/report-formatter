import argparse
import sys
from pathlib import Path

from .engine import process,write_report


def main(argv=None):
    if hasattr(sys.stdout,'reconfigure'):sys.stdout.reconfigure(encoding='utf-8')
    if hasattr(sys.stderr,'reconfigure'):sys.stderr.reconfigure(encoding='utf-8')
    parser=argparse.ArgumentParser(description='Проверка DOCX и сборка отчётов из Markdown.')
    sub=parser.add_subparsers(dest='command')
    sub.add_parser('gui',help='Открыть окно программы')
    web=sub.add_parser('web',help='Открыть локальное веб-приложение')
    web.add_argument('--port',type=int,default=8765)
    web.add_argument('--no-browser',action='store_true')
    for mode in ['check','fix','build']:
        p=sub.add_parser(mode)
        p.add_argument('input',type=Path);p.add_argument('--rules',type=Path)
        p.add_argument('--report',type=Path)
        if mode!='check':
            p.add_argument('-o','--output',type=Path,required=True)
            p.add_argument('--overwrite',action='store_true',help='Заменить существующий выходной файл (исходник никогда не перезаписывается)')
            p.add_argument('--word',action='store_true',help='Обновить содержание в установленном Microsoft Word')
            p.add_argument('--pdf',action='store_true',help='При обновлении Word сохранить PDF')
        if mode=='build':
            p.add_argument('--sources',type=Path);p.add_argument('--no-cover',action='store_true')
    args=parser.parse_args(argv)
    if args.command in (None,'web'):
        from .web import launch
        launch(getattr(args,'port',8765),not getattr(args,'no_browser',False));return 0
    if args.command=='gui':
        from .gui import launch
        launch();return 0
    try:
        if args.command=='build':
            from .markdown import build_markdown
            result=build_markdown(args.input,args.output,args.rules,args.sources,not args.no_cover,args.overwrite)
        else:
            result=process(args.input,getattr(args,'output',None),args.rules,getattr(args,'overwrite',False))
        word_failed=False
        if getattr(args,'word',False) or getattr(args,'pdf',False):
            try:
                from .word import refresh_word
                refresh_word(args.output,getattr(args,'pdf',False),args.rules);result['word_refreshed']=True
                checked=process(args.output,rules_path=args.rules)
                result.update(remaining=checked['issues'],needs_fixes=checked['needs_fixes'],errors=checked['errors'])
                for key in ['remaining','issues']:
                    result[key]=[i for i in result.get(key,[]) if i['code']!='fields']
            except Exception as e:
                word_failed=True
                print('Word:',e,file=sys.stderr)
                result.setdefault('remaining',[]).append({'kind':'warning','code':'word','message':str(e),'location':''})
        report=args.report or (getattr(args,'output',None) or args.input).with_name((getattr(args,'output',None) or args.input).stem+'_проверка')
        html=write_report(result,report)
        print(f"Осталось формальных правок: {result['needs_fixes']}; ошибок: {result['errors']}.")
        if result['output']:print('DOCX:',result['output'])
        print('Отчёт проверки:',html)
        return 2 if result['errors'] or word_failed else 1 if args.command=='check' and result['needs_fixes'] else 0
    except Exception as error:
        print('Ошибка:',error,file=sys.stderr);return 2
