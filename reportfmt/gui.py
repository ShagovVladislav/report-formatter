import os
import queue
import threading
import tkinter as tk
from pathlib import Path
from tkinter import filedialog,messagebox,ttk

from .engine import ROOT,process,write_report,default_rules_path


def launch():
    root=tk.Tk();root.title('Оформление отчётов');root.geometry('870x650');root.minsize(760,560)
    frame=ttk.Frame(root,padding=20);frame.pack(fill='both',expand=True)
    file=tk.StringVar();sources=tk.StringVar();rules=tk.StringVar(value=str(default_rules_path()))
    directory=tk.StringVar(value=str(ROOT/'output'));cover=tk.BooleanVar(value=True)
    word=tk.BooleanVar(value=False);pdf=tk.BooleanVar(value=False)
    messages=queue.Queue();buttons=[];last_output=[None];last_report=[None]
    ttk.Label(frame,text='Проверка и оформление отчётов',font=('Segoe UI',18,'bold')).pack(anchor='w')
    ttk.Label(frame,text='DOCX → проверка / исправление     •     Markdown → готовый DOCX').pack(anchor='w',pady=(4,16))

    def row(label,var,picker):
        line=ttk.Frame(frame);line.pack(fill='x',pady=4)
        ttk.Label(line,text=label,width=19).pack(side='left')
        ttk.Entry(line,textvariable=var).pack(side='left',fill='x',expand=True,padx=6)
        ttk.Button(line,text='Выбрать',command=lambda:var.set(picker() or var.get())).pack(side='left')
    row('Отчёт DOCX / MD',file,lambda:filedialog.askopenfilename(filetypes=[('Отчёты','*.docx *.md *.markdown')]))
    row('Источники для MD',sources,lambda:filedialog.askopenfilename(filetypes=[('Источники JSON','*.json')]))
    row('Правила оформления',rules,lambda:filedialog.askopenfilename(filetypes=[('Правила JSON','*.json')]))
    row('Папка результата',directory,lambda:filedialog.askdirectory())
    opts=ttk.Frame(frame);opts.pack(fill='x',pady=12)
    ttk.Checkbutton(opts,text='Титульный лист для Markdown',variable=cover).pack(anchor='w')
    ttk.Checkbutton(opts,text='Обновить содержание через Microsoft Word',variable=word).pack(anchor='w')
    ttk.Checkbutton(opts,text='Также сохранить PDF через Word',variable=pdf).pack(anchor='w')
    status=tk.StringVar(value='Исходные файлы сохраняются. Результат создаётся отдельно.')
    ttk.Label(frame,textvariable=status,wraplength=790).pack(anchor='w',pady=8)
    action=ttk.Frame(frame);action.pack(fill='x',pady=4)
    log=tk.Text(frame,height=10,wrap='word',font=('Segoe UI',10));log.pack(fill='both',expand=True,pady=(12,0))

    def start(mode):
        source=Path(file.get());target_dir=Path(directory.get());config=rules.get()
        ref=sources.get() or None;use_cover=cover.get();use_word=word.get() or pdf.get();use_pdf=pdf.get()
        if not source.is_file():messagebox.showerror('Нет файла','Выберите существующий отчёт.');return
        if mode=='build' and source.suffix.lower() not in ('.md','.markdown'):
            messagebox.showerror('Нужен Markdown','Выберите файл .md.');return
        if mode!='build' and source.suffix.lower()!='.docx':
            messagebox.showerror('Нужен DOCX','Для Markdown используйте «Собрать из Markdown».');return
        target_dir.mkdir(parents=True,exist_ok=True)
        output=target_dir/(source.stem+'_оформлено.docx')
        # A new suffix is chosen rather than silently replacing a previous result.
        n=2
        while output.exists():output=target_dir/f'{source.stem}_оформлено_{n}.docx';n+=1
        for b in buttons:b.configure(state='disabled')
        status.set('Выполняется…');log.delete('1.0','end')

        def worker():
            try:
                if mode=='build':
                    from .markdown import build_markdown
                    result=build_markdown(source,output,config,ref,use_cover)
                else:result=process(source,None if mode=='check' else output,config)
                if mode!='check' and use_word:
                    try:
                        from .word import refresh_word
                        refresh_word(output,use_pdf,config);result['word_refreshed']=True
                        checked=process(output,rules_path=config)
                        result.update(remaining=[i for i in checked['issues'] if i['code']!='fields'],
                                      needs_fixes=checked['needs_fixes'],errors=checked['errors'])
                    except Exception as e:
                        issue={'kind':'warning','code':'word','message':str(e),'location':''}
                        result['issues'].append(issue);result.setdefault('remaining',[]).append(issue)
                        result['word_failed']=True
                report=write_report(result,target_dir/(output.stem+'_проверка'))
                messages.put(('done',result,report))
            except Exception as e:messages.put(('error',str(e)))
        threading.Thread(target=worker,daemon=True).start()

    for text,mode in [('Проверить DOCX','check'),('Исправить DOCX','fix'),('Собрать из Markdown','build')]:
        b=ttk.Button(action,text=text,command=lambda m=mode:start(m));b.pack(side='left',padx=(0,8));buttons.append(b)
    def open_path(value):
        if value and Path(value).exists():os.startfile(str(value))
    ttk.Button(action,text='Открыть результат',command=lambda:open_path(last_output[0])).pack(side='left',padx=4)
    ttk.Button(frame,text='Открыть подробный отчёт проверки',command=lambda:open_path(last_report[0])).pack(anchor='w',pady=6)

    def poll():
        try:
            while True:
                msg=messages.get_nowait()
                for b in buttons:b.configure(state='normal')
                if msg[0]=='error':status.set('Не выполнено.');messagebox.showerror('Ошибка',msg[1]);continue
                _,result,report=msg;last_output[0]=result['output'];last_report[0]=report
                status.set(f"Готово. Формальных замечаний: {result['needs_fixes']}; ошибок: {result['errors']}. Нужен просмотр страниц.")
                if result.get('word_failed'):status.set('DOCX сохранён, но обновить содержание / PDF через Word не удалось. См. сообщение ниже.')
                if result['output']:log.insert('end','DOCX: '+result['output']+'\n\n')
                for i in result.get('remaining',result['issues']):log.insert('end',f"[{i['kind']}] {i['message']}\n")
        except queue.Empty:pass
        root.after(100,poll)
    poll();root.mainloop()
