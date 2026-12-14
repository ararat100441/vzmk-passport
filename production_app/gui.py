import os,subprocess,sys,time,traceback
from pathlib import Path
from uuid import uuid4
from datetime import date, datetime
from dataclasses import replace
from copy import deepcopy
import tkinter as tk
from tkinter import ttk,filedialog,messagebox,simpledialog
from .storage import digest,local_root,read,save,sha,Stop
from . import model,core,akz_presets,VERSION
from .external_open import open_external
from .owner_control import statement_for
from .project_visibility import closed_projects,current_visibility,save_settings,set_closed
from .real_forms import DOC_FIELD_LABELS, UZK_COLUMNS, UZK_HEADERS


# Visual-only palette for the accepted engineering desktop layout.
# No project, Office, registry, or transaction code is used here.
GUI_BACKGROUND='#F7F9FC'
GUI_SURFACE='#FFFFFF'
GUI_PRIMARY='#183B63'
GUI_TEXT='#182A3A'
GUI_MUTED='#64748B'
GUI_BORDER='#D9E1EA'


def apply_visual_theme(root):
    """Style the existing Tkinter widgets without changing any callbacks."""
    root.configure(background=GUI_BACKGROUND)
    style=ttk.Style(root)
    style.theme_use('clam')
    style.configure('TFrame',background=GUI_BACKGROUND)
    style.configure('TLabel',background=GUI_BACKGROUND,foreground=GUI_TEXT,
                    font=('Segoe UI',10))
    style.configure('TButton',font=('Segoe UI',10),padding=(12,7),
                    background=GUI_SURFACE,foreground=GUI_PRIMARY,
                    borderwidth=1,bordercolor=GUI_BORDER,focuscolor=GUI_PRIMARY)
    style.map('TButton',
              background=[('disabled','#EDF1F6'),('pressed','#E0EAF4'),
                          ('active','#EEF4FA')],
              foreground=[('disabled','#8795A5')])
    style.configure('Accent.TButton',font=('Segoe UI Semibold',11),
                    padding=(14,11),background=GUI_PRIMARY,
                    foreground=GUI_SURFACE,borderwidth=1,
                    bordercolor=GUI_PRIMARY,focuscolor=GUI_PRIMARY)
    style.map('Accent.TButton',
              background=[('disabled','#9CAEC2'),('pressed','#102C49'),
                          ('active','#27547F')],
              foreground=[('disabled','#F7F9FC'),('active',GUI_SURFACE)])
    style.configure('TEntry',font=('Segoe UI',10),padding=(7,5),
                    fieldbackground=GUI_SURFACE,foreground=GUI_TEXT,
                    bordercolor=GUI_BORDER)
    style.configure('TCombobox',font=('Segoe UI',10),padding=(7,5),
                    fieldbackground=GUI_SURFACE,background=GUI_SURFACE,
                    foreground=GUI_TEXT,arrowcolor=GUI_PRIMARY,
                    bordercolor=GUI_BORDER)
    style.map('TCombobox',
              fieldbackground=[('readonly',GUI_SURFACE),
                               ('disabled','#F0F3F7')],
              foreground=[('readonly',GUI_TEXT),('disabled',GUI_MUTED)])
    style.configure('TCheckbutton',font=('Segoe UI',10),
                    background=GUI_SURFACE,foreground=GUI_TEXT)
    style.map('TCheckbutton',
              background=[('active',GUI_SURFACE),('disabled',GUI_SURFACE)],
              foreground=[('disabled',GUI_MUTED)])
    style.configure('Header.TFrame',background=GUI_SURFACE)
    style.configure('HeaderTitle.TLabel',background=GUI_SURFACE,
                    foreground=GUI_PRIMARY,font=('Segoe UI Semibold',17))
    style.configure('HeaderSubtitle.TLabel',background=GUI_SURFACE,
                    foreground=GUI_MUTED,font=('Segoe UI',9))
    style.configure('Paths.TLabel',background=GUI_BACKGROUND,
                    foreground=GUI_MUTED,font=('Segoe UI',9))
    style.configure('Card.TLabelframe',background=GUI_SURFACE,
                    bordercolor=GUI_BORDER,relief='solid',borderwidth=1)
    style.configure('Card.TLabelframe.Label',background=GUI_BACKGROUND,
                    foreground=GUI_PRIMARY,font=('Segoe UI Semibold',11))
    style.configure('Card.TLabel',background=GUI_SURFACE,
                    foreground=GUI_TEXT,font=('Segoe UI',10))
    style.configure('CardNote.TLabel',background=GUI_SURFACE,
                    foreground=GUI_MUTED,font=('Segoe UI',9))
    style.configure('Card.TFrame',background=GUI_SURFACE)
    style.configure('Kpi.TFrame',background='#F1F5FA')
    style.configure('KpiCaption.TLabel',background='#F1F5FA',
                    foreground=GUI_MUTED,font=('Segoe UI',9))
    style.configure('KpiValue.TLabel',background='#F1F5FA',
                    foreground=GUI_PRIMARY,font=('Segoe UI Semibold',11))
    style.configure('Status.TLabel',background='#EDF3FA',
                    foreground=GUI_PRIMARY,font=('Segoe UI',9))
    style.configure('Footer.TLabel',background=GUI_BACKGROUND,
                    foreground=GUI_MUTED,font=('Segoe UI',9))
    style.configure('Treeview',font=('Segoe UI',10),rowheight=26)
    style.configure('Treeview.Heading',font=('Segoe UI Semibold',10),
                    background='#E8EFF7',foreground=GUI_PRIMARY)
    return style

class App:
    def __init__(self,root):
        self.root=root;root.title('ВЗМК — Паспортизация '+VERSION);self.fit(root,1050,760);root.minsize(min(950,root.winfo_screenwidth()-40),min(650,root.winfo_screenheight()-80))
        apply_visual_theme(root)
        self.config_path=local_root()/'rc3-marked-settings.json'
        initial=Path(sys.executable).parent/'initial_settings.json'
        config_error=None
        try:self.cfg=read(self.config_path) if self.config_path.exists() else read(initial) if getattr(sys,'frozen',False) and initial.exists() else {'profiles':{}}
        except Exception as exc:self.cfg={'profiles':{}};config_error=str(exc)
        if getattr(sys,'frozen',False):
            from .path_config import installed_assets
            self.cfg=installed_assets(self.cfg,Path(sys.executable).parent)
        self.plan=None;self.facts={};self.active=None;self.result_path=None;self.buttons=[]
        self.last_output_folder=None
        self.last_output_project=None
        self.preview_pdf=None
        self.first_reference=None  # read-only first issued passport, never copied as facts
        self.numbering_project=None
        self.project=tk.StringVar();self.number=tk.StringVar();self.vom=tk.StringVar();self.new=tk.BooleanVar(value=True)
        self.shipment_rows=None;self.preliminary=None
        self.vom_summary=tk.StringVar(value='Строки ВОМ ещё не введены')
        self.vom_kpis={name:tk.StringVar(value='—') for name in ('marks','pieces','mass','area')}
        self.vom_summary.trace_add('write',lambda *_:self.update_vom_kpis())
        self.source_number=tk.StringVar()
        self.shipment_date=tk.StringVar(value=date.today().strftime('%d.%m.%Y'))
        self.shipment_date.trace_add('write',self.shipment_date_changed)
        self.project.trace_add('write',lambda *_:self.inputs_changed())
        self.number.trace_add('write',lambda *_:self.inputs_changed())
        self.vom.trace_add('write',lambda *_:self.shipment_changed())
        body=self.scroll_content(root,fit_width=True)
        # Header and existing settings action.
        top=ttk.Frame(body,style='Header.TFrame',padding=(16,10))
        top.pack(fill='x')
        symbol=tk.Canvas(top,width=40,height=40,bg=GUI_PRIMARY,
                         highlightthickness=0,borderwidth=0,relief='flat')
        symbol.pack(side='left',padx=(0,12))
        symbol.create_line(9,17,20,10,31,17,fill=GUI_SURFACE,width=2)
        symbol.create_rectangle(11,17,29,32,outline=GUI_SURFACE,width=2)
        symbol.create_line(17,19,17,32,23,19,23,32,fill=GUI_SURFACE,width=1)
        identity=ttk.Frame(top,style='Header.TFrame')
        identity.pack(side='left',fill='x',expand=True)
        ttk.Label(identity,text='ВЗМК',style='HeaderTitle.TLabel').pack(anchor='w')
        ttk.Label(identity,text='ПАСПОРТА МЕТАЛЛОКОНСТРУКЦИЙ',
                  style='HeaderSubtitle.TLabel').pack(anchor='w')
        ttk.Button(top,text='Настройки путей',
                   command=self.settings).pack(side='right')
        ttk.Separator(body,orient='horizontal').pack(fill='x')

        self.paths=ttk.Label(body,style='Paths.TLabel',
                             wraplength=1010,justify='left')
        self.paths.pack(fill='x',padx=20,pady=(7,3))

        # Existing selectors; only the visual grouping and spacing changed.
        form=ttk.LabelFrame(body,text='01   Данные паспорта',
                            style='Card.TLabelframe',padding=(14,7))
        form.pack(fill='x',padx=16,pady=(5,5))
        form.columnconfigure(1,weight=1)
        ttk.Label(form,text='Объект из реестра',style='Card.TLabel').grid(
            row=0,column=0,sticky='w',padx=(0,8),pady=3)
        self.projects=ttk.Combobox(form,textvariable=self.project,state='readonly')
        self.projects.grid(row=0,column=1,sticky='ew',padx=(0,9),pady=3)
        self.projects.bind('<<ComboboxSelected>>',lambda e:self.select_project())
        ttk.Button(form,text='Обновить реестр',command=self.refresh).grid(
            row=0,column=2,sticky='ew',pady=3)
        ttk.Label(form,text='№ паспорта, исходная серия',
                  style='Card.TLabel').grid(row=1,column=0,sticky='w',padx=(0,8),pady=3)
        self.numbers=ttk.Combobox(form,textvariable=self.number,state='readonly')
        self.numbers.grid(row=1,column=1,sticky='ew',padx=(0,9),pady=3)
        self.new_widget=ttk.Checkbutton(form,text='Новый паспорт',
                                        variable=self.new,command=self.select_project)
        self.new_widget.grid(row=1,column=2,sticky='w',pady=3)
        ttk.Label(form,text='Исходный паспорт (образец документов)',
                  style='Card.TLabel').grid(row=2,column=0,sticky='w',padx=(0,8),pady=3)
        self.source_numbers=ttk.Combobox(form,textvariable=self.source_number,state='readonly')
        self.source_numbers.grid(row=2,column=1,sticky='ew',padx=(0,9),pady=3)
        self.source_numbers.bind('<<ComboboxSelected>>',lambda e:self.select_source())
        self.shipment_label=ttk.Label(form,text='Дата окончания / отгрузки',
                                       style='Card.TLabel')
        self.shipment_label.grid(row=3,column=0,sticky='w',padx=(0,8),pady=3)
        self.shipment_entry=ttk.Entry(form,textvariable=self.shipment_date,width=22)
        self.shipment_entry.grid(row=3,column=1,sticky='w',padx=(0,9),pady=3)

        # Presentation-only values are taken from the original VOM summary.
        vom_panel=ttk.LabelFrame(body,text='02   Отгрузочная ведомость',
                                 style='Card.TLabelframe',padding=(12,7))
        vom_panel.pack(fill='x',padx=16,pady=(0,5))
        vom_head=ttk.Frame(vom_panel,style='Card.TFrame')
        vom_head.pack(fill='x')
        ttk.Button(vom_head,text='Отгрузочная ВОМ',
                   command=self.shipment_dialog).pack(side='left',padx=(0,12))
        self.vom_widget=ttk.Label(vom_head,textvariable=self.vom_summary,
                                  style='CardNote.TLabel',wraplength=680)
        self.vom_widget.pack(side='left',fill='x',expand=True)
        stats=ttk.Frame(vom_panel,style='Card.TFrame')
        stats.pack(fill='x',pady=(8,0))
        for name,title in (('marks','Марки'),('pieces','Изделия'),
                           ('mass','Масса'),('area','Площадь')):
            tile=ttk.Frame(stats,style='Kpi.TFrame',padding=(12,5))
            tile.pack(side='left',fill='x',expand=True,padx=(0,7))
            ttk.Label(tile,text=title,style='KpiCaption.TLabel').pack(anchor='w')
            ttk.Label(tile,textvariable=self.vom_kpis[name],
                      style='KpiValue.TLabel').pack(anchor='w')

        tools=ttk.LabelFrame(body,text='03   Документы и контроль',
                             style='Card.TLabelframe',padding=(12,6))
        tools.pack(fill='x',padx=16,pady=(0,5))
        # Existing commands and callbacks are preserved.
        for text,command in [('Фактические результаты',self.fact_dialog),
                             ('Открыть документы',self.open_documents),
                             ('Добавить марки в паспорт',self.add_marks),
                             ('Изменить дату паспорта',self.change_passport_date)]:
            ttk.Button(tools,text=text,command=command).pack(
                side='left',padx=(0,8),pady=2)

        steps=ttk.Frame(body,padding=(16,3,16,3))
        steps.pack(fill='x')
        button=ttk.Button(steps,text='Сформировать пакет',
                          command=self.check,style='Accent.TButton')
        button.pack(fill='x',expand=True)
        self.buttons.append(button)
        self.progress=ttk.Label(body,text='Выберите рабочие пути. Реестр пока не изменяется.',
                                style='Status.TLabel',padding=(10,6))
        self.progress.pack(fill='x',padx=16,pady=(4,4))
        ttk.Label(body,text='Итоговый PDF создаётся после подтверждения выпуска. Предварительный PDF не открывается.',
                  style='Footer.TLabel',wraplength=970).pack(
                      side='bottom',padx=16,pady=(0,7))
        log_frame=ttk.LabelFrame(body,text='Журнал операций',
                                 style='Card.TLabelframe',padding=(8,6))
        log_frame.pack(fill='both',expand=True,padx=16,pady=(3,8))
        self.log=tk.Text(log_frame,wrap='word',font=('Segoe UI',10),
                         state='disabled',height=7,bg=GUI_SURFACE,fg=GUI_TEXT,
                         selectbackground='#DCE8F5',selectforeground=GUI_TEXT,
                         relief='flat',borderwidth=0,highlightthickness=0,
                         padx=6,pady=5)
        log_scroll=ttk.Scrollbar(log_frame,orient='vertical',command=self.log.yview)
        self.log.configure(yscrollcommand=log_scroll.set)
        log_scroll.pack(side='right',fill='y')
        self.log.pack(side='left',fill='both',expand=True)
        self.update_vom_kpis()
        root.protocol('WM_DELETE_WINDOW',self.close)
        self.invalidate();registry=self.refresh()
        configured=list(self.cfg.get('profiles',{}));name=self.cfg.get('last_project') or (configured[0] if len(configured)==1 else '')
        if name and self.cfg.get('registry') and name in tuple(self.projects['values']):
            self.project.set(name)
            self.select_project(registry=registry)
        if not self.cfg.get('registry'):root.after(300,self.settings)
        if config_error:root.after(500,lambda:self.error('Не удалось загрузить настройки. Выберите пути заново. Исходники не изменены. '+config_error))

    def fit(self,window,width,height):window.geometry(f'{min(width,window.winfo_screenwidth()-40)}x{min(height,window.winfo_screenheight()-80)}')

    def update_vom_kpis(self):
        """Reformat existing Shipment.summary() text; never recalculate VOM."""
        values=('—','—','—','—')
        parts=self.vom_summary.get().split(' / ')
        if (len(parts)==5 and 'уникальных марок' in parts[1]
                and ' изделий' in parts[2] and ' кг' in parts[3]):
            values=(parts[1].split()[0],parts[2].split()[0],parts[3],
                    'не указана' if parts[4]=='площадь не указана' else parts[4])
        for name,value in zip(('marks','pieces','mass','area'),values):
            self.vom_kpis[name].set(value)



    def scroll_content(self,dialog,*,fit_width=False):
        outer=ttk.Frame(dialog);outer.pack(fill='both',expand=True)
        canvas=tk.Canvas(outer,highlightthickness=0)
        sy=ttk.Scrollbar(outer,orient='vertical',command=canvas.yview)
        canvas.configure(yscrollcommand=sy.set)
        sy.pack(side='right',fill='y')
        if not fit_width:
            sx=ttk.Scrollbar(outer,orient='horizontal',command=canvas.xview)
            canvas.configure(xscrollcommand=sx.set)
            sx.pack(side='bottom',fill='x')
        canvas.pack(fill='both',expand=True)
        body=ttk.Frame(canvas)
        content=canvas.create_window((0,0),window=body,anchor='nw')
        def resize(_):
            if fit_width:
                canvas.itemconfigure(content,width=canvas.winfo_width(),
                                     height=max(body.winfo_reqheight(),canvas.winfo_height()))
            canvas.configure(scrollregion=canvas.bbox(content))
        body.bind('<Configure>',resize)
        canvas.bind('<Configure>',resize)

        wheel_tag='VerticalWheel:'+str(dialog)
        def wheel(event):
            target=dialog.winfo_containing(event.x_root,event.y_root) or event.widget
            if target is None or target.winfo_toplevel()!=dialog or not event.delta:
                return
            steps=-(event.delta//abs(event.delta))*max(1,abs(event.delta)//120)
            scrollable=None
            while target is not None:
                if isinstance(target,(tk.Text,ttk.Treeview)):
                    scrollable=target
                if target in (canvas,outer):
                    break
                target=target.master
            if target is None:
                return
            if scrollable is not None:
                top,bottom=scrollable.yview()
                if (steps<0 and top>0) or (steps>0 and bottom<1):
                    scrollable.yview_scroll(steps,'units')
                    return 'break'
            canvas.yview_scroll(steps,'units')
            return 'break'
        def add_wheel_tag(event):
            widget=event.widget
            if widget.winfo_toplevel()==dialog and wheel_tag not in widget.bindtags():
                widget.bindtags((wheel_tag,*widget.bindtags()))
        dialog.bind_class(wheel_tag,'<MouseWheel>',wheel)
        dialog.bind('<Map>',add_wheel_tag,add='+')
        return body

    def close(self):
        if self.active and self.active.poll() is None:
            messagebox.showinfo('Операция Office','Дождитесь штатного завершения Office. Программа не будет принудительно закрывать процессы.');return
        self.root.destroy()

    def write(self,text):
        self.log.configure(state='normal');self.log.insert('end',str(text)+'\n');self.log.see('end');self.log.configure(state='disabled')

    def invalidate(self):
        self.plan=None;self.preview_pdf=None;self.preliminary=None
        for b in self.buttons:
            b.configure(state='normal' if not self.active else 'disabled',text='Сформировать пакет')

    def inputs_changed(self):
        self.add_marks_passport=None;self.amendment_rows=None;self.retention_confirmation=None
        self.facts={};self.invalidate()

    def project_facts(self,vom):
        from .fact_defaults import load_defaults,seed_facts
        project=self.project.get()
        mode=getattr(self,'new',None)
        scope=digest([project,self.number.get(),mode.get() if mode else True,vom.rows])
        current_scope=self.facts.get('facts_scope')
        if self.facts and current_scope in (None,scope):
            return {**self.facts,'facts_scope':scope}
        try:
            seeded=seed_facts(load_defaults(project,self.cfg.get('training',False)),scope)
        except Stop as exc:
            self.write(str(exc))
            seeded={'facts_scope':scope}
        if mode and not mode.get() and self.number.get() and self.cfg.get('use_shared_uzk'):
            from .amendment import original_shipment
            try:
                _,_,_,issued,_=original_shipment(self.cfg,project,self.number.get())
            except (Stop,OSError):
                pass  # First and older manual passports may have no verified issue.
            else:
                retained=[row for row in issued.get('climates',[]) if row.get('measurement_intervals')]
                if retained:
                    seeded['akz_retained_climates']=retained
                    # A local draft from another shipment must not override issued ranges.
                    for row in retained:
                        seeded.get('akz_drafts',{}).pop(str(row['variant']),None)
        return seeded

    def adding_marks(self):
        return getattr(self,'add_marks_passport',None)==(self.project.get(),self.number.get()) and not self.new.get()

    def control_for_shipment(self,source,vom,*,ask_retention=False):
        from .shared_uzk import planned_control
        project,number=self.project.get(),self.number.get()
        if not self.adding_marks():
            return planned_control(source,project,vom)
        from .amendment import checked_shipment,added_rows,control_plan,retention_scope,require_retention
        from .catalog_ledger import shipment_quantities
        from .owner_control import retention_statement
        _,hashes,previous,facts,counts,_,journal_pins=checked_shipment(self.cfg,project,number)
        origins=getattr(self,'amendment_rows',None)
        delta=added_rows(previous,vom,origins)
        final=shipment_quantities(vom)
        scope=retention_scope(
            facts,delta,counts,final,project=project,number=number,training=self.cfg.get('training'),
            issue_sha=hashes['ISSUE.json'],journal_pins=journal_pins,vom_sha=vom.digest,
            source=source,source_sha=sha(source),origins=origins)
        if scope!=getattr(self,'retention_confirmation',None):
            self.retention_confirmation=None
            if scope and ask_retention and messagebox.askyesno(
                    'Сохранение ранее выполненного УЗК',retention_statement(scope)+'\n\nПодтвердить?',
                    parent=self.root,default='no'):
                self.retention_confirmation=scope
        retained=require_retention(scope,getattr(self,'retention_confirmation',None))
        return control_plan(source,project,delta,facts,counts,final,allow_manual=True,
                            retain_registry=retained)[0]

    def synchronized_facts(self,*,ask_retention=False):
        from .shared_uzk import find_shared_uzk
        from .catalog_assignments import current_assignments
        from .shipment_sync import synchronize
        from .geometry_selection import GeometrySelection,geometry_choice_input
        from .automatic_acts import (current_geometry_source,standalone_geometry,current_geometry_inputs,
                                     manual_dimensions,length_multiplier,requires_geometry_catalog)
        v=model.visible_vom(self.vom.get())
        source=find_shared_uzk(self.cfg,require=True)
        plan=self.control_for_shipment(source,v,ask_retention=ask_retention)
        profile=model.profile(self.cfg,self.project.get());assignments={}
        if profile.get('catalog'):
            assignments=current_assignments(profile['catalog'],profile['catalog_sha256'],plan)
        saved=self.project_facts(v)
        data=synchronize(saved,self.project.get(),self.number.get(),self.cfg.get('training',False),plan,assignments)
        registry,manual=current_geometry_inputs(data['marks'],plan)
        for row in data['marks']:length_multiplier(row)
        for row in [*registry,*manual]:
            if row['uzk_quantity'] and standalone_geometry(row) and row.get('uzk_geometry_overrides') is None:
                manual_dimensions(row)
        geometry=current_geometry_source(self.cfg,registry,manual)
        if geometry:
            affected=next((entry for entry in manual if requires_geometry_catalog([entry])),None)
            selection=GeometrySelection(geometry,self.cfg,self.project.get(),affected=affected)
            selection.apply_manual_standards(manual)
            for original,registered,entered in zip(data['marks'],registry,manual,strict=True):
                row,uses_registry=geometry_choice_input(registered,entered)
                if row is None:
                    continue
                original['standard']=(selection.resolve(row['mark'],row['profile'],saved_standard=row['standard'])
                                      if uses_registry else entered['standard'])
        self.cfg['uzk_registry']=str(source);self.cfg['use_shared_uzk']=True
        return data

    def shipment_changed(self):
        self.invalidate()
        if not self.project.get() or not self.vom.get():return
        self.shipment_project=self.project.get()
        try:self.facts=self.synchronized_facts(ask_retention=self.adding_marks())
        except Exception as exc:
            # Reopen the current VOM and local defaults without stale approvals.
            self.facts={}
            self.write('Фактические результаты требуют проверки: '+str(exc))

    def error(self, exc, *, parent=None, task=None, context=None, request=None, allow_repair=True):
        from .diagnostic_dialog import active_dialog
        from .diagnostic_ui import present
        owner = parent if parent is not None and parent.winfo_exists() else self.root
        present(self, exc, active_dialog(owner), task=task, context=context, request=request, allow_repair=allow_repair)

    def choose(self,var,directory):
        if self.active:return
        path=filedialog.askdirectory() if directory else filedialog.askopenfilename(filetypes=[('Excel/Word','*.xlsx *.xlsm *.docx'),('Все файлы','*.*')])
        if path:var.set(path)

    def settings_path(self):return getattr(self,'config_path',local_root()/'settings.json')

    def shipment_dialog(self):
        if self.adding_marks():return self.add_marks()
        from .shipment_dialog import open_shipment
        return open_shipment(self)

    def add_marks(self):
        if self.active:return
        try:
            if self.new.get() or not self.number.get():
                raise Stop('Снимите «Новый паспорт» и выберите выпущенный номер.')
            from .amendment import original_shipment
            from .shipment_dialog import open_shipment
            _,_,original,facts,_=original_shipment(self.cfg,self.project.get(),self.number.get())
            saved=getattr(self,'amendment_rows',None) if self.adding_marks() else None
            if saved and saved['appendix_sha256']!=original.digest:saved=None
            draft=self.shipment_rows if saved else None
            def select_mode(origins):
                if not saved:
                    # Historical counts and lengths belong to the issued design,
                    # not to the newly added items of a repeating mark.
                    rows=[{k:v for k,v in row.items() if k not in (
                               'uzk_manual_requested','uzk_length_mm','uzk_thickness_mm','uzk_geometry_overrides')}
                          for row in facts['marks']]
                    self.facts={'marks':rows,'akz_drafts':facts.get('akz_drafts',{}),
                                'akz_retained_climates':facts.get('climates',[]),
                                'uzk_retained_design':facts.get('uzk_design',[]),
                                'uzk_retained_marks':facts['marks']}
                self.add_marks_passport=(self.project.get(),self.number.get())
                self.amendment_rows=origins
            return open_shipment(self,original_rows=original.rows,original_digest=original.digest,
                                 draft_rows=draft,draft_indices=saved['indices'] if saved else None,
                                 on_accept=select_mode)
        except Exception as exc:self.error(exc)

    def change_passport_date(self):
        if self.active:return
        project,number=self.project.get(),self.number.get()
        try:
            if self.new.get() or not number:
                raise Stop('Снимите «Новый паспорт» и выберите выпущенный номер.')
            registry=model.read_registry(self.cfg['registry'])
            matches=[e for e in registry.projects.get(project,[]) if e['number']==number]
            if len(matches)!=1:raise Stop('Не найден единственный выпущенный паспорт.')
            old=matches[0]['date']
            if isinstance(old,datetime):old=old.date()
            if not isinstance(old,date):raise Stop('В реестре нет текущей даты паспорта.')
        except Exception as exc:
            self.error(exc);return
        window=tk.Toplevel(self.root);window.title('Изменить дату паспорта')
        window.transient(self.root);window.grab_set()
        ttk.Label(window,text=f'Паспорт №{number}\nТекущая дата {old:%d.%m.%Y}').pack(anchor='w',padx=12,pady=10)
        ttk.Label(window,text='Новая дата, ДД.ММ.ГГГГ').pack(anchor='w',padx=12)
        day=tk.StringVar(value=old.strftime('%d.%m.%Y'))
        entry=ttk.Entry(window,textvariable=day,width=16);entry.pack(anchor='w',padx=12,pady=5)
        buttons=ttk.Frame(window);buttons.pack(padx=12,pady=10)

        def begin():
            from .date_change import checked_day
            try:new=datetime.strptime(day.get().strip(),'%d.%m.%Y').date()
            except ValueError:
                self.error('Укажите новую дату в формате ДД.ММ.ГГГГ.',parent=window);return
            try:checked_day(new.isoformat(),old)
            except Stop as exc:
                self.error(exc,parent=window);return
            window.destroy();self.invalidate()
            self.run('check-date',{'cfg':self.cfg,'project':project,'number':number,
                                   'new_date':new.isoformat()},self.date_checked)

        ttk.Button(buttons,text='Подтвердить',command=begin).pack(side='left',padx=4)
        ttk.Button(buttons,text='Отмена',command=window.destroy).pack(side='left',padx=4)
        window.bind('<Escape>',lambda _:window.destroy())
        entry.focus_set();entry.selection_range(0,'end')

    def date_checked(self,result):
        self.plan=result['plan']
        self.run('prepare',{'path':self.plan},self.prepared)

    def choose_vom(self):
        self.choose(self.vom,False)
        if self.vom.get():self.summarize_vom()

    def summarize_vom(self):
        try:
            v=model.visible_vom(self.vom.get())
            self.write(f'ВОМ: {len(v.rows)} марок / {v.quantity} изделий / масса {v.mass:.2f} кг / площадь {str(v.area) if v.area is not None else 'не указана'} м². Исходный файл не изменён.')
            self.progress.configure(text='ВОМ прочитана. Для выпуска внесите текущие результаты в «Фактические результаты».')
            return v
        except Exception as exc:self.error(exc)

    def settings(self):
        if self.active:return
        from .path_config import visible_settings,apply_settings
        shown=visible_settings(self.cfg)
        dialog=tk.Toplevel(self.root)
        dialog.title('Рабочие пути и справочники')
        self.fit(dialog,1100,740)
        dialog.transient(self.root)
        dialog.grab_set()
        dialog.bind('<Escape>',lambda _:dialog.destroy())
        selected={key:tk.StringVar(value=value)
                  for key,value in shown.items()}
        dialog._selected_path_vars=selected
        inputs=[
            ('registry','Рабочий реестр ВЗМК.xlsx'),
            ('output','Папка рабочих документов (первые и новые паспорта)'),
            ('uzk_registry','ОБЩИЙ реестр УЗК.xlsm — для всех проектов'),
        ]
        for row,(key,label) in enumerate(inputs):
            ttk.Label(dialog,text=label).grid(
                row=row,column=0,padx=12,pady=12,sticky='w')
            ttk.Entry(dialog,textvariable=selected[key],width=84).grid(
                row=row,column=1,sticky='ew')
            ttk.Button(dialog,text='Выбрать…',
                       command=lambda k=key:self.choose(
                           selected[k],k=='output')).grid(
                           row=row,column=2,padx=8)
        ttk.Label(
            dialog,text='Программа сама находит первый паспорт в '
            'папке проекта / Паспорт и сохраняет новый там же, '
            'отдельно по номеру и дате. Все документы берутся из явно выбранного исходного паспорта без скрытой подмены. До подтверждения ничего не списывается; выпуск обновляет остатки с резервной копией.',
            wraplength=1010,
        ).grid(row=3,column=0,columnspan=3,padx=14,pady=8)

        effective={}
        try:
            effective=model.profile(self.cfg,self.project.get()) if self.project.get() else {}
            from .automatic_acts import find_approved_geometry
            source_paths=[('Справочник марок выбранного объекта',effective.get('catalog')),
                          ('Геометрия Профили.xlsx',find_approved_geometry(self.cfg,require=False))]
        except Stop as exc:
            source_paths=[('Справочники',None)]
            self.write(str(exc))
        dialog._source_path_vars=[]
        for row,(label,path) in enumerate(source_paths,4):
            ttk.Label(dialog,text=label).grid(row=row,column=0,padx=12,pady=8,sticky='w')
            value=tk.StringVar(value=str(path or 'не найден'))
            dialog._source_path_vars.append(value)
            ttk.Entry(dialog,textvariable=value,state='readonly',width=84).grid(row=row,column=1,sticky='ew')
            ttk.Button(dialog,text='Открыть',state='normal' if path else 'disabled',
                       command=lambda p=path:open_external(str(p))).grid(row=row,column=2,padx=8)
        def migrate_catalog():
            try:
                path=effective.get('catalog')
                if not path:raise Stop('Справочник проекта не найден.')
                from .diagnostic_ui import confirm
                confirm(self, 'A6', dialog, path=path)
            except Exception as exc:self.error(exc,parent=dialog)
        ttk.Button(dialog,text='Подготовить структуру справочника',command=migrate_catalog).grid(row=7,column=1,sticky='w',pady=6)

        def choose_current_catalog():
            try:
                project=self.project.get()
                if not project:raise Stop('Выберите зарегистрированный объект на главном экране.')
                path=filedialog.askopenfilename(parent=dialog,title='Действующий справочник выбранного проекта',filetypes=[('Справочник XLSX','*.xlsx')])
                if not path:return
                from .diagnostic_ui import apply_to_app, confirm

                def catalog_applied(result):
                    apply_to_app(self, 'A1', result)
                    effective.update(model.profile(self.cfg,project))
                    if dialog._source_path_vars:
                        dialog._source_path_vars[0].set(str(path))

                confirm(self, 'A1', dialog, catalog=path, success=catalog_applied)
            except Exception as exc:self.error(exc,parent=dialog)
        def create_project_catalog():
            try:
                folder=filedialog.askdirectory(parent=dialog,title='Уже существующая папка проекта',initialdir=selected['output'].get())
                if not folder:return
                folder=Path(folder).resolve(strict=True)
                project=self.project.get() if folder.name.casefold()==self.project.get().casefold() else folder.name
                from .diagnostic_ui import confirm
                confirm(self, 'A5', dialog, project=project, folder=str(folder))
            except Exception as exc:self.error(exc,parent=dialog)
        ttk.Button(dialog,text='Создать справочник в существующей папке проекта',command=create_project_catalog).grid(row=10,column=1,sticky='w',pady=5)
        ttk.Button(dialog,text='Выбрать действующий справочник',command=choose_current_catalog).grid(row=11,column=1,sticky='w',pady=5)

        def store(training=False):
            try:
                if (self.cfg.get('training') and not training and
                        selected['registry'].get()==self.cfg.get('registry')):
                    raise Stop('Для выхода из учебного режима явно выберите '
                               'рабочий реестр ВЗМК, а не текущую копию.')
                installed=Path(sys.executable).resolve().parent if getattr(
                    sys,'frozen',False) else None
                if not training:
                    from .diagnostic_ui import apply_to_app, confirm

                    def paths_applied(result):
                        retained=self.facts if all(result['cfg'].get(k)==self.cfg.get(k) for k in selected) else {}
                        dialog.destroy()
                        apply_to_app(self, 'A1', result)
                        self.facts=retained

                    confirm(self, 'A1', dialog, success=paths_applied,
                            registry=selected['registry'].get(), output=selected['output'].get(),
                            uzk_registry=selected['uzk_registry'].get(), installed_root=str(installed) if installed else None)
                    return
                cfg=apply_settings(
                    self.cfg,
                    registry=selected['registry'].get(),
                    output=selected['output'].get(),
                    uzk_registry=selected['uzk_registry'].get(),
                    installed_root=installed,
                )
                model.validate_paths(cfg)
                if training:
                    parent=filedialog.askdirectory(
                        title='Куда создать НОВУЮ учебную копию?')
                    if not parent:return
                    cfg=core.training_copy(cfg,parent)
                retained=self.facts if all(cfg.get(k)==self.cfg.get(k) for k in ('registry','output','uzk_registry')) else {}
                self.cfg=cfg
                save_settings(self.settings_path(),cfg)
                self.invalidate()
                dialog.destroy();self.refresh();self.facts=retained
            except Exception as exc:self.error(exc,parent=dialog)

        ttk.Button(dialog,text='Сохранить рабочие пути',
                   command=store).grid(row=8,column=1,sticky='w',pady=12)
        # Training-copy machinery remains available to automated tests, but
        # it is not a daily work button in the simplified PTO interface.
        def open_recovery():
            dialog.destroy()
            self.recovery()
        ttk.Button(dialog,text='Восстановление после сбоя',
                   command=open_recovery).grid(
                   row=9,column=1,sticky='w',pady=6)

        if self.cfg.get('registry'):
            group=ttk.Frame(dialog)
            group.grid(row=12,column=0,columnspan=3,sticky='w',padx=12,pady=8)
            cfg=current_visibility(self.settings_path(),self.cfg)
            project=self.project.get()
            names=closed_projects(cfg)
            selected_closed=ttk.Combobox(group,values=names,state='readonly',width=28)
            if names:selected_closed.current(0)

            def change_visibility(name,closed):
                try:
                    if not closed:
                        from .diagnostic_ui import apply_to_app, confirm

                        def restored(result):
                            dialog.destroy()
                            apply_to_app(self, 'A2', result)

                        confirm(self, 'A2', dialog, project=name, success=restored)
                        return
                    self.cfg=set_closed(self.settings_path(),self.cfg,name,closed=closed)
                    dialog.destroy()
                    self.refresh()
                    self.write(('Объект закрыт: ' if closed else 'Объект восстановлен: ')+name)
                except Exception as exc:self.error(exc,parent=dialog)

            ttk.Button(group,text='Закрыть выбранный объект',
                       state='normal' if project and project not in names else 'disabled',
                       command=lambda:change_visibility(project,True)).pack(side='left',padx=(0,12))
            ttk.Label(group,text='Закрытые объекты').pack(side='left',padx=(0,6))
            selected_closed.pack(side='left',padx=(0,6))
            ttk.Button(group,text='Восстановить',state='normal' if names else 'disabled',
                       command=lambda:change_visibility(selected_closed.get(),False)).pack(side='left')

    def show_paths(self):
        from .shared_uzk import find_shared_uzk
        try:uzk=find_shared_uzk(self.cfg,require=False)
        except Stop:uzk=None
        self.paths.configure(
            text='Реестр: '+str(self.cfg.get('registry') or 'не выбран')+'\n'
            'Документы и паспорта: '+str(self.cfg.get('output') or 'не выбрана')+'\n'
            'Общий УЗК: '+str(uzk or 'не выбран'),
        )

    def refresh(self):
        if self.active:return
        self.show_paths()
        if not self.cfg.get('registry'):return
        try:
            r=model.read_registry(self.cfg['registry'])
            self.cfg=current_visibility(self.settings_path(),self.cfg)
            visible=sorted(set(r.projects)-set(closed_projects(self.cfg)))
            self.projects['values']=visible
            if self.project.get() and self.project.get() not in visible:
                self.project.set('');self.number.set('');self.source_number.set('')
                self.vom.set('');self.shipment_rows=None;self.facts={};self.first_reference=None
                self.numbers['values']=self.source_numbers['values']=()
                self.vom_summary.set('Строки ВОМ ещё не введены')
            self.invalidate()
            self.progress.configure(
                text='Реестр прочитан. Выберите проект; запись не производилась.')
            if self.project.get():self.select_project(registry=r)
            return r
        except Exception as exc:self.error(exc)

    def select_project(self,registry=None):
        if self.active:return
        self.numbering_project=None
        self.invalidate();self.facts={};self.first_reference=None;self.number.set('')
        if self.vom.get() and getattr(self,'shipment_project',self.project.get())!=self.project.get():
            self.vom.set('')
            self.shipment_rows=None
            self.vom_summary.set('Строки ВОМ ещё не введены')
        if self.last_output_project!=self.project.get():self.last_output_folder=None
        try:
            r=registry or model.read_registry(self.cfg['registry']);name=self.project.get();entries=r.projects[name]
            self.numbers['values']=[str(e['number']) for e in entries]
            self.source_numbers['values']=list(self.numbers['values'])
            self.number.set(str(entries[0]['number']))
            p=model.select(r,name)
            self.numbering_project=p
            self.source_number.set((self.cfg.get('source_passports') or {}).get(name,p.first_number))
            self.shipment_entry.configure(state='normal' if self.new.get() else 'disabled')
            if self.new.get():self.shipment_label.grid();self.shipment_entry.grid()
            else:self.shipment_label.grid_remove();self.shipment_entry.grid_remove()
            from .path_config import normalize_project_roots
            normalized=normalize_project_roots(self.cfg,name)
            if normalized!=self.cfg:
                self.cfg=normalized
                self.show_paths()
                self.write('Папка источников проекта уточнена по структуре '
                           '«объект/Паспорт»: '+
                           str(self.cfg['first_passport_documents'])+
                           '. Исходные документы и реестр не изменены.')
            # The FIRST ISSUED passport is the automatic reference for THIS
            # project only. Existing approved empty forms remain separate:
            # never inject historical findings or signatures as new facts.
            from .first_passport import discover_first_passport_for_config
            self.cfg['auto_first_passport']=True
            try:
                self.first_reference=discover_first_passport_for_config(
                    self.cfg,p)
                refs=self.first_reference['sources']
                source_num=self.first_reference.get('first_number',p.first_number)
                self.write(('Автоматически найден первый паспорт: ' if source_num==p.first_number else 'Автоматически найден образец документов: ')+
                           source_num+' / '+
                           self.first_reference['passport_root'])
                for role in ('appendix','vik','uzk','quality','akz0','akz_appendix0'):
                    if role in refs:
                        self.write('Источник '+role+': '+refs[role]['path'])
                if self.first_reference['missing']:
                    self.write('Не найдены источники первого паспорта: '+
                               ', '.join(self.first_reference['missing'])+
                               '. Другие проекты не подставляются.')
                else:
                    self.write('Источники первого паспорта найдены. Первое '
                               'Приложение №1 будет использовано напрямую; '
                               'старые акты контроля остаются только образцами.')
            except Stop as exc:
                self.write('Автопоиск первого паспорта: '+str(exc)+
                           ' Шаблоны других объектов не подставляются.')
            next_number=p.next_number
            if self.new.get():
                self.shipment_date_changed()
                next_number=self.number.get() or next_number
            self.write(f'{name}: первый {p.first_number}; последний {p.last_number}; следующий {next_number}')
            aliases=model.approved_legacy_aliases(name,entries)
            if aliases:
                self.write('ВНИМАНИЕ: в реестре есть подтверждённые опечатки: '
                           +'; '.join(f"строка {e['row']}: {e['number']} (для расчёта серии {alias})"
                                     for e,alias in aliases)
                           +'. Исходные записи НЕ изменяются.')
        except Exception as exc:self.error(exc)

    def select_source(self):
        if self.active:return
        self.first_reference=None;self.facts={}
        try:
            self.cfg['source_passports']={**self.cfg.get('source_passports',{}),
                                          self.project.get():self.source_number.get()}
            project=model.select(model.read_registry(self.cfg['registry']),self.project.get())
            from .first_passport import discover_first_passport_for_config
            self.first_reference=discover_first_passport_for_config(self.cfg,project)
            self.invalidate()
            self.write('Образец '+self.source_number.get()+': '+self.first_reference['passport_root'])
            for role,ref in self.first_reference['sources'].items():self.write(role+': '+ref['path'])
            if self.first_reference['missing']:self.write('Нет форм выбранного образца: '+', '.join(self.first_reference['missing']))
        except Exception as exc:self.error(exc)

    def shipment_day(self):
        try:return datetime.strptime(self.shipment_date.get().strip(),'%d.%m.%Y').date()
        except ValueError as exc:raise Stop('Дата окончания / отгрузки: введите ДД.ММ.ГГГГ.') from exc

    def shipment_date_changed(self,*_):
        self.invalidate()
        project=self.numbering_project
        if self.active or not self.new.get() or project is None:return
        try:next_number=model.for_issue(project,self.shipment_day()).next_number
        except Stop:next_number=project.next_number
        self.numbers['values']=[next_number]
        if self.number.get()!=next_number:self.number.set(next_number)

    def shipment_facts(self):
        facts=self.synchronized_facts(ask_retention=True) if hasattr(self,'synchronized_facts') else deepcopy(self.facts)
        if self.new.get() and hasattr(self,'shipment_date'):
            chosen=self.shipment_day()
            if self.numbering_project is not None:model.for_issue(self.numbering_project,chosen)
            facts['shipment_date']=chosen.isoformat()
        return facts

    def profile(self):
        if not self.project.get() or self.active:return
        name=self.project.get();old=self.cfg.get('profiles',{}).get(name,{})
        d=tk.Toplevel(self.root);d.title('Собственные источники: '+name);self.fit(d,1070,720);d.transient(self.root)
        d.grab_set();d.bind('<Escape>',lambda e:d.destroy())
        root=tk.StringVar(value=old.get('root',''));fields={}
        ttk.Label(d,text='Папка подготовленных форм объекта').grid(row=0,column=0,padx=8,pady=8)
        ttk.Entry(d,textvariable=root,width=85).grid(row=0,column=1);ttk.Button(d,text='Выбрать',command=lambda:self.choose(root,True)).grid(row=0,column=2)
        roles=['appendix','vik','uzk','quality']+[r+str(n) for n in range(4) for r in ('akz','akz_appendix')]
        for row,role in enumerate(roles,1):
            original=(self.first_reference or {}).get('sources',{}).get(role)
            first_appendix=bool(role=='appendix' and original)
            # First Appendix is dynamically sourced from issued passport;
            # the other original acts are strictly read-only references.
            display=(original['path'] if first_appendix else
                     old.get('templates',{}).get(role,{}).get('path',''))
            var=tk.StringVar(value=display);fields[role]=var
            label={'appendix':('Приложение №1 (из первого паспорта)'
                              if first_appendix else 'Приложение №1'),
                   'vik':'ВИК','uzk':'УЗК','quality':'Документ о качестве'}.get(
                   role,('Приложение АКЗ №' if role.startswith('akz_appendix')
                         else 'Акт АКЗ №')+role[-1])
            ttk.Label(d,text=label).grid(row=row,column=0,padx=8,pady=5,sticky='w')
            ttk.Entry(d,textvariable=var,width=85,
                      state='readonly' if first_appendix else 'normal').grid(
                      row=row,column=1)
            ttk.Button(d,text='Авто' if first_appendix else 'Файл…',
                       state='disabled' if first_appendix else 'normal',
                       command=lambda v=var:self.choose(v,False)).grid(row=row,column=2)
        auto_catalog=(self.first_reference or {}).get('catalog')
        catalog=tk.StringVar(value=auto_catalog['path'] if auto_catalog
                             else old.get('catalog',''))
        ttk.Label(d,text='Справочник профилей / АКЗ (авто)' if auto_catalog
                  else 'Справочник марок (если есть)').grid(
                  row=13,column=0,padx=8,sticky='w')
        ttk.Entry(d,textvariable=catalog,width=85,
                  state='readonly' if auto_catalog else 'normal').grid(
                  row=13,column=1)
        ttk.Button(d,text='Авто' if auto_catalog else 'Файл…',
                   state='disabled' if auto_catalog else 'normal',
                   command=lambda:self.choose(catalog,False)).grid(
                   row=13,column=2)
        ttk.Label(d,text=('Первый паспорт найден автоматически: '+
            str((self.first_reference or {}).get('passport_root','не найден'))+
            '. Первое Приложение №1 читается оттуда напрямую. Остальные поля — очищенные рабочие формы, созданные по образцам; старые результаты, измерения и подписи не копируются.'),wraplength=990).grid(row=14,column=0,columnspan=3,pady=8)
        def save_profile():
            try:
                p=old|{'root':str(model.contained(root.get(),self.cfg['documents'])),'templates':{}}
                p.pop('catalog',None);p.pop('catalog_sha256',None)
                for role,var in fields.items():
                    if role=='appendix' and (self.first_reference or {}).get('sources',{}).get('appendix'):
                        # This visible path is deliberately outside the local
                        # CLEAN-form directory. Preserve any old cached
                        # record (for manual compatibility); the effective
                        # production source is auto-selected and SHA-pinned
                        # in model.profile, never stored as a guessed file.
                        previous=old.get('templates',{}).get('appendix')
                        if previous:p['templates']['appendix']=previous
                        continue
                    if var.get():
                        f=model.contained(var.get(),p['root'])
                        p['templates'][role]={'path':str(f),'sha256':sha(f)}
                if auto_catalog:
                    # Model.profile reads the pinned REAL project catalogue,
                    # which is outside the clean Templates folder.
                    previous=old.get('catalog')
                    if previous:
                        p['catalog']=previous
                        p['catalog_sha256']=old['catalog_sha256']
                elif catalog.get():
                    p['catalog']=str(model.contained(catalog.get(),p['root']))
                    p['catalog_sha256']=sha(p['catalog'])
                cfg=self.cfg|{'profiles':self.cfg.get('profiles',{})|{name:p}}
                effective=model.profile(cfg,name)
                from .templates import validate
                project=model.select(model.read_registry(cfg['registry']),name)
                variants=sorted({int(role[-1]) for role in effective['templates']
                                 if role.startswith('akz')})
                validate(effective,project,variants,cfg.get('training',False))
                self.cfg=cfg;save_settings(self.settings_path(),cfg);self.facts={};self.invalidate();d.destroy()
            except Exception as exc:self.error(exc,parent=d)
        def forms():
            if not root.get():self.error('Сначала выберите папку объекта.',parent=d);return
            folder=Path(root.get())/('Формы_на_утверждение_'+uuid4().hex[:8])
            if not messagebox.askyesno('Новые формы','Создать отдельные незаполненные формы?\n'+str(folder)+'\nИх необходимо утвердить ответственному лицу перед рабочим применением.',parent=d):return
            d.destroy();self.run('forms',{'folder':str(folder)},lambda result:self.write('Созданы формы без результатов контроля: '+result['folder']+'. Выберите их в настройках объекта; первое приложение выберите из собственных источников.'))
        ttk.Button(d,text='Создать отдельные формы на утверждение',command=forms).grid(row=15,column=1,sticky='w',pady=10)
        ttk.Button(d,text='Сохранить привязки и SHA-256',command=save_profile).grid(row=15,column=1,sticky='e')

    def fact_dialog(self):
        if self.active:return
        try:
            v=model.visible_vom(self.vom.get())
            from .shared_uzk import current_design_quantity,find_shared_uzk,manual_control_input
            source=find_shared_uzk(self.cfg,require=True)
            uzk_plan=self.control_for_shipment(source,v,ask_retention=True)
            # An old saved settings.json may predate the third visible field.
            # Enable the single shared source in-memory for the current job;
            # persist it only if the operator saves Settings.
            self.cfg['uzk_registry']=str(source)
            self.cfg['use_shared_uzk']=True
        except Exception as exc:self.error(exc);return
        saved=self.project_facts(v)
        scope=saved['facts_scope']
        previews=deepcopy(saved.get('akz_preview',{}))
        window=tk.Toplevel(self.root)
        window.title('Фактические результаты — '+self.project.get()+' '+self.number.get())
        self.fit(window,1160,760)
        window.transient(self.root)
        window.grab_set()
        # Footer is OUTSIDE the scrolling content, so Back stays visible.
        footer=ttk.Frame(window,padding=(10,6))
        footer.pack(side='bottom',fill='x')
        back_button=ttk.Button(footer,text='← Назад',
                               command=lambda:go_back())
        back_button.pack(side='right',padx=6)
        d=self.scroll_content(window,fit_width=True)
        ttk.Label(d,text=(
            'Дата начала изготовления одинакова во всех паспортах проекта '
            'и берётся из его первого паспорта в реестре ВЗМК. '
            'Дата окончания и даты ВИК, УЗК, АКЗ новой отгрузки '
            'определяются по соответствующим текущим данным и формулам. '
            'Старые результаты контроля не переносятся.'
        ),wraplength=1090).pack(anchor='w',padx=10,pady=6)
        ttk.Label(d,text='Марка и расчётное количество УЗК заполняются из ВОМ и общего реестра. Профиль и № АКЗ — из справочника проекта. Редактирование: двойной щелчок. Старые заключения контроля автоматически не назначаются.',
                  wraplength=1060).pack(anchor='w',padx=10,pady=4)
        dimension_columns=('L1','S1','L2','S2')
        cols=('mark','profile','akz','uzk_quantity','standard',*dimension_columns,'uzk_length_multiplier')
        headings={'mark':'Марка','profile':'Профиль',
                  'akz':'№ АКЗ','uzk_quantity':'УЗК, шт','standard':'ГОСТ / НД',
                  **{key:key+', мм' for key in dimension_columns},
                  'uzk_length_multiplier':'Множитель длины'}
        table_frame=ttk.Frame(d)
        table_frame.pack(fill='both',expand=True,padx=10)
        grid=ttk.Treeview(table_frame,columns=cols,show='headings',height=12)
        for key,width in zip(cols,(110,162,60,72,155,89,77,89,77,130)):
            grid.heading(key,text=headings[key])
            grid.column(key,width=width,stretch=False)
        y=ttk.Scrollbar(table_frame,orient='vertical',command=grid.yview)
        grid.configure(yscrollcommand=y.set)
        y.pack(side='right',fill='y')
        horizontal=ttk.Scrollbar(table_frame,orient='horizontal',command=grid.xview)
        grid.configure(xscrollcommand=horizontal.set)
        horizontal.pack(side='bottom',fill='x')
        grid.pack(side='left',fill='both',expand=True)
        old={str(r['mark']):dict(r) for r in saved.get('marks',[])}
        edits={}
        # Data not displayed in this simple table stays intact internally.
        # No deleted column is interpreted as a positive control finding.
        hidden_fields={}
        for mark in dict.fromkeys(str(r[0]) for r in v.rows):
            previous=old.get(mark,{})
            choice=uzk_plan[mark]
            extra=previous.get('uzk_manual_requested',0)
            if type(extra) is not int or not 0<=extra<=choice.get('manual_limit',0):extra=0
            amount=choice['uzk_quantity']+extra
            edits[mark]={key:deepcopy(previous[key]) for key in
                         ('uzk_geometry_overrides','uzk_length_mm','uzk_thickness_mm') if key in previous}
            hidden_fields[mark]={
                k:previous[k] for k in ('paint','uzk_result','basis',
                                          'vik_result','vik_basis')
                if k in previous
            }
            values=[
                mark,
                str(previous.get('profile') or ''),
                str(previous.get('akz'))
                if previous.get('akz') not in (None,'') else '',
                str(amount),
                str(previous.get('standard') or ''),
                '','','','',
                str(previous.get('uzk_length_multiplier',choice.get('uzk_length_multiplier',1))),
            ]
            grid.insert('','end',values=values)
        ttk.Label(
            d,text='Общий УЗК (только чтение): '+str(source)+
                 '. Плановый контроль по ВОМ: '+
                 str(sum(item['uzk_quantity'] for item in uzk_plan.values()))+
                 ' шт. Количество вычислено по маркам и не является '
                 'подтверждением результата контроля.',
            wraplength=1090,
        ).pack(anchor='w',padx=12,pady=4)
        # Apply CURRENT project's approved assignment catalogue when present;
        # never use another object's catalogue or invent AKZ0 for empty cells.
        from .catalog_assignments import current_assignments
        active_profile=self.cfg.get('profiles',{}).get(self.project.get(),{})
        try:
            active_profile=model.profile(self.cfg,self.project.get())
            catalogue=active_profile.get('catalog')
            if catalogue:
                assignments=current_assignments(
                    catalogue,active_profile['catalog_sha256'],
                    (r[0] for r in v.rows))
                for item in grid.get_children():
                    vals=list(grid.item(item,'values'))
                    chosen=assignments.get(str(vals[0]).strip(),{})
                    for key in ('profile','paint','akz'):
                        if key not in chosen:continue
                        if key=='paint':
                            # The paint remains an internal material mapping
                            # used by the AKZ generator, not a visible column.
                            if not str(hidden_fields[vals[0]].get('paint','')).strip():
                                hidden_fields[vals[0]]['paint']=chosen[key]
                        else:
                            index=cols.index(key)
                            if not str(vals[index]).strip():
                                vals[index]=str(chosen[key])
                    grid.item(item,values=vals)
                ttk.Label(d,text='Назначения загружены из справочника проекта: '+
                          str(catalogue)+'. Проверьте их перед выпуском.',
                          wraplength=1090).pack(anchor='w',padx=12)
        except Stop as exc:
            self.write('Справочник назначений не подставлен: '+str(exc))
            # A catalogue/archive failure must not conceal independently
            # installed approved climate forms. Keep assignments blank.
            if not active_profile.get('templates'):
                from .prepared_forms import prepared_project
                try:active_profile=prepared_project(self.cfg,self.project.get())
                except Stop as form_error:self.write(str(form_error))
        # Show only variants actually assigned by the current VOM/catalogue.
        # If the project has ONE approved AKZ form but marks are unassigned,
        # show its blank ranges as a convenience — do not assign AKZ to marks.
        from .akz_ui import climate_variants,display_variants,source_coats
        from .draft_values import preview_values,recorded_samples,sample_interval,sample_scope
        from .measurement_ranges import magnus_dew_point,validate_temperature_order
        current_profile=active_profile
        variants=climate_variants(current_profile)
        if not variants and (self.first_reference or {}).get('sources',{}).get('akz0'):
            variants=[0]  # reference for display only, not confirmed assignment
        variant_forms={}
        # Proofs for АКЗ must be explicitly associated with that variant;
        # a generic VIK/UZK proof cannot be silently called АКЗ evidence.
        akz_proofs={n:list(self.facts.get('akz_proofs',{}).get(str(n),[]))
                    for n in range(4)}
        prev={int(entry['variant']):entry
              for entry in saved.get('climates',[])}
        retained={entry['variant']:entry for entry in saved.get('akz_retained_climates',[])
                  if entry.get('measurement_intervals')}
        akz_notice=ttk.Label(d,wraplength=1080,justify='left')
        akz_notice.pack(fill='x',padx=12,pady=5)
        for n in variants:
            formref=current_profile.get('templates',{}).get('akz'+str(n))
            if formref:
                try:
                    from .working_facts import selected_form
                    coats=source_coats(selected_form(current_profile,'akz'+str(n)))
                except Stop as exc:
                    self.write('Не удалось проверить число слоёв АКЗ №'+str(n)+
                               ': '+str(exc))
                    coats=None
            else:coats=None
            group=ttk.LabelFrame(d,text='АКЗ №'+str(n)+
                                 (' — '+str(coats)+' слой(я)' if coats else
                                  ' — требуется рабочая форма'),
                                 padding=8)
            locked=retained.get(n)
            old_interval=(locked or prev.get(n,{})).get('measurement_intervals',{})
            # The user may return with only SOME ranges entered. Draft values
            # win over previously validated ranges, without needing a SAVE.
            draft={} if locked else (saved.get('akz_drafts') or {}).get(str(n),{})
            if draft and draft.get('coats')!=coats:
                draft={key:value for key,value in draft.items() if key in ('air','surface','humidity')}
            if locked:
                previews[str(n)]=deepcopy(recorded_samples(locked))
            elif prev.get(n,{}).get('calculation_samples'):
                previews.setdefault(str(n),deepcopy(recorded_samples(prev[n])))
            samples=previews.setdefault(str(n),{})

            def preview(key,pair,*,values=samples,variant=n,recorded=locked):
                if recorded:
                    if key not in values:
                        raise Stop('В прежнем выпуске нет сохранённого значения этого параметра.')
                    return values[key]['value']
                raw={edge:var.get().strip() for edge,var in pair.items()}
                sample=sample_interval(key,raw,values.get(key),
                                       sample_scope(self.project.get(),self.number.get(),variant))
                if sample is None:
                    raise Stop('Заполните «От» и «До»: '+key)
                values[key]=sample
                return sample['value']
            fields={}
            instructions=ttk.Label(
                group,
                text=('Сохранённые диапазоны и значения выпущенного паспорта.'
                      if locked else 'Введите текущие измерения «От» и «До». '
                      'Для точного значения укажите его в обоих полях. '
                      'Ниже показаны расчётные значения по диапазонам.'),
                wraplength=1060,
            )
            instructions.grid(row=0,column=0,columnspan=3,sticky='w',pady=4)
            ttk.Label(group,text='Параметр').grid(row=1,column=0,sticky='w')
            ttk.Label(group,text='От').grid(row=1,column=1,sticky='w')
            ttk.Label(group,text='До').grid(row=1,column=2,sticky='w')
            labels={'air':'Воздух, °C','surface':'Поверхность, °C',
                    'humidity':'Влажность, %'}
            measurements=list(labels.items())
            for i in range(1,(coats or 0)+1):
                measurements.append((
                    'wet' if coats==1 else 'wet_'+str(i),
                    'Толщина мокрого слоя, мкм' if coats==1
                    else 'Мокрая толщина слоя '+str(i)+', мкм'))
                measurements.append((
                    'layer_'+str(i),
                    'Толщина сухого слоя, мкм' if coats==1
                    else 'Сухая толщина слоя '+str(i)+', мкм'))
            for line,(key,title) in enumerate(measurements,start=2):
                if key.startswith('layer_'):
                    stored=draft.get('layer_intervals',
                                     old_interval.get('layers',[]))
                elif key.startswith('wet_'):
                    stored=draft.get('wet_intervals',
                                     old_interval.get('wet_layers',[]))
                else:
                    stored=draft.get(key,old_interval.get(key))
                if isinstance(stored,list):
                    number=int(key.split('_')[1])
                    stored=next((item for item in stored
                                 if item.get('layer')==number),{})
                stored=stored or {}
                ttk.Label(group,text=title).grid(
                    row=line,column=0,sticky='w',padx=4,pady=3)
                pair={}
                for column,label in ((1,'min'),(2,'max')):
                    var=tk.StringVar(value=str(stored.get(label,'')))
                    entry=ttk.Entry(group,textvariable=var,width=20,state='readonly' if locked else 'normal')
                    entry.grid(row=line,column=column,sticky='w',padx=4,pady=3)
                    # Replacing a saved value must not append to its old text.
                    entry.bind('<FocusIn>',lambda e:e.widget.after_idle(
                        lambda w=e.widget:(w.selection_range(0,'end'),w.icursor('end')) if w.winfo_exists() else None))
                    pair[label]=var
                fields[key]=pair

            thickness_status=ttk.Label(
                group,text='Толщины появятся после заполнения всех слоёв.',
                wraplength=1010,justify='left')
            thickness_status.grid(row=len(measurements)+2,column=0,
                                  columnspan=3,sticky='w',pady=6)
            def update_thickness_display(*_, inputs=fields, count=coats,
                                         target=thickness_status,sample=preview):
                if count not in (1,2,3):
                    target.configure(text='Выберите утверждённую форму АКЗ.')
                    return
                try:
                    from decimal import Decimal
                    wet_total=dry_total=Decimal(0)
                    summary=[]
                    for i in range(1,count+1):
                        wet_key='wet' if count==1 else 'wet_'+str(i)
                        dry_key='layer_'+str(i)
                        wet=Decimal(sample(wet_key,inputs[wet_key]))
                        dry=Decimal(sample(dry_key,inputs[dry_key]))
                        wet_total+=wet;dry_total+=dry
                        summary.append(str(i)+': мокрая '+format(wet,'f')+
                                       ', сухая слоя '+format(dry,'f')+', сухая накопительная '+
                                       format(dry_total,'f')+' мкм')
                    target.configure(
                        text='По слоям: '+'; '.join(summary)+
                             '. Сумма мокрых: '+format(wet_total,'f')+
                             ' мкм; сухая: '+format(dry_total,'f')+' мкм. Расчётные значения.')
                except (Stop,ValueError,TypeError,KeyError) as exc:
                    target.configure(text='Заполните мокрую и сухую толщину '
                                          '«От/До» каждого слоя: '+str(exc))
            for key,pair in fields.items():
                if key=='wet' or key.startswith(('wet_','layer_')):
                    for edge in ('min','max'):
                        pair[edge].trace_add('write',update_thickness_display)
            update_thickness_display()

            dew_status=ttk.Label(
                group,text='Точка росы рассчитывается по температуре воздуха '
                           'и влажности (формула Магнуса).',
                wraplength=1010,justify='left')
            dew_status.grid(row=len(measurements)+3,column=0,
                            columnspan=3,sticky='w',pady=8)
            def update_dew_display(*_, inputs=fields, target=dew_status,values=samples,
                                   variant=n,recorded=locked):
                required=[inputs[k][edge].get().strip()
                          for k in ('air','surface','humidity')
                          for edge in ('min','max')]
                if not all(required):
                    target.configure(text='Точка росы: будет рассчитана '
                                     'после ввода воздуха и влажности.')
                    return
                try:
                    keys=('air','surface','humidity')
                    if recorded:
                        climate={key:values[key]['value'] for key in keys}|{'dew':recorded['dew']}
                    else:
                        from .measurement_ranges import validate_range_safety
                        entered={key:{edge:var.get().strip() for edge,var in inputs[key].items()} for key in keys}
                        validate_range_safety(variant,entered)
                        values.update(preview_values(entered,values,sample_scope(self.project.get(),self.number.get(),variant),strict=True))
                        climate={key:values[key]['value'] for key in keys}
                        climate['dew']=format(magnus_dew_point(climate['air'],climate['humidity']),'f')
                    label=('Расчётные значения. Воздух: '+climate['air']+' °C; поверхность: '+
                           climate['surface']+' °C; влажность: '+climate['humidity']+
                           ' %; точка росы: '+climate['dew']+' °C.')
                    try:validate_temperature_order(climate)
                    except Stop as exc:label+=' '+str(exc)
                    target.configure(text=label)
                except (Stop,ValueError,TypeError) as exc:
                    target.configure(text='Проверьте диапазоны: '+str(exc))
            for k in ('air','surface','humidity'):
                for edge in ('min','max'):
                    fields[k][edge].trace_add('write',update_dew_display)
            update_dew_display()
            # Detailed 3-coat material batches remain accessible ONLY when
            # an actual approved 3-layer form is selected. They are never
            # shown for the one-layer Kazakhstan act.
            details=None
            variant_forms[n]={'frame':group,'fields':fields,
                              'coats':coats,'details':details}

        def assigned_marks():
            result=[]
            for item in grid.get_children():
                vals=grid.item(item,'values')
                raw=str(vals[cols.index('akz')]).strip()
                if not raw:
                    value=None
                else:
                    try:value=int(raw)
                    except (TypeError,ValueError):value=raw
                result.append({'mark':str(vals[0]),'akz':value})
            return result

        def refresh_akz():
            try:visible=display_variants(assigned_marks(),current_profile)
            except Stop as exc:
                akz_notice.configure(text='Некорректный № АКЗ: '+str(exc))
                return
            # With a single original 1-coat form, show its blank group even
            # before the catalogue fills any current mark assignments.
            if not visible and len(variant_forms)==1:
                visible=list(variant_forms)
            for n,data in variant_forms.items():
                if n in visible:data['frame'].pack(fill='x',padx=10,pady=6)
                else:data['frame'].pack_forget()
            unsupported=[n for n in visible if n not in variant_forms]
            if unsupported:
                akz_notice.configure(text='Для текущих марок назначены АКЗ '+
                    ', '.join(map(str,unsupported))+
                    ', но нет соответствующих утверждённых рабочих форм. '
                    'Ничего не подставлено автоматически.')
            elif visible:
                akz_notice.configure(text='Показаны только применяемые '
                    'АКЗ: '+', '.join(map(str,visible))+
                    '. Пустые назначения марок не приравниваются к АКЗ №0.')
            else:
                akz_notice.configure(text='В справочнике нет подтверждённых '
                    'назначений АКЗ. Выберите действующие виды для марок.')
        from .automatic_acts import (calculate_design_characteristics,find_approved_geometry,current_geometry_inputs,
                                     apply_length_multipliers,length_multiplier,geometry_overrides,
                                     geometry_workbook_issue,requires_geometry_catalog,
                                     PROFILE_READ_ERRORS,_manual_dimension,round_pipe_dimensions,format_uzk_length)
        from .geometry_selection import GeometrySelection,geometry_choice_input
        def row_facts(item):
            row=dict(zip(cols,grid.item(item,'values')))
            for key in dimension_columns:row.pop(key)
            row.update(edits[row['mark']])
            choice=uzk_plan[row['mark']]
            row['uzk_manual_requested']=manual_control_input(row['uzk_quantity'],row['mark'],choice)
            row['uzk_quantity']=choice['uzk_quantity']+row['uzk_manual_requested']
            return row

        def geometry_row(row):
            return {**row,'uzk_quantity':current_design_quantity(row,uzk_plan[row['mark']])}

        def geometry_profile_input(row):
            registry,manual=current_geometry_inputs([row],uzk_plan)
            return geometry_choice_input(registry[0],manual[0])

        selection=None
        tried_selection=False
        selection_error=None
        geometry_path=None

        def geometry_selection():
            nonlocal selection,tried_selection,selection_error,geometry_path
            if not tried_selection:
                tried_selection=True
                try:
                    geometry_path=find_approved_geometry(self.cfg,require=True)
                    if geometry_path:selection=GeometrySelection(geometry_path,self.cfg,self.project.get())
                except PROFILE_READ_ERRORS as exc:
                    selection_error=exc
                    self.write(str(exc))
            return selection
        standard_status=ttk.Label(d,wraplength=1080,justify='left')
        standard_status.pack(fill='x',padx=12,pady=5)
        standard_text=''
        def standard_options(item):
            row,_=geometry_profile_input(row_facts(item))
            if row is None:
                return None
            available=geometry_selection()
            return available.options(row['profile']) if available else []
        def update_standards():
            nonlocal standard_text
            errors=[];pending=[]
            positive=False
            for item in grid.get_children():
                vals=list(grid.item(item,'values'))
                try:
                    entered=row_facts(item)
                    positive=positive or bool(geometry_row(entered)['uzk_quantity'])
                    registry,manual=current_geometry_inputs([entered],uzk_plan)
                    row,uses_registry=geometry_choice_input(registry[0],manual[0])
                    if row is None:continue
                    available=geometry_selection()
                    if available:
                        if uses_registry:
                            vals[4]=available.resolve(row['mark'],row['profile'],
                                                      saved_standard=row['standard'])
                        if requires_geometry_catalog(manual):
                            confirmed=available.manual_standard(manual[0],require_choice=False)
                            if not uses_registry:
                                vals[4]=confirmed
                            if not confirmed and not round_pipe_dimensions(row['profile']):
                                note=f"{row['mark']} ({row['profile']}): выберите ГОСТ для ручного УЗК."
                                if uses_registry:
                                    note+=f' «{vals[4]}» показан для реестровой части.'
                                pending.append(note)
                except Stop as exc:errors.append(str(exc))
                grid.item(item,values=vals)
            text=('Проверьте ГОСТ / НД по проекту. Для круглой трубы с несколькими стандартами подтвердите ГОСТ перед выпуском. '
                  'Двойной щелчок по размеру открывает значение до умножения. Очистите поле для автоподбора.')
            if not positive:
                text=('Новый УЗК не назначен.' if self.adding_marks()
                      else 'План УЗК — 0. ГОСТ / НД для расчёта УЗК не требуется.')
            if any(row.get('manual_limit') for row in uzk_plan.values()):
                text+='\nУЗК, шт: двойной щелчок для ручного назначения в пределах ВОМ. Явное обозначение круглой трубы в справочнике марки позволяет рассчитать L и S без строки в Профили.xlsx.'
            if positive and self.adding_marks():
                text+='\nПри корректировке L и S в таблице относятся к добавляемому контролю.'
            if pending:text+='\n'+'\n'.join(pending)
            if errors:text+='\n'+'\n'.join(errors)
            standard_text=text
            standard_status.configure(text=standard_text)
            return errors
        def changed_standard(item,col,old,new,*,picked):
            if col==4 and picked and new and selection:
                vals=list(grid.item(item,'values'))
                scope=messagebox.askyesnocancel('Область выбора ГОСТ',
                    'Применить «'+new+'» ко всем маркам с профилем '+str(vals[1])+'?\n'
                    'Да — общий выбор профиля (остальные индивидуальные исключения сохранятся).\n'
                    'Нет — индивидуальное исключение только для марки '+str(vals[0])+'.',parent=window)
                if scope is None:
                    vals[4]=old;grid.item(item,values=vals);return
                selection.choose(str(vals[0]),str(vals[1]),new,individual=not scope)
            if col==1 and new!=old:
                vals=list(grid.item(item,'values'))
                vals[4]=''
                grid.item(item,values=vals)
            if col==3:
                try:
                    row=row_facts(item)
                    grid.set(item,'uzk_quantity',row['uzk_quantity'])
                except Stop as exc:
                    grid.set(item,'uzk_quantity',old)
                    self.error(exc,parent=window)
            if col==9:
                try:
                    grid.set(item,'uzk_length_multiplier',length_multiplier(row_facts(item)))
                except Stop as exc:
                    grid.set(item,'uzk_length_multiplier',old)
                    self.error(exc,parent=window)
            if col in (1,3,4):update_standards()
            if col==2:refresh_akz()

        from collections import defaultdict
        from .automatic_acts import GEOMETRY_ORIGIN_LABELS
        rows_by_mark=defaultdict(list)
        for row in v.rows:rows_by_mark[str(row[0]).strip()].append(row)
        retained_by_mark=defaultdict(list)
        if self.adding_marks() and saved.get('uzk_retained_design'):
            from .amendment import retained_design
            for part in retained_design({'marks':saved['uzk_retained_marks'],
                                         'uzk_design':saved['uzk_retained_design']},uzk_plan):
                retained_by_mark[part['mark']].append(part)
        shown={}
        pipe_assignments=None

        def active_allocations(row):
            return [allocation[0] for allocation in current_geometry_inputs([row],uzk_plan)
                    if allocation[0]['uzk_quantity']]

        def calculate_groups(row,allocation):
            nonlocal pipe_assignments
            needs_source=requires_geometry_catalog([allocation])
            auto=geometry_selection() if needs_source else None
            manual=allocation['control_source']=='MANUAL'
            if needs_source and not auto and selection_error:
                raise geometry_workbook_issue(allocation,geometry_path or self.cfg.get('profiles_workbook'),selection_error)
            if auto and manual:
                auto.apply_manual_standards([allocation])
            if auto and round_pipe_dimensions(allocation['profile']) and pipe_assignments is None:
                from .catalog_assignments import current_assignments
                project=self.project.get()
                profile=model.profile(self.cfg,project)
                pipe_assignments=(current_assignments(profile['catalog'],profile['catalog_sha256'],uzk_plan)
                                  if profile.get('catalog') else {})
            parts=calculate_design_characteristics(
                replace(v,rows=tuple(rows_by_mark[row['mark']])),{'marks':[allocation]},
                auto.path if auto else None,expected_sha=auto.pin if auto else None,
                approved_rows=auto.known if auto else None,manual_auto=manual,verify_source=False,
                project_assignments=pipe_assignments)
            return apply_length_multipliers(parts,[row])

        def raw_dimension(row,origin,index,key,part):
            if row.get('uzk_geometry_overrides') is None and index==1:
                allocations=active_allocations(row)
                if allocations and origin==allocations[-1]['control_source'] and row.get('uzk_'+key):
                    return str(row['uzk_'+key])
            overrides=geometry_overrides({**row,'control_source':origin})
            if key in overrides.get(str(index),{}):
                return str(overrides[str(index)][key])
            return part.get('base_length_mm' if key=='length_mm' else key,'')

        def change_dimension(item,origin,index,key,value,parent):
            row=row_facts(item)
            value=value.strip()
            if value:
                try:_manual_dimension({key:value,'mark':row['mark']},key,('L' if key=='length_mm' else 'S')+str(index))
                except Stop as exc:self.error(exc,parent=parent);return
            overrides=deepcopy(row.get('uzk_geometry_overrides') or {})
            if row.get('uzk_geometry_overrides') is None:
                legacy={field:row['uzk_'+field] for field in ('length_mm','thickness_mm') if row.get('uzk_'+field)}
                if legacy:
                    overrides[active_allocations(row)[-1]['control_source']]={'1':legacy|{'standalone':True}}
            groups=overrides.setdefault(origin,{})
            group=groups.setdefault(str(index),{})
            if value:group[key]=value
            else:group.pop(key,None)
            if not {'length_mm','thickness_mm'}<=group.keys():group.pop('standalone',None)
            elif index==1 and not shown[item][0].get(origin):group['standalone']=True
            if not group:groups.pop(str(index))
            if not groups:overrides.pop(origin)
            edits[row['mark']]={'uzk_geometry_overrides':overrides,'uzk_length_mm':'','uzk_thickness_mm':''}

        def preview_geometry(item):
            row=row_facts(item)
            groups={}
            errors=[]
            for allocation in active_allocations(row):
                origin=allocation['control_source']
                try:
                    groups[origin]=calculate_groups(row,allocation)
                except Stop as exc:
                    errors.append(str(exc))
                    groups[origin]=[]
            shown[item]=(groups,errors)
            origin=next(iter(groups),None)
            parts=groups.get(origin,[])
            if origin is None and retained_by_mark.get(row['mark']):
                history=retained_by_mark[row['mark']]
                historical_origin=history[0].get('control_source','REGISTRY')
                parts=[part for part in history if part.get('control_source','REGISTRY')==historical_origin]
            for pos,column in enumerate(dimension_columns):
                index=pos//2+1
                key='length_mm' if pos%2==0 else 'thickness_mm'
                value=parts[index-1][key] if index<=len(parts) else ''
                if key=='length_mm' and value:
                    value=format_uzk_length(value)
                if origin and not parts:
                    value=raw_dimension(row,origin,index,key,{})
                grid.set(item,column,str(value).replace('.',','))

        def select_geometry(*_):
            selected=grid.selection()
            groups,errors=shown.get(selected[0],({},[])) if selected else ({},[])
            history=retained_by_mark.get(grid.set(selected[0],'mark')) if selected else None
            note=''
            if groups:
                origin=next(iter(groups))
                note='В столбцах L/S: '+GEOMETRY_ORIGIN_LABELS[origin]+'.'
                if len(groups)>1 or any(len(parts)>2 for parts in groups.values()):
                    note+=' Все части контроля доступны по кнопке «Группы УЗК…».'
            if history:
                if not groups:note='В столбцах L/S: ранее учтённый УЗК.'
                note+=' Ранее учтённая геометрия доступна по кнопке «Группы УЗК…».'
            standard_status.configure(text='\n'.join(filter(None,[standard_text,note,*errors])))
            groups_button.configure(state='normal' if groups or history else 'disabled')

        def refresh_geometry():
            for item in grid.get_children():preview_geometry(item)
            select_geometry()

        def groups_dialog():
            item=grid.selection()[0]
            mark=grid.set(item,'mark')
            dialog=tk.Toplevel(window)
            dialog.title('Группы УЗК — '+mark)
            dialog.transient(window)
            self.fit(dialog,710,380)
            buttons=ttk.Frame(dialog,padding=8)
            buttons.pack(side='bottom',fill='x')
            ttk.Label(dialog,text='Двойной щелчок — размер до умножения. Очистите поле для автоподбора.',
                      wraplength=670).pack(anchor='w',padx=10,pady=8)
            frame=ttk.Frame(dialog,padding=8)
            frame.pack(fill='both',expand=True)
            groups_grid=ttk.Treeview(frame,columns=('origin','group','length_mm','thickness_mm'),show='headings',height=7)
            for key,label,width in zip(groups_grid['columns'],('Контроль','Группа','L, мм','S, мм'),(190,70,120,100)):
                groups_grid.heading(key,text=label)
                groups_grid.column(key,width=width)
            scrollbar=ttk.Scrollbar(frame,command=groups_grid.yview)
            groups_grid.configure(yscrollcommand=scrollbar.set)
            scrollbar.pack(side='right',fill='y')
            groups_grid.pack(fill='both',expand=True)
            group_rows={}
            status=ttk.Label(dialog,wraplength=670)
            def fill():
                group_rows.clear()
                for child in groups_grid.get_children():groups_grid.delete(child)
                grouped,errors=shown[item]
                row=row_facts(item)
                for origin,parts in grouped.items():
                    overrides=geometry_overrides({**row,'control_source':origin})
                    indices=set(range(1,len(parts)+1))|{int(index) for index in overrides}|{1}
                    for index in sorted(indices):
                        part=parts[index-1] if index<=len(parts) else {}
                        length=(format_uzk_length(part['length_mm']) if part else
                                raw_dimension(row,origin,index,'length_mm',part))
                        thickness=part.get('thickness_mm') or raw_dimension(row,origin,index,'thickness_mm',part)
                        child=groups_grid.insert('','end',values=(GEOMETRY_ORIGIN_LABELS[origin],index,
                            str(length).replace('.',','),str(thickness).replace('.',',')))
                        group_rows[child]=(origin,index,part)
                for part in retained_by_mark.get(mark,[]):
                    label='Учтённый · '+GEOMETRY_ORIGIN_LABELS[part.get('control_source','REGISTRY')]
                    groups_grid.insert('','end',values=(label,part.get('geometry_group',''),
                                                       format_uzk_length(part['length_mm']),part['thickness_mm'].replace('.',',')))
                status.configure(text='\n'.join(errors))
            def edit_value(child,col):
                origin,index,part=group_rows[child]
                return raw_dimension(row_facts(item),origin,index,groups_grid['columns'][col],part)
            def edited(child,col,old,new,*,picked):
                origin,index,_=group_rows[child]
                change_dimension(item,origin,index,groups_grid['columns'][col],new,dialog)
                update_standards()
                refresh_geometry()
                fill()
            self.editable(groups_grid,immutable={0,1},on_cell_change=edited,editor_value=edit_value,
                          can_edit=lambda child,col:child in group_rows)
            def close_groups(_=None):
                pending=groups_grid._pending_editor_commit
                if pending:pending()
                dialog.destroy()
                window.grab_set()
                grid.focus_set()
                return 'break'
            ttk.Button(buttons,text='Закрыть',command=close_groups).pack(side='right')
            status.pack(fill='x',padx=10)
            dialog.protocol('WM_DELETE_WINDOW',close_groups)
            dialog.bind('<Escape>',close_groups)
            fill()
            dialog.grab_set()
            groups_grid.focus_set()

        groups_button=ttk.Button(footer,text='Группы УЗК…',command=groups_dialog,state='disabled')
        groups_button.pack(side='left',padx=6)

        def table_dimension(item,col):
            groups,_=shown[item]
            origin=next(iter(groups))
            index=(col-5)//2+1
            key='length_mm' if col%2 else 'thickness_mm'
            parts=groups[origin]
            return origin,index,key,parts[index-1] if index<=len(parts) else {}

        def edit_value(item,col):
            if 5<=col<=8:
                return raw_dimension(row_facts(item),*table_dimension(item,col))
            return grid.item(item,'values')[col]

        def edited(item,col,old,new,*,picked):
            if 5<=col<=8:
                origin,index,key,_=table_dimension(item,col)
                change_dimension(item,origin,index,key,new,window)
                update_standards()
            else:
                changed_standard(item,col,old,new,picked=picked)

        def can_edit(item,col):
            choice=uzk_plan[grid.set(item,'mark')]
            if col==3:return bool(choice.get('manual_limit'))
            if col==4:return geometry_profile_input(row_facts(item))[0] is not None
            if 5<=col<=8:
                groups,_=shown[item]
                first=next(iter(groups.values()),None)
                return first is not None and (col<=6 or len(first)>1)
            if col==9:return bool(active_allocations(row_facts(item)))
            return not choice.get('amendment_original')

        update_standards()
        refresh_geometry()
        self.editable(grid,immutable={0},on_change=refresh_geometry,choices={4:standard_options},
                      on_cell_change=edited,can_edit=can_edit,advance=(3,5,6,7,8,9),editor_value=edit_value)
        grid.bind('<<TreeviewSelect>>',select_geometry)
        refresh_akz()

        def go_back():
            """Save all entered values to this session, including partial
            ranges, without issuing any certificate or changing Excel.
            """
            try:
                # A visible Treeview cell may still be in an Entry editor.
                # Explicitly commit it; mouse clicks on a Tk button do not
                # consistently trigger FocusOut on every Windows theme.
                pending=getattr(grid,'_pending_editor_commit',None)
                if callable(pending):pending()
                from .simple_facts import save_screen_draft
                from .fact_defaults import remember_defaults
                visible=[row_facts(item) for item in grid.get_children()]
                climate_drafts={}
                for n,info in variant_forms.items():
                    values={
                        'coats':info['coats'],
                        'air':{},'surface':{},'humidity':{},
                        'layer_intervals':[],
                    }
                    for k in ('air','surface','humidity',*(['wet'] if info['coats']==1 else [])):
                        values[k]={edge:info['fields'][k][edge].get().strip()
                                   for edge in ('min','max')}
                    if info['coats'] in (1,2,3):
                        for i in range(1,info['coats']+1):
                            key='layer_'+str(i)
                            values['layer_intervals'].append(
                                {'layer':i,**{
                                    edge:info['fields'][key][edge].get().strip()
                                    for edge in ('min','max')
                                }})
                        if info['coats'] in (2,3):
                            values['wet_intervals']=[]
                            for i in range(1,info['coats']+1):
                                key='wet_'+str(i)
                                values['wet_intervals'].append(
                                    {'layer':i,**{
                                        edge:info['fields'][key][edge].get().strip()
                                        for edge in ('min','max')
                                    }})
                    details=info['details']
                    if details is not None:
                        detailkeys=('layer','material','paint_batch',
                                    'hardener_batch','color',
                                    'application_date','time_start','time_end',
                                    'wet_average')
                        saved_rows=[]
                        for item in details.get_children():
                            vals=dict(zip(detailkeys,details.item(item,'values')))
                            if any(str(vals[k]).strip() for k in detailkeys[1:]):
                                vals['layer']=int(vals['layer'])
                                saved_rows.append(vals)
                        if saved_rows:values['layer_details']=saved_rows
                    climate_drafts[str(n)]=values
                draft=save_screen_draft(
                    saved,self.project.get(),self.number.get(),
                    self.cfg.get('training',False),
                    visible,hidden_fields,climate_drafts,
                )
                draft['akz_preview']={
                    key:deepcopy(recorded_samples(retained[int(key)])) if int(key) in retained
                    else preview_values(values,previews.get(key,{}),sample_scope(self.project.get(),self.number.get(),key))
                    for key,values in climate_drafts.items()}
                self.facts=draft
                try:
                    if selection:
                        selection.verify_source()
                        self.cfg=selection.settings()
                    self.cfg['last_project']=self.project.get()
                    save_settings(self.settings_path(),self.cfg)
                    remember_defaults(self.project.get(),self.cfg.get('training',False),scope,draft)
                except (Stop,OSError) as exc:
                    self.write('Ввод сохранён в заявке. Не удалось обновить настройки объекта: '+str(exc))
                self.invalidate()
                window.destroy()
                self.write('Введённые марки и диапазоны АКЗ сохранены '
                           'в текущей заявке. Реестр не изменён. '
                           'Проверка достоверности и комплектности '
                           'выполняется при «Сформировать пакет».')
            except Exception as exc:self.error(exc,parent=window)
        window.protocol('WM_DELETE_WINDOW',go_back)
        def escape(_):
            go_back()
            return 'break'
        window.bind('<Escape>',escape)

    def editable(self,tree,immutable=set(),on_change=None,choices=None,on_cell_change=None,can_edit=None,
                 advance=(),editor_value=None):
        tree._pending_editor_commit=None
        def edit(event):
            item=tree.identify_row(event.y);column=tree.identify_column(event.x)
            if not item or not column:return
            try:open_cell(item,int(column[1:])-1)
            except Stop as exc:self.error(exc,parent=tree.winfo_toplevel())

        def open_cell(item,col,*,reveal=False):
            pending=tree._pending_editor_commit
            if pending is not None:pending()
            if col<0 or col in immutable or (can_edit and not can_edit(item,col)):return False
            column=f'#{col+1}'
            if reveal:
                widths=[tree.column(key,'width') for key in tree['columns']]
                pos=sum(widths[:col])
                box=tree.bbox(item,column)
                if not box or box[0]<0 or box[0]+box[2]>tree.winfo_width():
                    tree.xview_moveto(pos/sum(widths))
                    tree.update_idletasks()
            box=tree.bbox(item,column)
            if not box:return False
            x,y,w,h=box
            if col in (choices or {}):
                options=choices[col](item)
                if options is None:return
                if not options:
                    self.error('Нет утверждённого ГОСТ для профиля этой марки.',
                               parent=tree.winfo_toplevel())
                    return
                entry=ttk.Combobox(tree,values=options,state='readonly')
                current=tree.item(item,'values')[col]
                entry.set(current if current in options else '')
            else:
                initial=editor_value(item,col) if editor_value else tree.item(item,'values')[col]
                entry=ttk.Entry(tree);entry.insert(0,initial)
            entry.place(x=x,y=y,width=w,height=h);entry.focus_set()
            if col in advance:entry.selection_range(0,'end')
            def done(e=None,*,picked=False):
                if not entry.winfo_exists():return
                values=list(tree.item(item,'values'))
                old=values[col]
                if col not in (choices or {}) or picked:
                    values[col]=entry.get()
                changed=col in (choices or {}) or editor_value is None or str(values[col])!=str(initial)
                if changed:tree.item(item,values=values)
                tree._pending_editor_commit=None
                entry.destroy()
                if changed:
                    if on_cell_change:on_cell_change(item,col,old,values[col],picked=picked)
                    if on_change:on_change()
            tree._pending_editor_commit=done
            def lost_focus(e=None):
                if col not in (choices or {}):
                    done(e);return
                # A native ttk popup takes focus while the operator chooses.
                # Destroying its editor here would close the list immediately.
                def finish_unposted():
                    if not entry.winfo_exists():return
                    popup=entry.tk.call('ttk::combobox::PopdownWindow',str(entry))
                    if entry.tk.getboolean(entry.tk.call('winfo','ismapped',popup)):return
                    done()
                entry.after_idle(finish_unposted)
            def next_cell(_):
                done()
                for target in advance[advance.index(col)+1:]:
                    if open_cell(item,target,reveal=True):break
                else:tree.focus_set()
                return 'break'
            entry.bind('<Return>',next_cell if col in advance else done)
            if col in advance:entry.bind('<Tab>',next_cell)
            entry.bind('<FocusOut>',lost_focus)
            if col in (choices or {}):entry.bind('<<ComboboxSelected>>',lambda event:done(event,picked=True))
            return True
        tree.bind('<Double-1>',edit)

    def catalog(self):
        if self.active:return
        target=filedialog.asksaveasfilename(title='НОВЫЙ черновик справочника',defaultextension='.xlsx',initialfile='Черновик справочника марок.xlsx')
        if target:self.run('catalog',{'vom':self.vom.get(),'target':target},lambda r:self.write('Черновик: '+r['path']+'; профиль/краска/АКЗ пустые.'))

    def check(self):
        """Validate current measurements, then issue without a preliminary PDF."""
        if self.active:return
        if self.plan:return self.review_direct()
        try:
            if not self.project.get() or not self.number.get() or not self.vom.get():
                raise Stop('Выберите объект, исходный паспорт и введите отгрузочную ВОМ.')
            from .owner_control import engineering_facts
            current=engineering_facts(self.shipment_facts(),model.profile(self.cfg,self.project.get()))
            self.run('check',{'cfg':self.cfg,'project':self.project.get(),
                              'number':self.number.get(),'vom':self.vom.get(),
                              'facts':current,'new':self.new.get(),'amend':self.adding_marks(),
                              'amendment_rows':getattr(self,'amendment_rows',None) if self.adding_marks() else None,
                              'retention_confirmation':getattr(self,'retention_confirmation',None)
                              if self.adding_marks() else None},self.checked)
        except Exception as exc:
            self.error(exc, task='check')

    def preliminary_ready(self,result):
        self.preliminary=result;self.preview_pdf=result['preview_pdf']
        self.last_output_folder=result['folder'];self.last_output_project=self.project.get()
        self.write('Предварительный комплект подготовлен: '+str(result['files'])+' файлов, PDF '+str(result['pages'])+' страниц. Рабочие Excel не изменены.')
        for role,reason in result.get('blocked_documents',{}).items():self.write(role+': '+reason)
        self.buttons[0].configure(text='Просмотреть и подтвердить')
        self.review_preliminary()

    def review_preliminary(self):
        if not self.preliminary or not self.preview_pdf:return
        try:open_external(self.preview_pdf)
        except Exception as exc:
            self.error(Stop('Не удалось открыть предварительный PDF: '+str(exc),
                            diagnostic_code='PDF_OPEN',file=self.preview_pdf));return
        summary=self.preliminary['summary']
        text=('Проект: '+self.project.get()+'\nПаспорт: '+self.number.get()+'\nДата отгрузки: '+self.shipment_date.get()+
              '\n'+str(summary['quantity'])+' изделий / '+summary['mass_kg']+' кг / '+summary['area_m2']+' м²'+
              '\nПапка просмотра: '+self.preliminary['folder']+
              '\n\nПроверьте все страницы предварительного PDF. Исторические заключения и подписи образца не подтверждают текущий контроль. После одного подтверждения программа независимо проверит текущие факты и право записи. При их отсутствии выпуск будет запрещён. Подтверждаете выпуск?')
        if not messagebox.askyesno('Предварительный просмотр и выпуск',text):
            self.write('Выпуск отменён. Предварительный комплект сохранён; рабочие Excel не изменены.');return
        try:
            from .owner_control import engineering_facts
            engineering_facts(self.shipment_facts(),model.profile(self.cfg,self.project.get()))
        except Stop as exc:
            self.error('Выпуск пока невозможен: '+str(exc));return
        self.preliminary=None;self.preview_pdf=None
        self.check()

    def drafted(self,result):
        self.plan=None
        self.preview_pdf=result['preview_pdf']
        self.last_output_folder=result['folder'];self.last_output_project=self.project.get()
        summary=result['summary']
        self.write('ЧЕРНОВОЙ ПАКЕТ: '+str(summary['marks'])+' марок / '+
                   str(summary['quantity'])+' изделий / '+str(summary['mass_kg'])+
                   ' кг / '+str(summary['area_m2'])+' м²; план УЗК '+
                   str(summary['uzk_quantity'])+' шт. '+str(result['files'])+
                   ' файлов, PDF '+str(result['pages'])+' стр.\n'+result['folder'])
        for note in result['notes']:self.write(note)
        self.progress.configure(text='Черновики готовы. Реестр не изменён. Официальный выпуск не выполнен.')
        message=('Подготовлены редактируемые черновики и общий PDF.\n'
                 'Результаты нового контроля не утверждены. Данные эталона '
                 'сохранены как образец и требуют проверки.\n'
                 'Реестр и общий УЗК не изменены. Это НЕ подтверждение выпуска.\n\n'+
                 result['folder']+'\n\nОткрыть черновой PDF?')
        if messagebox.askyesno('Черновой пакет — без выпуска',message):
            try:open_external(self.preview_pdf)
            except OSError as exc:
                self.error(Stop('Не удалось открыть PDF: '+str(exc),
                                diagnostic_code='PDF_OPEN',file=self.preview_pdf))
        else:self.write('Просмотр отложен. Черновики сохранены; выпуск не выполнялся.')

    def check_official(self):
        """Retained strict flow for already supplied, current verified facts."""
        if self.active:return
        if self.plan and self.preview_pdf:
            self.review_preview()
            return
        if not all(self.cfg.get(k) for k in ('registry','documents','output')):
            self.error('Сначала выберите рабочие пути в «Настройки путей».');return
        if not self.project.get() or not self.number.get() or not self.vom.get():
            self.error('Выберите объект, паспорт и отгрузочную ВОМ.');return
        if not self.facts:
            if self.new.get():
                try:
                    from .registry_dates import require_new_date_formulas
                    r=model.read_registry(self.cfg['registry'])
                    require_new_date_formulas(self.cfg['registry'],r,model.select(r,self.project.get()))
                except Exception as exc:
                    self.error(str(exc));return
            self.error('Откройте «Фактические результаты» и проверьте сведения '
                       'текущей отгрузки. Старые протоколы не подставляются.')
            return
        from .simple_facts import prepare_for_check
        from .working_facts import apply_current_controls
        try:
            if not self.facts.get('evidence') and not self.facts.get('current_controls'):
                raise Stop('Официальный выпуск запрещён: отсутствуют достоверные текущие результаты ВИК/УЗК и подтверждённые измерения АКЗ. Образец исходного паспорта не является новым контролем. Предварительный PDF сохранён; три рабочих файла не изменены.')
            self.facts=self.shipment_facts()
            current=apply_current_controls(self.facts) if self.facts.get('current_controls') else dict(self.facts)
            confirmed_facts=prepare_for_check(current)
        except Exception as exc:
            self.error(exc)
            return
        self.run('check',{'cfg':self.cfg,'project':self.project.get(),
                          'number':self.number.get(),'vom':self.vom.get(),
                          'facts':confirmed_facts,
                          'new':self.new.get()},self.checked)

    def checked(self,result):
        self.plan=result['plan']
        self.facts=result['data']['facts']
        d=result['data']
        warnings=(d.get('accounting') or {}).get('stock_warnings',[])
        if warnings:self.write('Предупреждение: некорректное B у '+str(len(warnings))+' марок вне текущей ВОМ. Их количества не исправлены. История F+ всех марок проверена.')
        self.write(f"Данные проверены: {d['project']} | {d['number']} | "
                   f"{d['marks']} марок / {d['quantity']} изделий / "
                   f"{d['mass_kg']} кг. Дата паспорта: {d['date']}.")
        self.run('prepare',{'path':self.plan},self.prepared)
    def prepare(self):self.run('prepare',{'path':self.plan},self.prepared)
    def verify(self):self.run('verify',{'path':self.plan,'preview':False},self.verified)
    def verified(self,result):
        if result.get('preview_pdf') or not result.get('ready_to_confirm'):
            self.error('Неверная проверка итоговых документов: предварительный PDF не требуется.')
            return
        self.preview_pdf=None
        self.buttons[0].configure(text='Подтвердить выпуск')
        self.review_direct()

    def review_direct(self):
        """One explicit authorization before final PDF and any registry writes."""
        if not self.plan or self.active or self.preview_pdf:return
        try:
            d=read(self.plan)
            verified=read(Path(self.plan).parent/'verified.json')
            if (verified.get('plan_seal')!=d['seal']
                    or verified.get('preview_pdf') is not None
                    or not verified.get('documents')):
                raise Stop('Комплект ещё не прошёл проверку Word/Excel.')
        except Exception as exc:
            self.error(exc);return
        if d.get('date_change'):
            from .date_change import changed_controls
            old=d['date_change']['old_date']
            controls=changed_controls(d)
            changes=''.join(f"\n{label} {d['date_change']['old_dates'][key]} → {d['facts'][key]}"
                            for key,label in controls)
            edited=d['date_change'].get('changed_documents',[])
            warning=('\n\nИзменённые документы: '+', '.join(edited)+
                     '. Ручные правки сохранятся в архиве и не попадут в новый комплект.' if edited else '')
            dates='\n\nПодтверждаете, что указанные новые даты соответствуют фактическому контролю?' if controls else ''
            if messagebox.askyesno('Подтверждение изменения даты',
                f"Паспорт №{d['number']}. Изменить дату {old} на {d['date']}?\n"
                f'Номер паспорта сохраняется.{changes}\n'
                'Текущий комплект сохраняется в архиве. Остатки УЗК и состав отгрузки сохраняются.'
                +warning+dates,
                parent=self.root):
                self.issue(replace_edited_documents=bool(edited),confirmed_control_dates=bool(controls))
            else:self.invalidate()
            return
        accounting=d.get('accounting') or {}
        message=('Формирование итогового комплекта БЕЗ предварительного PDF.\n'
                 'Объект: '+str(d['project'])+'\n'
                 'Паспорт: '+str(d['number'])+'\n'
                 'Дата: '+str(d['date'])+'\n'
                 +str(d['marks'])+' марок / '+str(d['quantity'])+' изделий / '
                 +str(d['mass_kg'])+' кг / '+str(d['area_m2'])+' м²\n'
                 'Путь к рабочему реестру: '+str(d['registry'])+'\n'
                 'Папка итогового комплекта: '+str(d['target'])+'\n'
                 +('Корректируется существующий паспорт. Исходный комплект переносится в архив операции.\n'
                   if d.get('amendment') else '')
                 +('Предупреждение: '+str(len(accounting.get('stock_warnings',[])))
                   +' ошибок B вне ВОМ (данные сохраняются).\n'
                   if accounting.get('stock_warnings') else '')
                 +('Справочник: '+str(accounting['catalog'])+'\n'
                   'Общий УЗК: '+str(accounting['uzk'])+'\n'
                   'Списание УЗК: '+str(sum(accounting['controls'].values()))+' шт.\n'
                   if accounting else '')
                 +('Возврат УЗК: '+str(sum(accounting.get('refunds',{}).values()))+' шт.\n'
                   if d.get('amendment') else '')
                 +'\nПрограмма уже проверила Word и Excel. Предварительный PDF '
                 'не создаётся и не открывается. После подтверждения программа '
                 'сформирует ИТОГОВЫЙ PDF, проверит документы и только затем '
                 'запишет отгрузку в три Excel с резервными копиями.\n\n'
                 'Вы подтверждаете реальные результаты контроля, правильность '
                 'ВОМ и право на официальный выпуск БЕЗ предварительного '
                 'просмотра PDF.\n'+statement_for(d.get('facts',{}))+
                 '\n\nПодтвердить выпуск?')
        if not messagebox.askyesno('Подтверждение итогового выпуска',message):
            self.write('Выпуск отменён до записи. Рабочие Excel не изменены.')
            return
        self.issue()

    def open_documents(self):
        """Open the latest completed passport or the current prepared drafts."""
        candidates=[]
        if self.last_output_folder and self.last_output_project==self.project.get():
            candidates.append(Path(self.last_output_folder))
        if self.plan:
            preview=Path(self.plan).parent/'preview.json'
            if preview.is_file():
                folder=Path(read(preview)['pdf']).parent
                if folder.is_dir() and not folder.is_symlink():
                    open_external(folder);return
            candidates.append(Path(self.plan).parent/'documents')
        for folder in candidates:
            if folder.is_dir() and not folder.is_symlink():
                try:
                    open_external(str(folder))
                except OSError as exc:
                    self.error('Не удалось открыть папку документов: '+str(exc))
                return
        messagebox.showinfo('Документы','Комплект пока не сформирован. '
                            'После подготовки Word/Excel здесь откроется '
                            'папка паспорта.')

    def issue(self,**date_confirmation):
        if not self.plan or self.active:return
        # The operator explicitly approved either a PDF review or direct issue.
        # No second confirmation is added.
        direct_issue=not bool(self.preview_pdf)
        d=read(self.plan)
        self.run('confirm',{'path':self.plan,
                            'responsible':d['facts'].get('responsible',''),
                            'reviewed':not direct_issue,
                            'direct_issue':direct_issue,
                            'approved':True,
                            'current_control':not bool(d.get('date_change')),**date_confirmation},
                 lambda r:self.run('release',{'path':self.plan},self.released))
    def released(self,r):self.run('commit',{'path':self.plan,'release_result':self.result_path},self.committed)
    def committed(self,r):self.run('readback',{'journal':r['journal']},lambda v:self.run('complete',{'journal':r['journal'],'readback_result':self.result_path},self.completed))
    def completed(self,r):
        correcting=self.plan and read(self.plan).get('date_change')
        if r.get('folder'):
            self.last_output_folder=str(r['folder'])
            self.last_output_project=self.project.get()
        self.write('Комплект выпущен. Документы и PDF: '+str(r.get('folder','')))
        # Store preferences only for an actually completed production issue.
        # Old protocols, measurement thicknesses, dates and approvals never
        # become facts of the next passport.
        if not correcting and r.get('state')=='ГОТОВО' and not self.cfg.get('training') and self.facts.get('kind')=='ACTUAL':
            try:
                if akz_presets.remember(self.project.get(),self.facts.get('climates',[]),self.facts.get('akz_date')):
                    self.write('Последние климатические показатели и диапазоны слоёв сохранены только для объекта '+self.project.get()+'.')
            except Exception as exc:
                self.write('Выпуск завершён, но сохранить подсказки АКЗ не удалось: '+str(exc))
        messagebox.showinfo('Комплект готов','Word, Excel и общий PDF сохранены. Учёт отгрузки проверен.\n\n'+str(r.get('folder','')));self.facts={};self.invalidate();self.refresh()
    def recovery(self):
        if self.active:return
        try:
            paths=core.pending(self.cfg['registry'])
            if not paths:messagebox.showinfo('Восстановление','Незавершённых операций нет.',parent=self.root);return
            entries=[]
            for path in sorted(paths):
                state=core.journal_read(path)
                target=state.get('target',str(path))
                identity=f"{state['project']} · паспорт №{state['number']}" if state.get('project') and state.get('number') else target
                entries.append((str(path),state['phase'],target,identity))
            index=1
            if len(entries)>1:
                choices='\n'.join(f'{i}. {identity} ({phase})' for i, (_,phase,_,identity) in enumerate(entries,1))
                index=simpledialog.askinteger('Выбор операции',choices+'\nВведите номер операции.',
                                              parent=self.root,minvalue=1,maxvalue=len(entries))
                if index is None:return
            journal,phase,target,identity=entries[index-1]
            from .diagnostic_ui import guarded_recovery
            if guarded_recovery(self,journal,phase):return
            label=f'{identity}\nФаза: {phase}\nЖурнал: {journal}'
            if phase=='NEEDS_READBACK':
                choice=messagebox.askyesnocancel('Выпуск ожидает проверки',label+
                    '\nДа — повторить контрольное чтение Word и Excel и завершить выпуск. '
                    'Нет — перейти к подтверждению отката. Отмена — закрыть окно.',parent=self.root)
                if choice is None:return
                if choice:
                    def finish(result):
                        self.write('Контрольное чтение и завершение выпуска выполнены: '+target)
                        self.refresh()
                    self.run('readback',{'journal':journal},
                             lambda result:self.run('complete',{'journal':journal,'readback_result':self.result_path},finish))
                    return
            if messagebox.askyesno('Откат незавершённой операции',label+
                    '\nПодтвердите откат. Восстановление проверит SHA рабочих файлов.',parent=self.root):
                self.run('recover',{'journal':journal},lambda r:self.write(r))
        except Exception as exc:self.error(exc)

    def run(self,task,request,callback):
        if self.active:return
        root=local_root()/'gui-jobs'/uuid4().hex;root.mkdir(parents=True)
        save(root/'request.json',request)
        prefix=[sys.executable] if getattr(sys,'frozen',False) else [sys.executable,'-B',str(Path(__file__).resolve().parents[1]/'production.py')]
        self.active=subprocess.Popen(prefix+['--task',task,'--request',str(root/'request.json'),'--result',str(root/'result.json')],creationflags=getattr(subprocess,'CREATE_NO_WINDOW',0))
        for widget in (self.projects,self.numbers,self.new_widget,self.vom_widget,self.source_numbers,self.shipment_entry):widget.configure(state='disabled')
        states=[b['state'] for b in self.buttons]
        for b in self.buttons:b.configure(state='disabled')
        self._job_message=None
        labels={'check':'Проверяются исходные данные','prepare':'Формируются Word и Excel','verify':'Проверяются Word и Excel','confirm':'Сохраняется ваше подтверждение','release':'Готовятся окончательные документы','commit':'Сохраняется отгрузка с резервными копиями','readback':'Проверяется запись отгрузки','complete':'Завершается сохранение','recover':'Восстанавливается незавершённая операция'}
        self.progress.configure(text=labels.get(task,'Выполняется операция')+'. Дождитесь завершения.');self.root.after(500,lambda:self.poll(root,task,callback,states))
    def poll(self,root,task,callback,states,result_deadline=None):
        if self.active.poll() is None:
            try:
                progress=read(root/'progress.json')
                message=progress.get('message') if isinstance(progress,dict) else None
                if isinstance(message,str) and message!=getattr(self,'_job_message',None):
                    self._job_message=message
                    self.progress.configure(text=message+'. Дождитесь завершения.')
            except (OSError,ValueError):
                pass
            self.root.after(500,lambda:self.poll(root,task,callback,states));return
        if result_deadline is None:result_deadline=time.monotonic()+5
        error=None
        try:
            result=read(root/'result.json')
        except (PermissionError,FileNotFoundError) as exc:
            if time.monotonic()<result_deadline:
                self.root.after(100,lambda:self.poll(root,task,callback,states,result_deadline))
                return
            error=exc
        except (OSError,ValueError) as exc:
            error=exc
        code=self.active.returncode;self.active=None
        self.projects.configure(state='readonly');self.numbers.configure(state='readonly');self.new_widget.configure(state='normal');self.vom_widget.configure(state='normal')
        self.source_numbers.configure(state='readonly');self.shipment_entry.configure(state='normal' if self.new.get() else 'disabled')
        try:
            if error is not None:raise error
            r=result;self.result_path=str(root/'result.json')
            if code or r['status']!='PASS':raise Stop(str(r.get('error',r)))
            for b,state in zip(self.buttons,states):b.configure(state=state)
            self.progress.configure(text='Проверка завершена.');callback(r)
        except Exception as exc:
            self.invalidate()
            self.progress.configure(text='Операция остановлена. Откройте сообщение об ошибке.')
            self.report_worker_error(exc, root, task, result if error is None else None)
            if task in ('commit','readback','complete','recover'):
                self.write('Проверьте состояние выпуска в окне «Незавершённые операции / восстановление».')

    def report_worker_error(self, exc, root, task, result):
        try:
            request=read(root/'request.json')
        except (OSError, ValueError):
            request={}
        result=result if isinstance(result, dict) else {}
        worker=result.get('worker_result') or result
        worker=worker if isinstance(worker, dict) else {}
        diagnostic=worker.get('diagnostic') if worker.get('error')==str(exc) else None
        self.error(diagnostic or exc, task=task, request=request,
                   context={'job':str(root), 'office_supervisor':result.get('office_supervisor'),
                            'Завершение Office':worker.get('cleanup_error')})

    def prepared(self,result):
        self.write('Word и Excel подготовлены: '+str(result['files'])+' файлов.')
        self.run('verify',{'path':self.plan,'preview':False},self.verified)


    def review_preview(self):
        if not self.preview_pdf or not self.plan:return
        try:
            d=read(self.plan)
            open_external(self.preview_pdf)
        except Exception as exc:
            self.error(Stop('Не удалось открыть подготовленный PDF: '+str(exc),
                            diagnostic_code='PDF_OPEN',file=self.preview_pdf))
            return
        message=('Выпуск комплекта документов\n'
                 'Проект: '+str(d['project'])+'\n'
                 'Номер: '+str(d['number'])+'\n'
                 'Дата паспорта: '+str(d['date'])+'\n'+
                 str(d['marks'])+' марок / '+str(d['quantity'])+' изделий / '+str(d['mass_kg'])+' кг / '+str(d['area_m2'])+' м²\n'+
                 'Реестр: '+str(d['registry'])+'\n'
                 'Папка результата: '+str(d['target'])+'\n'+
                 ('Предупреждение: '+str(len(d['accounting'].get('stock_warnings',[])))+' проблемных строк B вне текущей ВОМ. Их данные не исправляются.\n' if (d.get('accounting') or {}).get('stock_warnings') else '')+
                 (('Справочник отгрузок: '+d['accounting']['catalog']+'\nОбщий УЗК: '+d['accounting']['uzk']+
                   '\nСписание УЗК: '+str(sum(d['accounting']['controls'].values()))+' шт. Три файла — с резервными копиями.\n') if d.get('accounting') else '')+
                 ('Возврат УЗК: '+str(sum(d['accounting'].get('refunds',{}).values()))+' шт.\n' if d.get('amendment') else '')+
                 ('Будет добавлена одна строка в реестр.\n' if d['new']
                  else 'Новых строк реестра не будет.\n')+
                 '\nОткрылся PDF «Предварительный просмотр — не выпущено». '
                 'Проверьте ВСЕ страницы, марки, фактические результаты '
                 'контроля, материалы, толщины и даты.\n\n'
                 'Это ЕДИНСТВЕННОЕ подтверждение официального выпуска.\n'
                 'Нажимая «Да», вы подтверждаете, что текущие результаты '
                 'контроля достоверны, утверждённые формы действуют, '
                 'вы вправе выпустить документы и проверили все страницы.\n'
                 'После «Да» будут выполнены итоговые проверки и запись '
                 'в реестр с резервной копией.\n'
                 +statement_for(d.get('facts',{}))+'\nЕсли контроль не выполнен или результаты неизвестны, нажмите «Нет».\nПодтверждаете текущий контроль и выпуск?')
        if not messagebox.askyesno('Предварительный просмотр и выпуск',message):
            self.write('Подтверждение отложено; предварительный PDF доступен. '
                       'Реестр не изменён.')
            return
        self.issue()


def launch():
    root=tk.Tk();app=App(root)
    root.report_callback_exception=lambda kind,error,trace:app.error(error,allow_repair=False)
    root.mainloop()
