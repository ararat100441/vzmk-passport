"""Modal Windows/Tk interface for offline diagnostics and explicit consent."""

from pathlib import Path
import tkinter as tk
from tkinter import messagebox, ttk

from .external_open import open_external
from .storage import Stop, safe


DETAIL_NAMES = {
    'project': 'Объект', 'number': 'Паспорт', 'task': 'Этап',
    'history_number': 'Паспорт в истории', 'history_date': 'Дата паспорта в истории',
    'file': 'Файл', 'path': 'Путь', 'folder': 'Папка', 'registry': 'Реестр',
    'catalog': 'Справочник', 'uzk': 'Общий УЗК', 'sheet': 'Лист',
    'cell': 'Ячейка', 'row': 'Строка', 'column': 'Столбец', 'mark': 'Марка',
    'profile': 'Профиль', 'standard': 'ГОСТ / НД', 'geometry_fields': 'Размеры к проверке',
    'geometry_paths': 'Проверенные пути', 'technical_error': 'Техническая ошибка',
    'expected': 'Ожидалось', 'actual': 'Получено', 'phase': 'Фаза',
    'journal': 'Журнал операции', 'job': 'Журнал задачи',
    'office_supervisor': 'Журнал Office', 'version': 'Версия',
    'code': 'Код', 'source': 'Источник', 'field': 'Поле', 'origin': 'Место проверки',
    'winerror': 'Код Windows', 'hresult': 'Код HRESULT',
    'link_count': 'Число имён файла', 'width_expected': 'Ожидаемый последний столбец',
    'width_actual': 'Найденный последний столбец', 'clipboard_row': 'Строка буфера',
}


def format_diagnosis(diagnosis):
    details = diagnosis.get('details') or {}
    lines = [diagnosis['title'], '', 'Причина', diagnosis['cause']]
    location = [f'{DETAIL_NAMES.get(key, key)} — {value}'
                for key, value in details.items()
                if key not in {'repairable_suffix', 'damaged_journals'} and value is not None and value != '']
    damaged_journals = details.get('damaged_journals', [])
    if len(damaged_journals) > 1:
        location.extend(('Повреждённые журналы', *damaged_journals))
    if location:
        lines.extend(['', 'Где произошла ошибка', *location])
    if diagnosis.get('steps'):
        lines.extend(['', 'Что сделать', *(f'{i}. {step}' for i, step in
                                           enumerate(diagnosis['steps'], 1))])
    lines.extend(['', 'Выпуск и учёт', diagnosis['state']])
    if diagnosis.get('continue_when'):
        lines.extend(['', 'Когда можно продолжить', diagnosis['continue_when']])
    if diagnosis.get('raw'):
        lines.extend(['', 'Исходное сообщение', diagnosis['raw']])
    return '\n'.join(lines)


def known_folder(details):
    for key in ('folder', 'file', 'path', 'journal', 'job', 'catalog', 'registry'):
        value = details.get(key)
        if not isinstance(value, str) or not value or '\x00' in value:
            continue
        path = Path(value)
        if not path.is_absolute() or path.drive.startswith('\\\\'):
            continue
        try:
            if path.is_dir():
                return safe(path)
            if key not in {'folder', 'job'} and path.parent.is_dir():
                return safe(path.parent)
        except (OSError, Stop):
            continue
    return None


def action_text(plan):
    changes = [str(change) for change in plan['changes']]
    files = [str(path) for path in plan['files']]
    sections = ['Предлагаемые изменения', *changes, '', 'Файлы и папки',
                *(files or ['Нет записи в рабочие файлы.'])]
    if plan.get('backup'):
        sections.extend(['', 'Резервная копия', str(plan['backup'])])
    if plan.get('continuation'):
        sections.extend(['', 'После исправления', plan['continuation']])
    sections.extend(['', 'Перед действием программа повторно проверит состояние на момент согласия.'])
    return '\n'.join(sections)


def active_dialog(parent):
    """Return the actual owner, closing an open Tcl-only combobox list first."""
    try:
        grab = parent.grab_current()
    except KeyError:
        popup = parent.tk.call('grab', 'current', str(parent))
        owner = parent.nametowidget(parent.tk.call('winfo', 'parent', popup))
        if not isinstance(owner, ttk.Combobox):
            raise
        parent.tk.call('ttk::combobox::Unpost', str(owner))
        parent.update_idletasks()
        grab = parent.grab_current()
        if grab is None:
            grab = owner.winfo_toplevel()
            grab.grab_set()
    return grab.winfo_toplevel() if grab is not None else parent.winfo_toplevel()


def _modal(parent, title, text, *, folder=None, offers=(), copy_text=None):
    parent = active_dialog(parent)
    parent.update_idletasks()
    previous_grab = parent.grab_current()
    grab_status = previous_grab.grab_status() if previous_grab is not None else None
    previous_focus = parent.focus_lastfor()
    window = tk.Toplevel(parent)
    window.withdraw()
    window.title(title)
    if parent.winfo_viewable():
        window.transient(parent)
    outcome = None

    def dismiss(_=None):
        if window.winfo_exists():
            window.destroy()
        return 'break'

    def choose(index):
        nonlocal outcome
        if outcome is None:
            outcome = index
            dismiss()

    def open_folder():
        try:
            open_external(folder)
        except (OSError, ValueError) as exc:
            status.set('Не удалось открыть папку. '+str(exc))

    def copy():
        try:
            window.clipboard_clear()
            window.clipboard_append(copy_text if copy_text is not None else text)
            status.set('Диагностика скопирована.')
        except tk.TclError as exc:
            status.set('Не удалось скопировать диагностику. '+str(exc))

    footer = ttk.Frame(window, padding=(12, 9))
    footer.pack(side='bottom', fill='x')
    close = ttk.Button(footer, text='Закрыть', command=dismiss)
    close.pack(side='right', padx=(6, 0))
    if copy_text is not None:
        ttk.Button(footer, text='Копировать диагностику', command=copy).pack(side='right', padx=4)
        ttk.Button(footer, text='Открыть папку', command=open_folder,
                   state='normal' if folder else 'disabled').pack(side='right', padx=4)
    for index, label in enumerate(offers):
        ttk.Button(footer, text=label, command=lambda i=index: choose(i)).pack(side='left', padx=(0, 5))

    status = tk.StringVar(master=window)
    ttk.Label(window, textvariable=status, wraplength=740).pack(side='bottom', anchor='w', padx=12)
    content = ttk.Frame(window, padding=(12, 12, 12, 0))
    content.pack(fill='both', expand=True)
    message = tk.Text(content, wrap='word', font=('Segoe UI', 10), height=1, width=1,
                      padx=8, pady=6)
    scrollbar = ttk.Scrollbar(content, orient='vertical', command=message.yview)
    message.configure(yscrollcommand=scrollbar.set)
    message.pack(side='left', fill='both', expand=True)
    scrollbar.pack(side='right', fill='y')
    message.insert('1.0', text)
    message.configure(state='disabled')
    window.protocol('WM_DELETE_WINDOW', dismiss)
    window.bind('<Escape>', dismiss)
    # Enter deliberately cannot approve a write.
    window.bind('<Return>', lambda event: 'break')
    screen_w, screen_h = window.winfo_screenwidth(), window.winfo_screenheight()
    width, height = min(820, screen_w-40), min(590, screen_h-80)
    x = max(0, min(parent.winfo_rootx()+(parent.winfo_width()-width)//2, screen_w-width-20))
    y = max(0, min(parent.winfo_rooty()+(parent.winfo_height()-height)//2, screen_h-height-50))
    window.geometry(f'{width}x{height}+{x}+{y}')
    try:
        window.deiconify()
        window.update_idletasks()
        if not window.winfo_viewable():
            try:
                window.wait_visibility()
            except tk.TclError:
                if window.winfo_exists():
                    raise
                return outcome
        window.grab_set()
        window.lift()
        close.focus_set()
        parent.wait_window(window)
    finally:
        dismiss()
        if parent.winfo_exists() and parent.grab_current() is None:
            if previous_grab is not None and previous_grab.winfo_viewable():
                (previous_grab.grab_set_global if grab_status == 'global' else previous_grab.grab_set)()
            if previous_focus is not None and previous_focus.winfo_viewable():
                previous_focus.focus_set()
            elif parent.winfo_viewable():
                parent.focus_set()
    return outcome


def show_diagnosis(parent, diagnosis, *, offers=(), plan=None):
    text = format_diagnosis(diagnosis)
    if plan:
        text += '\n\n'+action_text(plan)
    return _modal(parent, 'Не удалось продолжить — диагностика', text,
                  folder=known_folder(diagnosis['details']), offers=offers, copy_text=text)


def show_action(parent, plan):
    return _modal(parent, 'Подтверждение исправления', action_text(plan),
                  offers=('Согласен, исправить',)) == 0
