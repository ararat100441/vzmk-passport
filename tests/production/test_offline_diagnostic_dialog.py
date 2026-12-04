import tkinter as tk
from pathlib import Path
from unittest.mock import Mock

from production_app import diagnostic_dialog


def test_known_details_include_russian_location_and_original():
    text = diagnostic_dialog.format_diagnosis({
        'title': 'Справочник не прошёл проверку', 'cause': 'Отсутствует столбец',
        'details': {'project': 'Опора', 'number': '2/2026', 'sheet': 'Марки', 'cell': 'F1'},
        'steps': ['Откройте проверенную книгу.'], 'state': 'Запись не началась',
        'continue_when': 'После проверки', 'raw': 'original error',
    })
    for visible in ('Объект', 'Опора', 'Паспорт', '2/2026', 'Лист', 'Ячейка',
                    'F1', 'Выпуск и учёт', 'original error'):
        assert visible in text


def test_confirmation_is_one_shot_when_button_is_invoked_twice():
    root = tk.Tk()
    called = Mock()
    menu = {'changes': ['Было A:E, станет A:F.'], 'files': ['fixture.xlsx']}
    try:
        def invoke():
            child = next(w for w in root.winfo_children() if isinstance(w, tk.Toplevel))
            footer = next(w for w in child.winfo_children()
                          if any(c.winfo_class() == 'TButton' for c in w.winfo_children()))
            button = next(c for c in footer.winfo_children()
                          if c.cget('text') == 'Согласен, исправить')
            assert 'Было A:E, станет A:F.' in diagnostic_dialog.action_text(menu)
            command = button.cget('command')
            root.tk.call(command)
            # A second queued click must not run the callback again.
            try:
                root.tk.call(command)
            except tk.TclError:
                pass

        root.after(250, invoke)
        root.after(2000, lambda: [w.destroy() for w in root.winfo_children()
                                  if isinstance(w, tk.Toplevel)])
        result = diagnostic_dialog.show_action(root, menu)
        if result:
            called()
        called.assert_called_once_with()
    finally:
        root.destroy()


def test_recovery_does_not_emit_a_replacement_task():
    from production_app import diagnostic_recovery as recovery
    assert recovery.RECOVERY_TASKS == {'resume': 'readback', 'rollback': 'recover'}


def test_folder_only_uses_confirmed_existing_local_path(tmp_path):
    file = tmp_path/'proof.json'
    file.write_text('{}')
    assert diagnostic_dialog.known_folder({'file': str(file)}) == tmp_path
    assert diagnostic_dialog.known_folder({'file': 'https://example.invalid'}) is None
