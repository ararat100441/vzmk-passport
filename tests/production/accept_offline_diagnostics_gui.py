"""Readback of the genuine frozen Windows GUI on a private Passport fixture."""
import argparse
import csv
import ctypes
from ctypes import wintypes
from io import BytesIO, StringIO
import json
import os
from pathlib import Path
import re
import shutil
import subprocess
import sys
import time

import psutil
import pytest
import win32api
import win32clipboard
import win32con
import win32gui
import win32process
import win32ui
from PIL import Image, ImageDraw, ImageGrab
from openpyxl import Workbook, load_workbook
from pypdf import PdfWriter

REPO = Path(__file__).resolve().parents[2]
sys.path.insert(0, str(REPO))

from production_app.core import journal_read, journal_write
from production_app.storage import local_root, read, save, sha
from test_diagnostic_history import PROJECT, edit, workspace


DIAGNOSTIC = 'Не удалось продолжить — диагностика'
SETTINGS = 'Рабочие пути и справочники'
MIGRATE = 'Подготовить структуру справочника'
CONSENT = 'Согласен, исправить'
CLOSE = 'Закрыть'


def tokens(value):
    return re.findall(r'\w+', value.lower().replace('ё', 'е'))


def label_matches(lines, label):
    """OCR may split one Russian word in two; use a contiguous letter match."""
    expected = ''.join(tokens(label))
    for line in lines:
        for start in range(len(line)):
            found = ''
            for end in range(start, len(line)):
                found += line[end][0]
                if found == expected:
                    yield line[start:end + 1]
                    break
                if not expected.startswith(found):
                    break


def until(find, description, seconds=15):
    deadline = time.monotonic() + seconds
    while time.monotonic() < deadline:
        value = find()
        if value:
            return value
        time.sleep(.17)
    raise RuntimeError('Не дождались: ' + description)


class Candidate:
    def __init__(self, exe, env, output):
        self.exe = exe
        self.output = output
        self.proc = subprocess.Popen([str(exe)], cwd=str(exe.parent), env=env)
        self.age = psutil.Process(self.proc.pid).create_time()
        self.connections = []
        self.snapshots = []

    def owns(self, hwnd):
        if self.proc.poll() is not None or not win32gui.IsWindow(hwnd):
            return False
        if win32process.GetWindowThreadProcessId(hwnd)[1] != self.proc.pid:
            return False
        record = psutil.Process(self.proc.pid)
        return record.create_time() == self.age and Path(record.exe()).resolve() == self.exe

    def windows(self):
        result = []

        def visit(hwnd, _):
            if self.owns(hwnd) and win32gui.IsWindowVisible(hwnd):
                result.append((hwnd, win32gui.GetWindowText(hwnd)))
            return True

        win32gui.EnumWindows(visit, None)
        return result

    def window(self, title, *, contains=False, exclude=None):
        def find():
            matches = [
                hwnd for hwnd, text in self.windows()
                if hwnd != exclude and (title in text if contains else title == text)
            ]
            return matches[0] if len(matches) == 1 else None
        return until(find, title)

    def _foreground(self, hwnd):
        if not self.owns(hwnd):
            raise RuntimeError('Окно не принадлежит процессу проверяемого EXE.')
        return win32gui.GetForegroundWindow() == hwnd

    @staticmethod
    def window_pixels(hwnd, width, height):
        # Print the owned HWND directly, even when Windows excludes this
        # process from the foreground. Never capture a foreign desktop window.
        native = win32gui.GetDC(hwnd)
        dc = win32ui.CreateDCFromHandle(native)
        memory = dc.CreateCompatibleDC()
        bitmap = win32ui.CreateBitmap()
        bitmap.CreateCompatibleBitmap(dc, width, height)
        original = memory.SelectObject(bitmap)
        try:
            if not ctypes.windll.user32.PrintWindow(hwnd, memory.GetSafeHdc(), 1):
                raise RuntimeError('Windows не вернула изображение окна проверяемого EXE.')
            return Image.frombuffer('RGB', (width, height), bitmap.GetBitmapBits(True),
                                    'raw', 'BGRX', 0, 1)
        finally:
            memory.SelectObject(original)
            win32gui.DeleteObject(bitmap.GetHandle())
            memory.DeleteDC()
            win32gui.ReleaseDC(hwnd, native)

    @staticmethod
    def capture_scale(hwnd):
        monitor = win32api.MonitorFromWindow(hwnd, win32con.MONITOR_DEFAULTTONEAREST)
        dpi_x, dpi_y = wintypes.UINT(), wintypes.UINT()
        app_dpi = ctypes.windll.user32.GetDpiForWindow
        app_dpi.argtypes = [wintypes.HWND]
        app_dpi.restype = wintypes.UINT
        scale = ctypes.windll.shcore.GetDpiForMonitor
        scale.argtypes = [wintypes.HANDLE, ctypes.c_int, ctypes.POINTER(wintypes.UINT),
                          ctypes.POINTER(wintypes.UINT)]
        if scale(int(monitor), 0, ctypes.byref(dpi_x), ctypes.byref(dpi_y)):
            raise RuntimeError('Не определён масштаб экрана проверяемого окна.')
        dpi = app_dpi(hwnd)
        if not dpi:
            raise RuntimeError('Не определён масштаб приложения.')
        return dpi_x.value / dpi, dpi_y.value / dpi

    def screenshot(self, hwnd, name):
        foreground = self._foreground(hwnd)
        left, top = win32gui.ClientToScreen(hwnd, (0, 0))
        _, _, width, height = win32gui.GetClientRect(hwnd)
        if foreground:
            image = ImageGrab.grab(bbox=(left, top, left + width, top + height), all_screens=True)
            if win32gui.GetForegroundWindow() != hwnd:
                raise RuntimeError('Фокус изменился во время снимка.')
        else:
            x_scale, y_scale = self.capture_scale(hwnd)
            image = self.window_pixels(hwnd, round(width/x_scale), round(height/y_scale))
            # Suppress any compositor spill on the frame surrounding the
            # candidate client before persisting OS capture evidence.
            edge = ImageDraw.Draw(image)
            edge.rectangle((0, 0, image.width-1, image.height-1), outline='white', width=6)
            image = image.resize((width, height))
        if not self.owns(hwnd):
            raise RuntimeError('Окно изменилось во время снимка.')
        if image.size != (width, height):
            raise RuntimeError('Размер снимка отличается от физического размера окна.')
        file = self.output / (name + '.png')
        image.save(file)
        self.snapshots.append(file.name)
        data = BytesIO()
        image.resize((width * 2, height * 2)).save(data, 'PNG')
        recognized = subprocess.run(
            ['tesseract', 'stdin', 'stdout', '-l', 'rus+eng', '--psm', '11', 'tsv'],
            input=data.getvalue(), capture_output=True, timeout=10, check=True,
        ).stdout.decode('utf8')
        words = list(csv.DictReader(StringIO(recognized), delimiter='\t'))
        rectangles = {}
        for row in words:
            if row['level'] != '5' or not row['text'] or float(row['conf']) < 30:
                continue
            rect = (int(row['left'])//2, int(row['top'])//2,
                    int(row['width'])//2, int(row['height'])//2)
            index = tuple(row[key] for key in ('page_num','block_num','par_num','line_num'))
            rectangles.setdefault(index, []).extend((word, rect) for word in tokens(row['text']))
        (self.output / (name + '.txt')).write_text(
            '\n'.join(' '.join(word for word, _ in line) for line in rectangles.values()), encoding='utf8')
        try:
            self.connections.append([str(entry) for entry in psutil.Process(self.proc.pid).net_connections()])
        except psutil.AccessDenied:
            self.connections.append({'sampling_denied': True})
        return rectangles.values()

    def position(self, hwnd, label, name):
        points = []
        for part in label_matches(self.screenshot(hwnd, name), label):
            x1, y1 = min(rect[0] for _,rect in part), min(rect[1] for _,rect in part)
            x2, y2 = max(rect[0]+rect[2] for _,rect in part), max(rect[1]+rect[3] for _,rect in part)
            points.append(((x1+x2)//2, (y1+y2)//2))
        if len(points) != 1:
            raise RuntimeError(f'Кнопка «{label}» распознана {len(points)} раз в {name}.')
        return points[0]

    def click(self, hwnd, label, name, *, repeat=False):
        point = self.position(hwnd, label, name)
        foreground = self._foreground(hwnd)
        screen = win32gui.ClientToScreen(hwnd, point)
        child = hwnd
        while True:
            local = win32gui.ScreenToClient(child, screen)
            nested = win32gui.ChildWindowFromPointEx(child, local, win32con.CWP_SKIPINVISIBLE |
                                                    win32con.CWP_SKIPDISABLED | win32con.CWP_SKIPTRANSPARENT)
            if not nested or nested == child:
                break
            if not self.owns(nested):
                raise RuntimeError('Вложенное окно не принадлежит проверяемому EXE.')
            child = nested
        if not self.owns(child) or win32gui.GetAncestor(child, win32con.GA_ROOT) != hwnd:
            raise RuntimeError('Позиция кнопки не принадлежит проверяемому окну.')
        x, y = win32gui.ScreenToClient(child, screen)
        with (self.output/'control-windows.jsonl').open('a', encoding='utf8') as log:
            log.write(json.dumps({'label':label, 'main':hwnd, 'child':child, 'point':point,
                                  'relative_to_control':[x,y], 'control_class':win32gui.GetClassName(child),
                                  'control_extent':win32gui.GetWindowRect(child),
                                  'foreground':foreground}, ensure_ascii=False)+'\n')
        x_scale, y_scale = self.capture_scale(hwnd)
        x, y = round(x/x_scale), round(y/y_scale)
        encoded = (x & 0xffff) | (y & 0xffff) << 16
        count = 0
        for event, state in ((win32con.WM_MOUSEMOVE, 0),
                             (win32con.WM_LBUTTONDOWN, win32con.MK_LBUTTON),
                             (win32con.WM_LBUTTONUP, 0)) + (
                                 ((win32con.WM_LBUTTONDOWN, win32con.MK_LBUTTON),
                                  (win32con.WM_LBUTTONUP, 0)) if repeat else ()):
            if not self.owns(child) or win32gui.GetAncestor(child, win32con.GA_ROOT) != hwnd:
                break
            win32gui.PostMessage(child, event, state, encoded)
            count += 1
        if count < 3:
            raise RuntimeError('Подтверждённая кнопка исчезла до щелчка.')
        return count

    def stop(self):
        for hwnd, _ in self.windows():
            if self.owns(hwnd):
                win32gui.PostMessage(hwnd, win32con.WM_CLOSE, 0, 0)
        try:
            self.proc.wait(timeout=5)
        except subprocess.TimeoutExpired:
            # Popen retains the original process handle. Never re-open a PID to terminate.
            self.proc.terminate()
            self.proc.wait(timeout=5)

    def dismiss_result(self, hwnd):
        self._foreground(hwnd)
        buttons = []

        def visit(child, _):
            if (self.owns(child) and win32gui.GetClassName(child).casefold() == 'button'
                    and win32gui.GetWindowText(child).strip().lstrip('&').casefold() in ('ok', 'ок')):
                buttons.append(child)
            return True

        win32gui.EnumChildWindows(hwnd, visit, None)
        if len(buttons) != 1:
            raise RuntimeError('Не найдена единственная собственная кнопка закрытия результата.')
        win32gui.PostMessage(buttons[0], win32con.BM_CLICK, 0, 0)
        until(lambda: not win32gui.IsWindow(hwnd), 'закрытие результата')


def _copy_text(gui, handle):
    import pythoncom

    def get_text():
        win32clipboard.OpenClipboard()
        try:
            return win32clipboard.GetClipboardData(win32con.CF_UNICODETEXT)
        finally:
            win32clipboard.CloseClipboard()

    pythoncom.OleInitialize()
    original = pythoncom.OleGetClipboard()
    sequence = win32clipboard.GetClipboardSequenceNumber()
    try:
        gui.click(handle, 'Копировать диагностику', '03-copy-control')
        until(lambda: win32clipboard.GetClipboardSequenceNumber() != sequence, 'обновление буфера', 5)
        changed = win32clipboard.GetClipboardSequenceNumber()
        text = get_text()
        if (PROJECT not in text or 'Выпуск и учёт' not in text or 'G1' not in text):
            raise RuntimeError('Буфер не содержит ожидаемую диагностику.')
        return text
    finally:
        # Restore original formats only if another application has not since
        # written to the clipboard. A candidate copy window stays open throughout.
        if 'changed' in locals() and win32clipboard.GetClipboardSequenceNumber() == changed:
            pythoncom.OleSetClipboard(original)
            pythoncom.OleFlushClipboard()
        ctypes.windll.ole32.OleUninitialize()


def capture_fixture(output):
    workspace_root = output / 'fixture'
    workspace_root.mkdir()
    with pytest.MonkeyPatch.context() as env:
        cfg, catalog = workspace.__wrapped__(workspace_root, env)
        cfg['last_project'] = PROJECT
        cfg['uzk_registry'] = str(workspace_root / 'УЗК.xlsm')
        cfg['use_shared_uzk'] = True
        registry_book = Workbook()
        registry_book.active.title = 'УЗК'
        registry_book.active.append(('Заказ','Марка элемента','Кол-во (шт)'))
        registry_book.save(cfg['uzk_registry'])
        registry_book.close()
        settings = local_root() / 'rc3-marked-settings.json'
        save(settings, cfg)
    protected = [Path(cfg['registry']), Path(cfg['uzk_registry']), settings,
                 *[path for path in Path(cfg['output']).rglob('*.xlsx') if path != catalog]]
    return cfg, catalog, {str(path): sha(path) for path in protected}, workspace_root


def exercise_recovery(gui, settings, cfg, catalog, protected):
    """Recover an interrupted write on the fixture only through the running EXE."""
    token = 'a8' * 16
    registry = Path(cfg['registry'])
    uzk = Path(cfg['uzk_registry'])
    stage = registry.parent / '.vzmk-operations' / token
    stage.mkdir(parents=True)
    journal = stage / 'journal.json'
    target = catalog.parent / 'Паспорт' / '3_2026 от 04.12.2026'
    target.mkdir()
    pdf = target / (target.name + '.pdf')
    writer = PdfWriter()
    writer.add_blank_page(width=200, height=300)
    writer.write(pdf)
    issue = target / 'ISSUE.json'
    save(issue, {'operation_id': token, 'project': PROJECT, 'number': '3/2026', 'training': True})
    participants = []
    for role, file in (('registry', registry), ('catalog', catalog), ('uzk', uzk)):
        backup = stage / ('backup-'+role+file.suffix)
        shutil.copyfile(file, backup)
        if role == 'catalog':
            edit(file, lambda book: setattr(book.active['B2'], 'value', 12))
        participants.append({'role': role, 'path': str(file), 'backup': str(backup),
                             'original_sha256': sha(backup), 'candidate_sha256': sha(file)})
    journal_write(journal, {'id': token, 'phase': 'REPLACED_CATALOG',
                            'registry': str(registry), 'project': PROJECT, 'number': '3/2026',
                            'participants': participants, 'target': str(target),
                            'output_hashes': {pdf.name: sha(pdf)}, 'issue_sha256': sha(issue)})

    gui.click(settings, MIGRATE, '16-recovery-block')
    pending = gui.window(DIAGNOSTIC)
    gui.position(pending, CONSENT, '17-recovery-proposed')
    gui.click(pending, CLOSE, '18-recovery-cancel')
    until(lambda: not win32gui.IsWindow(pending), 'отмена восстановления')
    assert journal_read(journal)['phase'] == 'REPLACED_CATALOG'
    assert sha(catalog) == participants[1]['candidate_sha256'] and target.exists()

    gui.click(settings, MIGRATE, '19-recovery-open')
    pending = gui.window(DIAGNOSTIC)
    gui.click(pending, CONSENT, '20-recovery-consent')
    until(lambda: journal_read(journal)['phase'] == 'ROLLED_BACK', 'подтверждённый откат', seconds=35)
    result = gui.window('Восстановление')
    gui.screenshot(result, '21-recovery-success')
    gone = stage / 'unpublished_documents'
    assert not target.exists() and sha(gone / pdf.name) == journal_read(journal)['output_hashes'][pdf.name]
    assert sha(gone / 'ISSUE.json') == journal_read(journal)['issue_sha256']
    assert all(sha(item['path']) == item['original_sha256'] for item in participants)
    assert all(sha(path) == expected for path, expected in protected.items())
    jobs = registry.parent / 'local' / 'VZMKPassportProduction' / '1.0.0' / 'gui-jobs'
    requests = [read(path) for path in jobs.glob('*/request.json')]
    assert len(requests) == 1 and requests[0]['diagnostic_plan']['action'] == 'rollback'
    return {'journal': str(journal), 'phase': 'ROLLED_BACK',
            'recovery_cancel_preserved_state': True,
            'participant_sha256_restored': {item['role']: sha(item['path']) for item in participants},
            'archived_documents': str(gone), 'only_worker_task': 'recover'}


def accept(gui, cfg, catalog, protected, *, clipboard):
    initial = sha(catalog)
    archive = catalog.parent / '.vzmk-service-archive' / 'catalog-history-repairs'
    receipt_files = lambda: list(archive.glob('*/repair.json'))
    main = gui.window('ВЗМК — Паспортизация', contains=True)
    gui.click(main, 'Настройки путей', '01-main')
    settings = gui.window(SETTINGS)
    gui.click(settings, MIGRATE, '02-settings')
    diagnostic = gui.window(DIAGNOSTIC)
    gui.position(diagnostic, CONSENT, '03-proposed')
    if clipboard:
        (gui.output / 'copied-diagnosis.txt').write_text(_copy_text(gui, diagnostic), encoding='utf8')
    gui.click(diagnostic, CLOSE, '04-cancel')
    until(lambda: not win32gui.IsWindow(diagnostic), 'закрытие окна отмены')
    assert sha(catalog) == initial and receipt_files() == []

    gui.click(settings, MIGRATE, '05-settings-stale')
    stale = gui.window(DIAGNOSTIC)
    gui.position(stale, CONSENT, '06-before-mutation')
    edit(catalog, lambda book: setattr(book.active['B2'], 'value', 11))
    mutated = sha(catalog)
    gui.click(stale, CONSENT, '07-consent-for-stale')
    rejected = gui.window(DIAGNOSTIC, exclude=stale)
    assert not list(label_matches(gui.screenshot(rejected, '08-refusal'), CONSENT))
    assert sha(catalog) == mutated and receipt_files() == []
    gui.click(rejected, CLOSE, '09-close-rejection')
    until(lambda: not win32gui.IsWindow(rejected), 'закрытие сообщения об отказе')

    gui.click(settings, MIGRATE, '10-settings-fresh')
    fresh = gui.window(DIAGNOSTIC)
    posted = gui.click(fresh, CONSENT, '11-double-click', repeat=True)
    result = gui.window('Результат исправления')
    gui.screenshot(result, '12-success')
    completed = receipt_files()
    assert len(completed) == 1
    receipt = read(completed[0])
    assert receipt['status'] == 'COMPLETE'
    assert sha(receipt['backup']) == mutated == receipt['before']
    assert sha(catalog) == receipt['after'] != mutated
    book = load_workbook(catalog)
    try:
        assert list(book.active.values)[1] == ('M', 11, '30К1', 0, '=B2-SUM(F2:G2)', 2, 3)
    finally:
        book.close()
    assert all(sha(path) == expected for path, expected in protected.items())
    assert not any(Path(path).parent.joinpath('.vzmk-operations').exists() for path in protected)
    gui.dismiss_result(result)
    gui.click(settings, MIGRATE, '13-second-invocation')
    already_restored = gui.window(DIAGNOSTIC)
    assert not list(label_matches(gui.screenshot(already_restored, '14-no-replay'), CONSENT))
    assert sha(catalog) == receipt['after'] and receipt_files() == completed
    gui.click(already_restored, CLOSE, '15-close')
    until(lambda: not win32gui.IsWindow(already_restored), 'закрытие повторной диагностики')
    recovery = exercise_recovery(gui, settings, cfg, catalog, protected)
    return {'catalog': str(catalog), 'before_sha256': initial, 'after_manual_edit_sha256': mutated,
            'after_sha256': sha(catalog), 'receipt': str(completed[0]),
            'cancel_preserved_bytes': True, 'stale_consent_refused': True,
            'input_messages_for_double_activation': posted, 'completed_repairs': len(completed),
            'second_invocation_blocked': True,
            'protected_sha256_unchanged': protected, 'clipboard': clipboard, 'recovery': recovery}


def main():
    argument_parser = argparse.ArgumentParser()
    argument_parser.add_argument('--exe', type=Path, required=True)
    argument_parser.add_argument('--sha256', required=True)
    argument_parser.add_argument('--output', type=Path, required=True)
    argument_parser.add_argument('--clipboard', action='store_true')
    args = argument_parser.parse_args()
    dev_root = REPO.parent.resolve()
    exe, output = args.exe.resolve(), args.output.resolve()
    if (not exe.is_relative_to(dev_root) or not output.is_relative_to(dev_root)
            or exe.is_relative_to(Path('C:/VZMK-Passport'))
            or not (exe.parent/'_internal').is_dir() or sha(exe) != args.sha256.lower()):
        raise RuntimeError('Проверяется только отдельная DEV-сборка под корнем стенда с указанным SHA-256.')
    if not shutil.which('tesseract'):
        raise RuntimeError('Нужен ранее установленный локальный Tesseract rus+eng.')
    try:
        ctypes.windll.shcore.SetProcessDpiAwareness(2)
    except OSError:
        ctypes.windll.user32.SetProcessDPIAware()
    output.mkdir(parents=True, exist_ok=False)
    cfg, catalog, protected, fixture_root = capture_fixture(output)
    scratch = fixture_root / 'temp'
    scratch.mkdir()
    appdata = fixture_root / 'roaming'
    appdata.mkdir()
    proxy = 'http://127.0.0.1:1'
    env = {**os.environ, 'LOCALAPPDATA': str(fixture_root / 'local'), 'APPDATA': str(appdata),
           'TEMP': str(scratch), 'TMP': str(scratch), 'HTTP_PROXY': proxy, 'HTTPS_PROXY': proxy,
           'ALL_PROXY': proxy, 'NO_PROXY': ''}
    gui = Candidate(exe, env, output)
    result = {'status': 'FAIL', 'exe': str(exe), 'exe_sha256': args.sha256.lower(),
              'network_configuration': 'unreachable per-process proxy; no system policy changes',
              'network_limit': 'TCP/UDP snapshots do not prove absence of all possible network access'}
    try:
        result.update(accept(gui, cfg, catalog, protected, clipboard=args.clipboard))
        result['status'] = 'PASS'
    except BaseException as exc:
        result['failure'] = str(exc)
        result['windows_at_failure'] = gui.windows()
        raise
    finally:
        result['snapshots'] = gui.snapshots
        result['candidate_connection_samples'] = gui.connections
        try:
            gui.stop()
        finally:
            save(output / 'RESULT.json', result)


if __name__ == '__main__':
    main()

