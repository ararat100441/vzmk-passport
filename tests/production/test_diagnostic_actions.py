import json
from datetime import date
from pathlib import Path
from types import SimpleNamespace

import pytest
from openpyxl import Workbook, load_workbook

from production_app import diagnostic_actions as actions
from production_app.storage import Stop, local_root, save, sha


@pytest.fixture
def data(tmp_path, monkeypatch):
    monkeypatch.setenv('LOCALAPPDATA', str(tmp_path / 'local'))
    office = tmp_path / 'forms'
    office.mkdir()
    docs = tmp_path / 'docs'
    docs.mkdir()
    project = docs / 'Тест'
    project.mkdir()
    registry = tmp_path / 'registry.xlsx'
    registry.write_bytes(b'DEV registry')
    uzk = tmp_path / 'uzk.xlsm'
    uzk.write_bytes(b'DEV UZK')
    entry = {'number': '1/2026', 'date': date(2026, 10, 15), 'object': 'Тест', 'mass': 2}
    cfg = {'registry': str(registry), 'uzk_registry': str(uzk), 'documents': str(office),
           'output': str(docs), 'first_passport_documents': str(docs), 'use_shared_uzk': True}
    settings = local_root() / 'rc3-marked-settings.json'
    save(settings, cfg)
    monkeypatch.setattr(actions.model, 'read_registry', lambda path: SimpleNamespace(projects={'Тест': [entry]}))
    monkeypatch.setattr(actions.model, 'columns', lambda _r: {})
    monkeypatch.setattr(actions, 'read_shared_uzk', lambda _path: {})
    monkeypatch.setattr(actions.model, 'select', lambda _r,_p: SimpleNamespace(next_number='2/2026'))
    return SimpleNamespace(cfg=cfg, settings=settings, root=project, entry=entry, registry=registry, uzk=uzk)


def plan(action, data, **extra):
    value = actions.preview(action, cfg=data.cfg, project='Тест', settings=data.settings, **extra)
    return json.loads(json.dumps(value, ensure_ascii=False))


def test_settings_reserve_and_reject_replay(data, tmp_path):
    new = tmp_path / 'other.xlsm'
    new.write_bytes(b'DEV alternative')
    preview = plan('A1', data, registry=str(data.registry), output=data.cfg['output'], uzk_registry=str(new))
    old = sha(data.settings)
    assert str(new) in '\n'.join(preview['changes'])
    assert sha(data.settings) == old
    result = actions.apply(preview)
    assert result['cfg']['uzk_registry'] == str(new)
    assert sha(result['backup']) == old
    with pytest.raises(Stop):
        actions.apply(preview)
    assert data.uzk.read_bytes() == b'DEV UZK'


def test_restore_visibility_only_in_settings(data):
    data.cfg['closed_projects'] = {str(data.registry).casefold(): ['Тест', 'Оставить']}
    save(data.settings, data.cfg)
    preview = plan('A2', data)
    result = actions.apply(preview)
    assert result['cfg']['closed_projects'][str(data.registry).casefold()] == ['Оставить']
    assert json.loads(Path(result['backup']).read_text(encoding='utf8'))['closed_projects'] == data.cfg['closed_projects']
    assert data.registry.read_bytes() == b'DEV registry'


def test_refresh_only_and_protect_stale_sources(data):
    preview = plan('A3', data, number='5/2026', new=True)
    assert actions.apply(preview)['number'] == '2/2026'
    data.registry.write_bytes(b'changed after consent')
    with pytest.raises(Stop):
        actions.apply(preview)


def test_local_vom_preview_apply_and_repeat(data):
    preview = plan('A4', data, clipboard='1\tA\tБалка\t2\t1\t2\t3\t')
    target = Path(preview['files'][0])
    assert not target.exists()
    assert '6' in '\n'.join(preview['changes'])
    result = actions.apply(preview)
    assert Path(result['path']).is_file()
    assert result['shipment'][0] == ['A', 'Балка', '2', '1', '2', '3', '6']
    with pytest.raises(Stop):
        actions.apply(preview)


def test_create_absent_catalog_and_preserve_existing(data, monkeypatch):
    entry = {'number': '1/2026', 'date': '2026-10-15', 'complete': False, 'quantities': {}}
    monkeypatch.setattr(actions.catalog_ledger, 'registered_history', lambda *_: [entry])
    preview = plan('A5', data)
    path = Path(preview['files'][0])
    assert not path.exists()
    result = actions.apply(preview)
    assert Path(result['path']) == path
    before = sha(path)
    with pytest.raises(Stop):
        actions.apply(preview)
    assert sha(path) == before


def test_supported_migration_backs_up_and_preserves_assignments(data, monkeypatch):
    source = data.root / 'Справочник марок.xlsx'
    book = Workbook()
    book.active.append(('Марка', 'Профиль', '№ АКЗ'))
    book.active.append(('A', 'Балка', 0))
    book.save(source)
    book.close()
    appendix = data.root / 'confirmed.xlsx'
    appendix.write_bytes(b'DEV confirmed appendix')
    history = [{'number': '1/2026', 'date': '2026-10-15', 'complete': True,
                'quantities': {'A': 2}, 'source': str(appendix), 'sha256': sha(appendix)}]
    monkeypatch.setattr(actions.catalog_ledger, 'registered_history', lambda *_: history)
    monkeypatch.setattr(actions, 'appendix_accounting', lambda *_: {'quantities': {'A': 2}, 'sha256': sha(appendix)})
    old = sha(source)
    preview = plan('A6', data, path=str(source))
    assert 'Паспорт 1/2026' in '\n'.join(preview['changes'])
    assert sha(source) == old
    result = actions.apply(preview)
    assert sha(result['backup']) == old
    book = load_workbook(source)
    try:
        assert [book.worksheets[0].cell(2, c).value for c in (1,2,3,4,6)] == ['A',None,'Балка',0,2]
    finally:
        book.close()
    with pytest.raises(Stop):
        actions.apply(preview)


def test_open_verified_private_pdf_without_approving_release(data, monkeypatch):
    from pypdf import PdfWriter
    job = local_root() / 'drafts' / 'demo'
    folder = job / 'package'
    folder.mkdir(parents=True)
    pdf = folder / 'draft.pdf'
    writer = PdfWriter()
    writer.add_blank_page(width=200, height=300)
    writer.write(pdf)
    manifest = folder / 'DRAFT.json'
    save(manifest, {'schema': 'VZMK_DRAFT_PACKAGE_1', 'status': 'DRAFT_READY',
                    'official_issue': False, 'folder': str(folder), 'preview_pdf': str(pdf),
                    'project': 'Тест', 'number': '1/2026', 'print_pdf': {'pages': 1},
                    'output_fingerprints': {str(pdf): sha(pdf)}})
    preview = plan('A7', data, path=str(pdf), draft=str(manifest))
    opened = []
    monkeypatch.setattr(actions, 'open_external', lambda path: opened.append(Path(path)))
    assert actions.apply(preview)['path'] == str(pdf)
    assert opened == [pdf]
    assert not (folder / 'confirmation.json').exists()

def test_reject_pending_operation_that_arrived_after_consent(data):
    preview = plan('A3', data, number='5/2026', new=True)
    journal = data.registry.parent / '.vzmk-operations' / 'demo' / 'journal.json'
    actions.core.journal_write(journal, {'phase': 'STARTED', 'id': 'demo'})
    with pytest.raises(Stop, match='незавершённая операция'):
        actions.apply(preview)


def test_unknown_replace_outcome_keeps_verified_backup(data, tmp_path, monkeypatch):
    new = tmp_path / 'other.xlsm'
    new.write_bytes(b'DEV alternative')
    preview = plan('A1', data, registry=str(data.registry), output=data.cfg['output'], uzk_registry=str(new))
    original = sha(data.settings)
    replace = actions.atomic_replace

    def interrupted(*args, **kwargs):
        replace(*args, **kwargs)
        raise OSError('lost write reply')

    monkeypatch.setattr(actions, 'atomic_replace', interrupted)
    with pytest.raises(Stop, match='Результат замены не подтверждён'):
        actions.apply(preview)
    assert sha(preview['backup']) == original
    new_hash = sha(data.settings)
    with pytest.raises(Stop):
        actions.apply(preview)
    assert sha(data.settings) == new_hash


def test_a7_rejects_pdf_for_another_project(data, monkeypatch):
    from pypdf import PdfWriter
    folder = local_root() / 'drafts' / 'unrelated'
    folder.mkdir(parents=True)
    pdf = folder / 'draft.pdf'
    writer = PdfWriter()
    writer.add_blank_page(width=200, height=300)
    writer.write(pdf)
    manifest = folder / 'DRAFT.json'
    save(manifest, {'schema': 'VZMK_DRAFT_PACKAGE_1', 'status': 'DRAFT_READY',
                    'official_issue': False, 'folder': str(folder), 'preview_pdf': str(pdf),
                    'project': 'Чужой объект', 'number': '1/2026', 'print_pdf': {'pages': 1},
                    'output_fingerprints': {str(pdf): sha(pdf)}})
    with pytest.raises(Stop, match='к другому объекту'):
        plan('A7', data, path=str(pdf), draft=str(manifest))


def test_a6_stops_if_a_second_catalog_appears_after_consent(data, monkeypatch):
    source = data.root / 'Справочник марок.xlsx'
    book = Workbook()
    book.active.append(('Марка', 'Профиль', '№ АКЗ'))
    book.active.append(('A', 'Балка', 0))
    book.save(source)
    book.close()
    appendix = data.root / 'confirmed.xlsx'
    appendix.write_bytes(b'DEV confirmed appendix')
    history = [{'number': '1/2026', 'date': '2026-10-15', 'complete': True,
                'quantities': {'A': 2}, 'source': str(appendix), 'sha256': sha(appendix)}]
    monkeypatch.setattr(actions.catalog_ledger, 'registered_history', lambda *_: history)
    monkeypatch.setattr(actions, 'appendix_accounting', lambda *_: {'quantities': {'A': 2}, 'sha256': sha(appendix)})
    preview = plan('A6', data, path=str(source))
    other = data.root / 'Справочник Марок Тест.xlsx'
    other.write_bytes(b'Second catalog')
    original = sha(source)
    with pytest.raises(Stop, match='Конфликт справочников'):
        actions.apply(preview)
    assert sha(source) == original
    assert not Path(preview['backup']).exists()



def test_refresh_cannot_renumber_a_request_already_in_registry(data):
    with pytest.raises(Stop, match='уже записан'):
        plan('A3', data, number='1/2026', new=True)


def test_a6_keeps_full_confirmed_record_metadata(data, monkeypatch):
    source = data.root / 'Справочник марок.xlsx'
    old = {'number': '1/2026', 'date': '2026-10-15', 'complete': True,
           'quantities': {'A': 2}, 'source': str(data.root/'one.xlsx'), 'sha256': 'same',
           'mass_by_mark': {'A': '2'}, 'binding_updates': [{'origin': 'proof'}]}
    extra = {'number': '2/2026', 'date': '2026-10-16', 'complete': True,
             'quantities': {'A': 1}, 'source': str(data.root/'two.xlsx'), 'sha256': 'new'}
    original_book = Workbook()
    original_book.active.append(('Марка', 'Профиль', '№ АКЗ'))
    original_book.active.append(('A', 'Балка', 1))
    legacy = data.root/'legacy.xlsx'
    original_book.save(legacy)
    original_book.close()
    actions.catalog_ledger.create_migrated(legacy, source, 'Тест', [old])
    observed = {key: value for key, value in old.items() if key not in {'mass_by_mark', 'binding_updates'}}
    monkeypatch.setattr(actions, '_history', lambda *_a, **_kw: [observed, extra])
    proposed = plan('A6', data, path=str(source))
    assert proposed['history'][0] == old
    actions.apply(proposed)
    book = load_workbook(source)
    try:
        assert actions.catalog_ledger.metadata(book)['history'] == [old, extra]
    finally:
        book.close()


@pytest.mark.parametrize('action', ['A5', 'A6'])
def test_catalog_repair_never_writes_training_read_only_archive(data, action):
    data.cfg.update(training=True, output=str(data.root/'training'))
    save(data.settings, data.cfg)
    with pytest.raises(Stop, match='учебн'):
        plan(action, data)
    assert not list(data.root.glob('*.xlsx'))
