from pathlib import Path
from unittest.mock import patch

import pytest

from production_app import core
from production_app.diagnostics import diagnose
from production_app.storage import Stop


@pytest.mark.parametrize('denied_at', ['root', 'operation'])
def test_unreadable_operation_storage_blocks_with_exact_path(tmp_path, denied_at):
    registry = tmp_path / 'registry.xlsx'
    root = tmp_path / '.vzmk-operations'
    operation = root / 'pending'
    core.journal_write(operation / 'journal.json', {'phase': 'NEEDS_READBACK'})
    denied = root if denied_at == 'root' else operation
    iterdir = Path.iterdir

    def list_directory(directory):
        if directory == denied:
            raise PermissionError(13, 'Access denied', str(denied))
        return iterdir(directory)

    with patch.object(Path, 'iterdir', list_directory), pytest.raises(Stop) as raised:
        core.pending(registry)

    diagnostic = diagnose(raised.value)
    assert diagnostic['code'] == 'JOURNAL'
    assert diagnostic['details']['file'] == str(denied)
    assert str(denied) in diagnostic['cause']


def test_first_release_can_start_without_operation_storage(tmp_path):
    assert core.pending(tmp_path / 'registry.xlsx') == []


def test_available_operation_storage_keeps_only_nonterminal_journals(tmp_path):
    registry = tmp_path / 'registry.xlsx'
    root = tmp_path / '.vzmk-operations'
    first = root / '01-waiting' / 'journal.json'
    second = root / '04-waiting' / 'journal.json'
    core.journal_write(first, {'phase': 'STARTED'})
    core.journal_write(second, {'phase': 'NEEDS_READBACK'})
    core.journal_write(root / '02-complete' / 'journal.json', {'phase': 'COMPLETE'})
    (root / '03-empty').mkdir()
    (root / 'note.txt').write_text('DEV note', encoding='utf8')
    assert core.pending(registry) == [first, second]


def test_operation_storage_that_is_a_file_blocks(tmp_path):
    root = tmp_path / '.vzmk-operations'
    root.write_text('DEV placeholder', encoding='utf8')
    with pytest.raises(Stop) as raised:
        core.pending(tmp_path / 'registry.xlsx')
    assert diagnose(raised.value)['details']['file'] == str(root)
