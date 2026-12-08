"""Work regression: a profiles read failure keeps manual UZK row context."""

import pytest

from production_app import automatic_acts, geometry_selection
from production_app.diagnostic_dialog import format_diagnosis
from production_app.diagnostics import diagnose
from production_app.storage import Stop, sha


ROW = {'mark': 'Вс-3', 'profile': '40Б1', 'standard': 'ГОСТ 26020-83', 'uzk_quantity': 1}


def assert_geometry_failure(failure, path, *, technical, reason):
    message = diagnose(failure, task='check')
    assert message['code'] == 'GEOMETRY'
    assert message['details']['mark'] == 'Вс-3'
    assert message['details']['profile'] == '40Б1'
    assert message['details']['standard'] == 'ГОСТ 26020-83'
    assert message['details']['file'] == str(path)
    assert technical in message['details']['technical_error']
    assert reason.casefold() in message['cause'].casefold()
    assert technical not in message['cause']
    assert technical in format_diagnosis(message)
    assert message['steps'] and 'не изменила учёт' in message['state']
    assert failure.__cause__ is not None


def test_worker_corrupt_xlsx_has_addressed_diagnostic(tmp_path):
    path = tmp_path / 'Профили.xlsx'
    path.write_bytes(b'not XLSX')
    original = sha(path)
    with pytest.raises(Stop) as failure:
        geometry_selection.manual_geometry_options(path, {}, 'DEV', [ROW.copy()], expected_sha=original)
    assert_geometry_failure(failure.value, path, technical='File is not a zip file',
                            reason='повреждён')
    assert sha(path) == original


def test_missing_configured_workbook_keeps_exact_path(tmp_path):
    path = tmp_path / 'Профили.xlsx'
    with pytest.raises(Stop) as failure:
        automatic_acts.current_geometry_source({'profiles_workbook': str(path)}, [], [ROW.copy()])
    assert_geometry_failure(failure.value, path, technical='Справочник марок не содержит размеров профиля',
                            reason='отсутствует утверждённый справочник')
    assert not path.exists()


def test_worker_denied_read_keeps_original_os_error(tmp_path, monkeypatch):
    path = tmp_path / 'Профили.xlsx'
    path.write_bytes(b'training file')
    original = sha(path)

    def denied(path):
        raise PermissionError(13, 'Permission denied', str(path))

    monkeypatch.setattr(geometry_selection, 'sha', denied)
    with pytest.raises(Stop) as failure:
        geometry_selection.manual_geometry_options(path, {}, 'DEV', [ROW.copy()], expected_sha=original)
    assert_geometry_failure(failure.value, path, technical='Permission denied',
                            reason='нет доступа')
    assert sha(path) == original
