from pathlib import Path

import pytest

from production_app.diagnostics import diagnose
from production_app.storage import Stop


@pytest.mark.parametrize(
    ("message", "code"),
    [
        ("Не удалось загрузить настройки. Выберите пути заново.", "SETTINGS_PATH"),
        ("Выберите существующий Excel реестр ВЗМК.", "SETTINGS_PATH"),
        ("Общий реестр УЗК.xlsm не найден: C:/archive", "SETTINGS_PATH"),
        ("В реестре повторяются обязательные заголовки.", "REGISTRY_STRUCTURE"),
        ("Неоднозначная/неполная структура рабочих реквизитов реестра.", "REGISTRY_STRUCTURE"),
        ("Объект не найден в реестре: Площадка 4", "PROJECT_SELECTION"),
        ("Не найдена единственная папка «Паспорт»; найдено 0.", "SOURCE_SELECTION"),
        ("Исходный паспорт 1/2026, документ uzk: документ несовместим с утверждённым адаптером.", "FORM_TEMPLATE"),
        ("Конфликт справочников проекта X: найдены старое и новое имена.", "CATALOG_SELECTION"),
        ("Справочник проекта не найден.", "CATALOG_MISSING"),
        ("Объект «Площадка 4» закрыт. Восстановите его в настройках путей.", "PROJECT_CLOSED"),
        ("Номер должен иметь формат N/YYYY или N/S/YYYY: 71", "NUMBER_FORMAT"),
        ("КОНФЛИКТ ГОДА X: строки 8 (1/2026) и 11 (2/2025).", "NUMBER_CONFLICT"),
        ("Следующий номер изменился: 2/Б-1/2026", "NEXT_NUMBER"),
        ("Паспорт 1/2026 уже записан в историю справочника.", "CATALOG_HISTORY_CONFLICT"),
        ("Дата окончания / отгрузки: введите ДД.ММ.ГГГГ.", "ISSUE_DATE"),
        ("В первом паспорте колонка ВИК содержит фиксированную дату старого контроля.", "REGISTRY_DATES"),
        ("Справочник: подготовьте структуру учёта в Настройках; исходный файл пока не изменён.", "CATALOG_STRUCTURE"),
        ("В справочнике есть неучтённые столбцы отгрузок.", "CATALOG_COLUMNS"),
        ("История справочника не соответствует номерам и датам реестра.", "CATALOG_HISTORY"),
        ("Остаток не подтверждён: отсутствует история паспортов 1/2026", "CATALOG_EVIDENCE"),
        ("Марка К1-7: доступный остаток 0, запрошено 1.", "STOCK_SHORT"),
        ("Марка 631а: общее проектное количество: не заполнено подтверждённое целое количество.", "STOCK_SHORT"),
        ("ВОМ не содержит строк марок или непустых наименований для «Соединения».", "VOM_INPUT"),
        ("Не найдена единственная таблица марок. Лист1: Неоднозначный или отсутствующий столбец «масса 1 шт.»: [].", "VOM_INPUT"),
        ("Строка 7: Excel не может сохранить количество без округления.", "VOM_VALUE"),
        ("Масса ВОМ не совпадает с существующим паспортом.", "VOM_TOTAL"),
        ("Для Приложения №1 и приложений АКЗ заполните площадь текущей ВОМ.", "VOM_AREA"),
        ("УЗК: неоднозначная геометрия марки К1, профиль I30К1, ГОСТ «x».", "GEOMETRY"),
        ("УЗК: отсутствует утверждённый справочник геометрии «Профили.xlsx»", "GEOMETRY_SOURCE"),
        ("Нет подтверждённого результата ВИК и первичного протокола: К1", "CONTROL_FACTS"),
        ("Изменился/отсутствует первичный протокол: C:/evidence.docx", "CONTROL_EVIDENCE"),
        ("В общем XLSM отсутствует лист «УЗК».", "UZK_STRUCTURE"),
        ("УЗК: марка К1, допустимое количество от 1 до 2 шт.", "UZK_PLAN"),
        ("УЗК: недостаточный остаток К1", "UZK_STOCK"),
        ("УЗК: проверьте дополнительные именованные диапазоны перед возвратом.", "UZK_PACKAGE"),
        ("УЗК: Excel изменил настройки книги или именованные диапазоны.", "UZK_PACKAGE"),
        ("№ АКЗ должен быть 0, 1, 2 или 3: К1", "AKZ_ASSIGNMENT"),
        ("АКЗ: температура воздуха должна быть строго выше температуры поверхности. Проверьте диапазоны.", "AKZ_CLIMATE"),
        ("Недопустимое значение: surface от", "AKZ_CLIMATE"),
        ("Средняя сухая толщина после слоя 2 меньше предыдущего этапа.", "AKZ_LAYERS"),
        ("Повреждены настройки АКЗ; автоматическая подстановка отключена.", "AKZ_SETTINGS"),
        ("Незаполненное поле vik", "OFFICE_DATA"),
        ("Строка марки скрыта от печати: 11", "OFFICE_LAYOUT"),
        ("Ошибка Microsoft Word; формирование остановлено: OWNED_NATIVEOM_WINDOW_MISSING", "OFFICE"),
        ("OFFICE_CLEANUP_FAILED: C:/job; Office.GracefulTeardown: OWNED_OFFICE_STA_GRACE_TIMEOUT_OR_ABNORMAL_EXIT", "OFFICE"),
        ("Для АКЗ №1 требуются акт и его приложение.", "PDF_SET"),
        ("PDF требует пароль: C:/job/export.pdf", "PDF_EXPORT"),
        ("Не удалось открыть PDF: доступ запрещён", "PDF_OPEN"),
        ("Назначение графических объектов не подтверждено: vik", "PROTECTED_FORM"),
        ("Просмотрен другой комплект. Сформируйте PDF снова.", "CONFIRMATION"),
        ("Папка готового комплекта уже существует: C:/target", "TARGET_EXISTS"),
        ("Состав ВОМ не изменился.", "AMENDMENT_INPUT"),
        ("Исходная строка ВОМ изменена или повторно использована.", "AMENDMENT_ROWS"),
        ("УЗК: нет единственного завершённого журнала списания для К1.", "UZK_PROVENANCE"),
        ("ISSUE.json устарел или противоречит последнему подтверждённому выпуску паспорта 1/2026.", "RELEASE_CHAIN"),
        ("Папка с новой датой уже существует.", "DATE_CHANGE"),
        ("Выпущенный документ содержит цифровую подпись: q.docx", "DATE_FORM"),
        ("INPUT_LOCKED: C:/file.xlsx", "FILE_LOCK"),
        ("Реестр занят другим экземпляром программы.", "REGISTRY_LOCK"),
        ("SHA-256 изменился: C:/file.xlsx", "INPUT_CHANGED"),
        ("Hardlink недопустим: C:/file.xlsx", "HARDLINK"),
        ("Ссылка/junction/reparse недопустима: C:/folder", "UNSAFE_PATH"),
        ("Недостаточно места на диске C: требуется 123 байт.", "DISK"),
        ("Есть незавершённая операция Миндаль · 16/2026 (NEEDS_READBACK). Откройте «Восстановление».", "PENDING"),
        ("Запись трёх файлов не завершена. До восстановления работа заблокирована.", "TRANSACTION"),
        ("После readback изменён C:/file.xlsx", "TRANSACTION_READBACK"),
        ("Внешнее изменение C:/file.xlsm; автоматический откат всех файлов запрещён.", "RECOVERY_BLOCKED"),
        ("Журнал не читается, автоматическая запись и восстановление остановлены: C:/journal.json", "JOURNAL"),
    ],
)
def test_known_catalogue_family(message, code):
    result = diagnose(message, task="check")
    assert result["code"] == code
    assert result["raw"] == message
    assert result["cause"] and result["steps"] and result["continue_when"]


def test_unknown_reports_raw_and_has_no_unverified_advice():
    result = diagnose(TypeError("office crop invalid"), task="check")
    assert result["code"] == "UNKNOWN"
    assert result["raw"] == "office crop invalid"
    assert "не определена" in result["cause"].lower()
    assert not result["steps"]
    assert not result["continue_when"]


def test_hardlink_has_phase_aware_instructions_and_does_not_infer_sync():
    error = "Hardlink недопустим: C:/file.xlsx"
    before = diagnose(error, task="prepare")
    after = diagnose(error, task="readback", context={"phase": "NEEDS_READBACK"})
    assert "Яндекс" in before["cause"] and "не установлена" in before["cause"]
    assert "ничего не списала" in before["state"]
    assert "Восстановление" in " ".join(after["steps"])
    assert "не повторяйте выпуск" in after["continue_when"].lower()
    assert before["details"]["file"] == "C:/file.xlsx"


def test_recovery_reports_current_phase_not_task_inference():
    result = diagnose("Внешнее изменение C:/file.xlsm; автоматический откат всех файлов запрещён.", task="recover",
                      context={"phase": "ROLLED_BACK", "journal": Path("C:/dev/journal.json")})
    assert "ROLLED_BACK" in result["state"]
    assert result["details"]["journal"].endswith("journal.json")


def test_structured_columns_and_identity_survive_serialization():
    error = Stop("В справочнике есть неучтённые столбцы отгрузок.")
    error.diagnostic_details = {"sheet": "Марки", "expected": "A:F", "actual": "A:E", "cell": "F1"}
    result = diagnose(error, task="check", context={"project": "Опора", "number": "2/2026"})
    assert result["details"]["number"] == "2/2026"
    assert result["details"]["cell"] == "F1"
    assert "A:F" in result["cause"] and "A:E" in result["cause"]
    assert diagnose(result) == result


def test_commit_unknown_does_not_assert_no_accounting():
    result = diagnose("Необычный отказ системной библиотеки", task="commit")
    assert result["code"] == "UNKNOWN"
    assert "не подтвержден" in result["state"]
    assert not result["steps"]


def test_reported_phase_does_not_prove_accounting_state():
    result = diagnose("Есть незавершённая операция Миндаль · 16/2026 (NEEDS_READBACK).", task="check")
    assert result["details"]["reported_phase"] == "NEEDS_READBACK"
    assert "phase" not in result["details"]
    assert "ожидает контрольного чтения" not in result["state"]
    merged = diagnose(result, task="readback", context={"phase": "NEEDS_READBACK", "job": "job-2"})
    assert merged["details"]["job"] == "job-2"
    assert merged["details"]["phase"] == "NEEDS_READBACK"
    assert "ожидает контрольного чтения" in merged["state"]
    assert "phase" not in result["details"]


def test_request_details_omits_control_facts_and_unrelated_keys():
    from production_app.diagnostics import request_details

    data = request_details({
        "project": "Опора", "number": "2/2026", "vom": Path("C:/dev/vom.xlsx"),
        "cfg": {"registry": "C:/dev/registry.xlsx", "fact_defaults": "private"},
        "facts": {"password": "unexpected", "comments": "not copied"},
    })
    assert set(data) == {"project", "number", "vom", "registry"}
    assert data["vom"].endswith("vom.xlsx")


def test_dynamic_guard_uses_the_known_quantity_check():
    from production_app.catalog_ledger import quantity

    with pytest.raises(Stop) as info:
        quantity(None, "Показатель из действующего листа")
    result = diagnose(info.value, task="check")
    assert result["code"] == "STOCK_SHORT"
    assert result["details"]["origin"].startswith("production_app.catalog_ledger:")
    assert result["raw"] == "Показатель из действующего листа: не заполнено подтверждённое целое количество."

def test_missing_registry_wrapped_by_excel_is_not_reported_as_a_lock(tmp_path):
    from passport_app.config import PassportError
    from passport_app.excel import sha256
    path = tmp_path / 'Реестр.xlsx'
    with pytest.raises(PassportError) as failure:
        sha256(path)
    result = diagnose(failure.value, task='check')
    assert result['code'] == 'LOCAL_FILE'
    assert result['cause'] == 'Система не нашла указанный файл.'
    assert result['details']['file'] == str(path)
    assert all('закройте' not in step.casefold() for step in result['steps'])

