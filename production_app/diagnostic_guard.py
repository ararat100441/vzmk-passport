"""Shared safety checks for local diagnostic repairs."""

from .storage import Stop, local_root, read, safe, sha


def settings_snapshot(cfg):
    path = safe(local_root()/'rc3-marked-settings.json')
    if not path.exists():
        return {'path': str(path), 'sha256': None}
    before = sha(path)
    current = read(path)
    keys = ('registry', 'output', 'first_passport_documents', 'training',
            'catalog_choices', 'accounting_catalogs')
    if not isinstance(current, dict) or any(current.get(key) != cfg.get(key) for key in keys) or sha(path) != before:
        raise Stop('Рабочие настройки изменились. Откройте объект и сформируйте предложение заново.')
    return {'path': str(path), 'sha256': before}


def check_repair_records(target):
    for name in ('diagnostic-repair', 'catalog-history-repairs'):
        root = safe(target.parent/'.vzmk-service-archive'/name)
        for receipt in root.glob('*/repair.json'):
            record = read(safe(receipt))
            if record.get('target') == str(target) and record.get('status') not in {
                'COMPLETE', 'ROLLED_BACK', 'NOT_APPLIED',
            }:
                raise Stop('Результат предыдущего исправления не подтверждён. Повторная запись заблокирована: '
                           + str(receipt), diagnostic_code='CATALOG_WRITE', file=str(target), journal=str(receipt))
