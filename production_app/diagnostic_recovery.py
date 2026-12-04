"""Read-only proposal to resume the same journal or roll it back.

The worker rechecks the approved snapshot, then calls the existing recovery
entry point. The ordinary Settings recovery remains available for other cases.
"""

from pathlib import Path

from . import core, coordinated
from .storage import Stop, digest, post_commit_path, safe, sha

RECOVERY_TASKS = {'resume': 'readback', 'rollback': 'recover'}
ROLLBACK_PHASES = {
    'BACKUP_VERIFIED', 'PUBLISH_INTENT', 'DOCUMENTS_PUBLISHED', 'NEEDS_READBACK',
    *('REPLACE_INTENT_'+role for role in ('REGISTRY', 'CATALOG', 'UZK')),
    *('REPLACED_'+role for role in ('REGISTRY', 'CATALOG', 'UZK')),
}


def _folder(folder, expected, path_check):
    checked = path_check(folder)
    if not checked.is_dir() or {p.name for p in checked.iterdir()} != set(expected):
        raise Stop('Комплект или архив изменён после сбоя: '+str(folder))
    for name, expected_sha in expected.items():
        if Path(name).name != name or not expected_sha or sha(path_check(checked/name)) != expected_sha:
            raise Stop('Комплект или архив изменён после сбоя: '+str(folder/name))


def preview(registry, journal, action):
    if action not in RECOVERY_TASKS:
        raise Stop('Неизвестное действие восстановления.')
    resolver = post_commit_path if action == 'resume' else safe
    registry = resolver(registry)
    journal = resolver(journal)
    if journal.parent.parent != registry.parent/'.vzmk-operations' or journal.name != 'journal.json':
        raise Stop('Журнал вне папки операций выбранного реестра.')
    state = core.journal_read(journal)
    if state['registry'] != str(registry) or journal.parent.name != state['id']:
        raise Stop('Журнал не соответствует выбранному реестру.')
    target = safe(state['target'])
    phase = state['phase']
    participants = state.get('participants', [])
    expected_docs = state.get('output_hashes', {}) | state.get('extra_hashes', {})
    if state.get('issue_sha256'):
        expected_docs['ISSUE.json'] = state['issue_sha256']
    files = [str(journal)]
    changes = []
    hashes = {}
    folders = {}
    if action == 'resume':
        checked, _, _, _ = core.post_commit_context(journal)
        if state != checked:
            raise Stop('Состояние операции изменилось. Откройте журнал повторно.')
        if participants:
            coordinated.verify_current(state)
        elif sha(registry) != (state['candidate_sha256'] if state['new'] else state['original_sha256']):
            raise Stop('Реестр изменился после записи.')
        for name, checked_sha in expected_docs.items():
            if Path(name).name != name or sha(resolver(target/name)) != checked_sha:
                raise Stop('Изменён документ: '+name)
        changes.append('Повторить контрольное чтение существующего комплекта. При успехе отметить тот же журнал как COMPLETE.')
        changes.append('Повторная запись книг, выпуск и списание не выполняются.')
    else:
        if (phase not in ROLLBACK_PHASES or len(participants) != 3
                or {item['role'] for item in participants} != {'registry', 'catalog', 'uzk'}
                or len({item['path'] for item in participants}) != 3
                or participants[0]['role'] != 'registry'
                or participants[0]['path'] != str(registry)):
            raise Stop('Для этого журнала откройте штатное восстановление в настройках.')
        # The guarded button is deliberately confined to states in which all
        # participants and backups can be proved before the confirmation.
        for item in participants:
            path = safe(item['path'])
            backup = safe(item['backup'])
            actual = sha(path)
            initial = item['original_sha256']
            if actual not in (initial, item['candidate_sha256']):
                raise Stop('Внешнее изменение '+str(path)+'; автоматический откат запрещён.')
            if backup != journal.parent/('backup-'+item['role']+path.suffix) or sha(backup) != initial:
                raise Stop('Резервная копия повреждена: '+str(backup))
            hashes[str(path)] = actual
            if actual != initial:
                files.append(str(path))
                changes.append('Восстановить '+str(path)+' из '+str(backup))
        previous = safe(state.get('previous_target', state['target']))
        archived = journal.parent/'original_documents'
        original_docs = state.get('original_documents')
        folders = {'target': target.exists(), 'previous': previous.exists(), 'archived': archived.exists()}
        if original_docs:
            if previous.parent != target.parent or archived.exists() and previous != target and previous.exists():
                raise Stop('Прежняя папка недоступна для восстановления.')
            _folder(archived if archived.exists() else previous, original_docs, safe)
            if archived.exists():
                files.extend([str(archived), str(previous)])
                changes.append('Вернуть прежний комплект из '+str(archived)+' в '+str(previous))
        if expected_docs:
            if target.exists() and (not original_docs or archived.exists()):
                _folder(target, expected_docs, safe)
                archive_root = (journal.parent if journal.parent.stat().st_dev == target.parent.stat().st_dev
                                else safe(target.parent/'.vzmk-service-archive'/state['id']/'recovery'))
                archive = archive_root/'unpublished_documents'
                if archive.exists():
                    raise Stop('Архив восстановления уже существует.')
                files.extend([str(target), str(archive)])
                changes.append('Перенести опубликованные документы в '+str(archive))
            elif phase == 'PUBLISH_INTENT':
                _folder(target.parent/('.pending-'+state['id']), expected_docs, safe)
            else:
                raise Stop('Не найден опубликованный комплект или его проверяемый архив.')
        changes.append('После сверки отметить этот журнал как ROLLED_BACK. Новый выпуск не запускается.')
    changes.insert(0, f'{state.get("project") or target.parent.name} · паспорт {state.get("number") or target.name} · {phase}')
    return {'kind': 'recovery', 'action': action, 'registry': str(registry),
            'journal': str(journal), 'changes': changes, 'files': files,
            'state_digest': digest(state), 'hashes': hashes, 'folders': folders,
            'continuation': 'Убедитесь в итоговом состоянии операции в журнале.'}


def run(plan, expected_action):
    if plan.get('action') != expected_action or preview(plan['registry'], plan['journal'], expected_action) != plan:
        raise Stop('Состояние изменилось после подтверждения. Откройте диагностику и подтвердите заново.')
    if expected_action == 'resume':
        return core.readback(plan['journal'], expected_state=plan['state_digest'])
    return core.recover(plan['journal'], expected_state=plan['state_digest'],
                        expected_hashes=plan['hashes'], expected_folders=plan['folders'])
