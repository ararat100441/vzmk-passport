"""Owner's explicit CURRENT-control declaration, never a simulated protocol.

The pre-release engineering plan contains no positive verdict. Only a single
explicit approval (with PDF preview or direct no-preview issue) may create
this declaration, sealed to that exact plan.
"""
from copy import deepcopy
from pathlib import Path
from .storage import Stop,sha,read

SCHEMA='VZMK_CURRENT_CONTROL_OWNER_1'
STATEMENT=('Подтверждаю, что текущий ВИК выполнен и соответствует требованиям; '
           'плановый УЗК выполнен и соответствует требованиям; '
           'измерения применяемых АКЗ относятся к текущей отгрузке и достоверны. '
           'Исторические заключения и графические подписи образца не являются новым контролем.')

def statement_for(facts):
    statement=STATEMENT
    if any(row.get('uzk_manual_quantity', 0) for row in facts.get('marks', ())):
        statement=statement.replace('плановый УЗК', 'весь УЗК по комплекту, включая дополнительный ручной УЗК,')
    if facts.get('retained_registry_uzk'):
        statement+='\n'+retention_statement(facts['retained_registry_uzk'])
    from .measurement_ranges import RANGE_SAMPLE_METHOD
    if any(climate.get('calculation_method')==RANGE_SAMPLE_METHOD for climate in facts.get('climates',())):
        statement+='\nЗначения климата и толщин АКЗ рассчитаны по подтверждённым фактическим диапазонам.'
    return statement


def retention_statement(scope):
    from .automatic_acts import format_uzk_length
    lines=[f"Подтверждаю, что в оставшейся отгрузке «{scope['project']}» №{scope['number']} "
           "присутствуют все указанные ниже изделия с ранее выполненным реестровым УЗК. "
           "Геометрия этого контроля сохраняется."]
    for row in scope['marks']:
        parts=', '.join(f"{'/'.join(part['segments'])} {format_uzk_length(part['length_mm'])}×{part['thickness_mm']} мм"
                        for part in row['geometry'])
        lines.append(f"{row['mark']}: {row['before']} → {row['kept']} шт., "
                     f"УЗК сохранён для {row['registry_quantity']} шт. ({parts}). Списание и возврат — 0.")
    return '\n'.join(lines)

def engineering_facts(saved,profile):
    from .automatic_acts import has_manual_geometry
    from .working_facts import form_material
    from .simple_facts import prepare_for_check
    data=deepcopy(saved);data['owner_confirmation_required']=True
    if not data.get('marks'):raise Stop('Откройте «Фактические результаты»: марки текущей ВОМ ещё не проверены.')
    data['evidence']=[]
    for row in data.get('marks',[]):
        raw=str(row.get('akz','')).strip()
        if not str(row.get('profile') or '').strip() and not (
                row.get('uzk_quantity') not in (0,'0',None,'') and has_manual_geometry(row)):
            raise Stop('Для марки '+str(row['mark'])+' заполните профиль.')
        if raw not in ('0','1','2','3'):raise Stop('Для марки '+str(row['mark'])+' заполните действующее назначение АКЗ. Пустое назначение не равно №0.')
        row['paint']=form_material(profile,int(raw)) or row.get('paint','')
        # These fields are not inferred or copied from an issued sample.
        for key in ('vik_result','uzk_result','vik_basis','basis'):row.pop(key,None)
    return prepare_for_check(data)

def declaration(plan,verified_sha):
    return {'schema':SCHEMA,'project':plan['project'],'number':plan['number'],
            'plan_seal':plan['seal'],'verified_sha256':verified_sha,
            'statement':statement_for(plan.get('facts', {})),'attested':True}

def require_declaration(plan,confirmation):
    owner=confirmation.get('current_control')
    if not isinstance(owner,dict) or owner!=declaration(plan,confirmation.get('verified_sha256')):
        raise Stop('Нет явного заявления владельца о текущем контроле именно этого комплекта.')
    if not confirmation.get('approved') or not (confirmation.get('reviewed') is True or confirmation.get('direct_issue_confirmed') is True):
        raise Stop('Не подтверждены проверка данных и выпуск.')
    if confirmation.get('verified_sha256')!=sha(Path(plan['run'])/'verified.json'):
        raise Stop('Подтверждение относится к другому проверенному комплекту.')
    return owner
