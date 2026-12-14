"""Object/profile defaults and explicitly confirmed per-mark exceptions.

Order is the physical order of approved workbook rows, never alphabetical.
Automatic defaults are engineering suggestions, never proof of compliance.
"""
from copy import deepcopy
from pathlib import Path
from profiles_stage4.model import normalize_profile,profile_family_matches
from .automatic_acts import (_approved_rows,geometry_workbook_issue,manual_geometry_issue,
                             PROFILE_READ_ERRORS,requires_geometry_catalog,catalogue_round_pipe,
                             geometry_profile_key,round_pipe_dimensions)
from .storage import Stop,sha


def geometry_choice_input(registry,manual):
    """Choose the row needing profile geometry and preserve registry defaults."""
    if requires_geometry_catalog([registry]):
        return registry,True
    if requires_geometry_catalog([manual]):
        return manual,False
    return None,False


class GeometrySelection:
    def __init__(self,path,cfg,project,*,affected=None):
        self.path=Path(path)
        try:
            self.pin=sha(self.path);self.known=_approved_rows(self.path)
            if sha(self.path)!=self.pin:raise Stop('Изменился источник Профили.xlsx во время чтения.')
        except PROFILE_READ_ERRORS as exc:
            if affected is None:
                raise
            raise geometry_workbook_issue(affected,self.path,exc) from exc
        self.cfg=deepcopy(cfg);self.project=project
        self.shared=self.cfg.setdefault('geometry_profile_choices',{}).setdefault(project,{})
        self.exceptions=self.cfg.setdefault('geometry_mark_exceptions',{}).setdefault(project,{})
        self.legacy=self.cfg.get('geometry_choices',{}).get(project,{})

    def key(self,profile):
        key=geometry_profile_key(profile)
        if key not in self.known and key.startswith('['):
            rows=self.known.get(key[1:],[])
            if rows and all(p['family']=='Швеллер' for _,p in rows):key=key[1:]
        return key

    def options(self,profile):
        explicit_round=round_pipe_dimensions(profile) is not None
        return list(dict.fromkeys(p['standard'] for _,p in self.known.get(self.key(profile),[])
                                  if p['standard'] and not p.get('conflict')
                                  and (not explicit_round or p['family']=='Круглая труба')
                                  and profile_family_matches(profile,p['family'])))

    def confirmed_standard(self,mark,profile):
        key=self.key(profile)
        legacy_key=normalize_profile(profile)
        exception=self.exceptions.get(mark,{})
        chosen=exception.get('standard') if exception.get('profile') in (key,legacy_key) else None
        return chosen or self.legacy.get(mark) or self.shared.get(key) or self.shared.get(legacy_key)

    def resolve(self,mark,profile,*,saved_standard='',allow_default=True):
        if not str(profile or '').strip():return ''  # no invented profile
        options=self.options(profile)
        chosen=self.confirmed_standard(mark,profile) or saved_standard
        if not options:
            if not chosen and catalogue_round_pipe(self.known,profile):
                return ''
            raise Stop('Марка '+mark+': профиль '+profile+' отсутствует в утверждённом Профили.xlsx.')
        if chosen and chosen not in options:
            raise Stop('Изменился источник Профили.xlsx: сохранённый ГОСТ «'+chosen+
                       '» для профиля '+profile+' (марка '+mark+') больше недопустим. Проверьте источник и явно выберите ГОСТ заново.')
        allow_default=allow_default and round_pipe_dimensions(profile) is None
        return chosen or (options[0] if allow_default or len(options)==1 else '')

    def manual_standard(self,row,*,require_choice=True):
        """Only an explicit choice or a unique applicable standard is evidence."""
        mark=row['mark']
        profile=str(row.get('profile') or '').strip()
        options=self.options(profile) if profile else []
        chosen=self.confirmed_standard(mark,profile)
        if not options:
            if not chosen and catalogue_round_pipe(self.known,profile):
                return ''
            raise manual_geometry_issue(row,'Нет применимого ГОСТ / НД в утверждённом Профили.xlsx.')
        if chosen in options:
            return chosen
        if not chosen and len(options)==1:
            return options[0]
        if not require_choice:
            return ''
        reason=(f'Ранее выбранный ГОСТ «{chosen}» отсутствует среди применимых.'
                if chosen else 'Для ручного УЗК подходящих ГОСТ несколько. Выбор не подтверждён.')
        raise Stop(f'УЗК: марка {mark}, профиль {profile}. {reason} '
                   f'Доступны: {", ".join(options)}. Выберите ГОСТ в «Фактических результатах».',
                   diagnostic_code='GEOMETRY_MANUAL_STANDARD', mark=mark, profile=profile,
                   standard=chosen or 'не подтверждён', geometry_fields='L и S', file=str(self.path))

    def apply_manual_standards(self,rows):
        for row in rows:
            if requires_geometry_catalog([row]):
                row['standard']=self.manual_standard(row)

    def choose(self,mark,profile,standard,*,individual):
        key=self.key(profile)
        if standard not in self.options(profile):raise Stop('Неутверждённый ГОСТ для марки '+mark)
        if individual:self.exceptions[mark]={'profile':key,'standard':standard}
        else:
            self.shared[key]=standard
            # Choosing the shared scope explicitly removes THIS mark's
            # exception. Other confirmed exceptions remain independent.
            self.exceptions.pop(mark,None)
        if mark in self.legacy:
            self.legacy=dict(self.legacy);self.legacy.pop(mark)
            self.cfg.setdefault('geometry_choices',{})[self.project]=self.legacy

    def settings(self):return deepcopy(self.cfg)

    def verify_source(self):
        if sha(self.path)!=self.pin:raise Stop('Изменился источник Профили.xlsx после выбора ГОСТ. Откройте фактические результаты заново.')


def manual_geometry_options(path,cfg,project,rows,*,expected_sha):
    affected=next((row for row in rows if requires_geometry_catalog([row])),None)
    if affected is None:
        return {}
    selection=GeometrySelection(path,cfg,project,affected=affected)
    if selection.pin!=expected_sha:
        raise Stop('УЗК: справочник геометрии изменился после выбора.',diagnostic_code='GEOMETRY_SOURCE')
    selection.apply_manual_standards(rows)
    return {'approved_rows':selection.known}
