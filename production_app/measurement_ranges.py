"""Preserve measured ranges and calculated AKZ values, including legacy midranges."""
from copy import deepcopy
from decimal import Decimal, ROUND_HALF_UP
from math import log, isfinite
from .facts import numeric
from .storage import Stop

DRAFT_SOURCE = 'DRAFT_RANGE_SAMPLE'
RANGE_SOURCE = 'CURRENT_CONFIRMED_MEASURED_RANGE'
RANGE_SAMPLE_METHOD = 'RANGE_SAMPLE_V1'
NO_TEMPERATURE_PAIR = ('АКЗ: в диапазонах «От–До» нет допустимой пары температур. '
                       'Верхняя граница температуры воздуха должна быть выше '
                       'нижней границы температуры поверхности.')

FIELDS={'air':(Decimal('-60'),Decimal('80')),
        'surface':(Decimal('-60'),Decimal('100')),
        'humidity':(Decimal('0'),Decimal('100')),
        'dew':(Decimal('-80'),Decimal('80')),
        'thickness':(Decimal('0.001'),None)}

LABELS={'air':'температуру воздуха','surface':'температуру поверхности',
        'humidity':'влажность','wet':'толщину мокрого слоя',
        'thickness':'толщину сухого слоя'}

def climate_bounds(variant,key,raw):
    """Keep original entered strings; give the operator a visible field name."""
    bounds=FIELDS['thickness' if key=='wet' else key]
    values=[]
    for edge,title in (('min','От'),('max','До')):
        try:values.append(numeric(raw.get(edge) if isinstance(raw,dict) else None,
                                  LABELS[key],*bounds))
        except Stop as exc:
            raise Stop('АКЗ №'+str(variant)+': проверьте '+LABELS[key]+' — '+title) from exc
    if values[0]>values[1]:
        raise Stop('АКЗ №'+str(variant)+': проверьте '+LABELS[key]+' — От превышает До. Начало диапазона превышает конец.')
    return values


def climate_midrange(variant,key,raw):
    return format(sum(climate_bounds(variant,key,raw))/Decimal('2'),'f')


def midrange(low,high,label,minimum=None,maximum=None):
    a=numeric(low,label+' от',minimum,maximum)
    b=numeric(high,label+' до',minimum,maximum)
    if a>b:
        raise Stop('Начало диапазона превышает конец: '+label)
    return format((a+b)/Decimal('2'),'f')



def magnus_dew_point(air_c,relative_humidity):
    """Compute °C using Magnus formula 17.62 / 243.12 over water.

    Round the displayed temperature to a tenth of a degree.
    """
    air=numeric(air_c,'температура воздуха',Decimal('-60'),Decimal('80'))
    rh=numeric(relative_humidity,'относительная влажность',Decimal('0'),Decimal('100'))
    if rh<=0:
        raise Stop('Влажность должна быть больше 0% для расчёта точки росы.')
    gamma=log(float(rh)/100)+17.62*float(air)/(243.12+float(air))
    result=243.12*gamma/(17.62-gamma)
    if not isfinite(result):
        raise Stop('Не удалось рассчитать точку росы.')
    return Decimal(str(result)).quantize(Decimal('0.1'),rounding=ROUND_HALF_UP)


def validate_temperature_order(climate):
    """User-approved policy air > surface; surface >= dew point + 3 °C."""
    air=numeric(climate.get('air'),'температура воздуха',Decimal('-60'),Decimal('80'))
    surface=numeric(climate.get('surface'),'температура поверхности',Decimal('-60'),Decimal('100'))
    dew=numeric(climate.get('dew'),'точка росы',Decimal('-100'),Decimal('80'))
    if air <= surface:
        raise Stop('АКЗ: температура воздуха должна быть строго выше '
                   'температуры поверхности. Проверьте диапазоны.')
    if surface < dew+Decimal('3'):
        raise Stop('АКЗ: температура поверхности должна быть не менее '
                   'чем на 3 °C выше точки росы.')
    return True


def measurements_from_ranges(variant,inputs,*,coats=1,sample_scope=None,previous=None):
    """Build current ranges and values. Only legacy callers omit the sample scope."""
    if type(variant) is not int or variant not in range(4):
        raise Stop('Некорректный вариант АКЗ.')
    if type(coats) is not int or coats not in (1,2,3):
        raise Stop('Неподдерживаемое количество слоёв АКЗ.')
    result={'variant':variant,'midrange_source':RANGE_SOURCE,
            'measurement_intervals':{}}
    for key in ('air','surface','humidity'):
        raw=inputs.get(key)
        low,high=climate_bounds(variant,key,raw)
        if sample_scope is None:
            result[key]=format((low+high)/2,'f')
        result['measurement_intervals'][key]=dict(raw)
    layer_intervals=inputs.get('layer_intervals')
    if not isinstance(layer_intervals,list) or len(layer_intervals)!=coats:
        raise Stop('Укажите текущие фактические диапазоны всех используемых слоёв.')
    sorted_layers={}
    for row in layer_intervals:
        if not isinstance(row,dict) or type(row.get('layer')) is not int:
            raise Stop('Неверный номер слоя в фактическом диапазоне.')
        i=row['layer']
        if i not in range(1,coats+1) or i in sorted_layers:
            raise Stop('Повторён или пропущен слой АКЗ.')
        a=numeric(row.get('min'),'фактическая толщина слоя от',Decimal('.001'))
        b=numeric(row.get('max'),'фактическая толщина слоя до',Decimal('.001'))
        if a>b:
            raise Stop('Толщина слоя от превышает до.')
        sorted_layers[i]={'layer':i,'min':row['min'] if sample_scope is not None else format(a,'f'),
                          'max':row['max'] if sample_scope is not None else format(b,'f')}
    if set(sorted_layers)!=set(range(1,coats+1)):
        raise Stop('Не указаны все слои АКЗ.')
    intervals=result['measurement_intervals']
    intervals['layers']=[sorted_layers[i] for i in range(1,coats+1)]
    if coats==1 and inputs.get('wet'):
        intervals['wet']=dict(inputs['wet'])
        climate_bounds(variant,'wet',intervals['wet'])
    if coats==2 and not inputs.get('wet_intervals') and sample_scope is None:
        raise Stop('Двухслойный акт: укажите мокрую толщину каждого слоя.')
    if sample_scope is not None:
        from .akz_layer_totals import wet_layer_intervals
        from .draft_values import draft_climate,preview_values
        if coats>1:
            wet=inputs.get('wet_intervals')
            wet_layer_intervals(wet,coats)
            intervals['wet_layers']=sorted(
                ({key:row[key] for key in ('layer','min','max')} for row in wet),
                key=lambda row:row['layer'])
        validate_range_safety(variant,intervals)
        samples=preview_values(interval_inputs(intervals),previous or {},sample_scope,strict=True)
        result.update(draft_climate(samples,coats),midrange_source=RANGE_SOURCE,
                      calculation_method=RANGE_SAMPLE_METHOD,calculation_samples=samples,
                      dew_method='MAGNUS_17.62_243.12')
        if coats>1:
            result['layers']=deepcopy(intervals['layers'])
        verify_sampled_provenance(result)
        return result

    result['midrange_method']='(от+до)/2'
    result['dew']=format(magnus_dew_point(result['air'],result['humidity']),'f')
    result['dew_method']='MAGNUS_17.62_243.12'
    validate_temperature_order(result)
    total=Decimal(0)
    dry=[]
    for i in range(1,coats+1):
        row=sorted_layers[i]
        total+=(Decimal(row['min'])+Decimal(row['max']))/2
        dry.append({'layer':i,'average':format(total,'f')})
    result['thickness']=format(total,'f')
    if 'wet' in intervals:
        result['wet_thickness']=climate_midrange(variant,'wet',intervals['wet'])
    if coats in (2,3):
        # Only independent per-coat dry ranges are added; exported
        # dry_averages are cumulative after each successive coat.
        result['layers']=[sorted_layers[i] for i in range(1,coats+1)]
        result['dry_averages']=dry
    return result


def interval_inputs(intervals):
    return {**{key:intervals[key] for key in ('air','surface','humidity','wet') if key in intervals},
            'layer_intervals':intervals.get('layers',[]),
            'wet_intervals':intervals.get('wet_layers',[])}


def validate_range_safety(variant,intervals):
    """Retain the former acceptance gate independently of the new selection."""
    bounds={key:climate_bounds(variant,key,intervals.get(key))
            for key in ('air','surface','humidity')}
    if bounds['air'][1]<=bounds['surface'][0]:
        raise Stop(NO_TEMPERATURE_PAIR)
    reference={key:sum(pair)/2 for key,pair in bounds.items()}
    reference['dew']=magnus_dew_point(reference['air'],reference['humidity'])
    numeric(reference['dew'],'точка росы',-80,80)
    return validate_temperature_order(reference)


def verify_sampled_provenance(climate):
    from .draft_values import draft_climate,interval_fields,numeric_bounds
    from .akz_layer_totals import wet_layer_intervals
    intervals=climate.get('measurement_intervals')
    samples=climate.get('calculation_samples')
    if (climate.get('midrange_source')!=RANGE_SOURCE or not isinstance(intervals,dict)
            or not isinstance(samples,dict) or 'dew' in intervals
            or climate.get('dew_method')!='MAGNUS_17.62_243.12'):
        raise Stop('АКЗ: не подтверждён источник расчётных значений диапазона.')
    layers=intervals.get('layers')
    if (not isinstance(layers,list) or not 1<=len(layers)<=3
            or any(not isinstance(row,dict) or type(row.get('layer')) is not int
                   or row['layer']!=i for i,row in enumerate(layers,1))):
        raise Stop('Некорректная последовательность слоёв АКЗ.')
    coats=len(layers)
    if coats>1:
        wet_layer_intervals(intervals.get('wet_layers'),coats)
        if climate.get('layers')!=layers:
            raise Stop('АКЗ: изменены исходные сухие диапазоны слоёв.')
    validate_range_safety(climate.get('variant'),intervals)
    fields=interval_fields(interval_inputs(intervals))
    if fields.keys()!=samples.keys():
        raise Stop('АКЗ: неполная сохранённая выборка из диапазонов.')
    for key,pair in fields.items():
        low,high,bounds=numeric_bounds(key,pair)
        saved=samples[key]
        if (not isinstance(saved,dict) or any(saved.get(edge)!=value for edge,value in bounds.items())):
            raise Stop('АКЗ: изменены границы сохранённой выборки — '+key)
        numeric(saved.get('value'),key,low,high)
    calculated=draft_climate(samples,coats)
    for key in ('air','surface','humidity','dew','thickness','wet_thickness',
                'dry_averages','wet_averages','wet_total'):
        if climate.get(key)!=calculated.get(key):
            raise Stop('АКЗ: изменено сохранённое расчётное значение — '+key)
    if not {'air','surface','humidity','dew','thickness'}.issubset(calculated):
        raise Stop('АКЗ: неполные расчётные значения.')
    numeric(calculated['dew'],'точка росы',-80,80)
    return validate_temperature_order(climate)


def verify_retained_samples(original,current,variants):
    """Bind an amendment to the verified selection of each retained AKZ variant."""
    fields=('calculation_method','calculation_samples','measurement_intervals','midrange_source',
            'dew_method','air','surface','humidity','dew','thickness','wet_thickness','layers',
            'dry_averages','wet_averages','wet_total')
    present={climate['variant']:climate for climate in current}
    for old in original:
        variant=old['variant']
        if variant in variants and old.get('calculation_method')==RANGE_SAMPLE_METHOD:
            new=present.get(variant,{})
            if any(new.get(field)!=old.get(field) for field in fields):
                raise Stop('АКЗ №'+str(variant)+': изменены сохранённые диапазоны или расчётные значения '
                           'выпущенного паспорта. Откройте его фактические результаты заново.')


def verify_midrange_provenance(climate):
    if climate.get('midrange_source') == DRAFT_SOURCE:
        raise Stop('Расчётные значения черновика нельзя использовать как измерения АКЗ.')
    if 'calculation_method' in climate:
        if climate['calculation_method']!=RANGE_SAMPLE_METHOD:
            raise Stop('АКЗ: неизвестный способ расчёта значений диапазона.')
        return verify_sampled_provenance(climate)
    if 'measurement_intervals' not in climate:
        return True   # existing historical/older accepted form without range UI
    if climate.get('midrange_source')!=RANGE_SOURCE:
        raise Stop('Нет подтверждения источника диапазонов климата/толщины.')
    ints=climate['measurement_intervals']
    for key in ('air','surface','humidity'):
        if key not in ints or key not in climate:
            raise Stop('Неполный фактический диапазон '+key)
        low,high=FIELDS[key]
        expected=midrange(ints[key]['min'],ints[key]['max'],key,low,high)
        if numeric(climate[key],key)!=numeric(expected,key):
            raise Stop('Середина диапазона изменена: '+key)
    if 'dew' in ints or climate.get('dew_method')!='MAGNUS_17.62_243.12':
        raise Stop('Точка росы должна быть рассчитана по Магнусу, '
                   'а не введена вручную.')
    expected_dew=magnus_dew_point(climate['air'],climate['humidity'])
    if numeric(climate.get('dew'),'точка росы')!=expected_dew:
        raise Stop('Расчётная точка росы была изменена.')
    validate_temperature_order(climate)
    intervals=ints.get('layers',[])
    if not intervals:
        raise Stop('Не указан фактический диапазон покрытия.')
    total=Decimal(0)
    cumulative=[]
    for i,row in enumerate(intervals,1):
        if row['layer']!=i:
            raise Stop('Некорректная последовательность слоёв.')
        total+=Decimal(midrange(row['min'],row['max'],'слой '+str(i),
                                Decimal('.001')))
        cumulative.append(total)
    if numeric(climate['thickness'],'толщина')!=total:
        raise Stop('Середина диапазона толщины была изменена.')
    if len(intervals)>1:
        saved=climate.get('dry_averages')
        if not isinstance(saved,list) or len(saved)!=len(cumulative):
            raise Stop('Нет расчётных сухих толщин каждого слоя АКЗ.')
        for i,(row,expected) in enumerate(zip(saved,cumulative),1):
            if (not isinstance(row,dict) or
                    type(row.get('layer')) is not int or row['layer']!=i or
                    numeric(row.get('average'),'сухой слой '+str(i))!=expected):
                raise Stop('Изменена накопительная сухая толщина слоя '+str(i)+'.')
    if 'wet' in ints:
        expected=midrange(ints['wet']['min'],ints['wet']['max'],'мокрый слой',Decimal('.001'))
        if numeric(climate.get('wet_thickness'),'мокрый слой')!=Decimal(expected):
            raise Stop('Середина диапазона мокрого слоя была изменена.')
    from .akz_layer_totals import verify_wet_layers
    verify_wet_layers(climate)
    return True
