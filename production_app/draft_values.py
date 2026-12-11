"""Generate and reuse numeric previews of the entered AKZ ranges."""
from bisect import bisect_left
from decimal import Decimal, ROUND_CEILING, ROUND_FLOOR
from random import Random

from .facts import numeric
from .measurement_ranges import DRAFT_SOURCE, FIELDS, NO_TEMPERATURE_PAIR, interval_inputs,magnus_dew_point
from .storage import Stop, digest

def interval_fields(inputs):
    """Index air, surface, humidity and separate wet/dry intervals by UI field."""
    fields = {key: inputs[key] for key in ('air', 'surface', 'humidity', 'wet')
              if isinstance(inputs.get(key), dict)}
    for source, prefix in (('layer_intervals', 'layer_'), ('wet_intervals', 'wet_')):
        for row in inputs.get(source) or ():
            if isinstance(row, dict) and row.get('layer') in (1, 2, 3):
                fields[prefix + str(row['layer'])] = row
    return fields


def numeric_bounds(key,pair):
    limits=FIELDS.get(key,FIELDS['thickness'])
    low,high=[numeric(pair.get(edge) if isinstance(pair,dict) else None,key,*limits)
              for edge in ('min','max')]
    if low>high:
        raise Stop('Начало диапазона превышает конец: '+key)
    return low,high,{'min':format(low.normalize(),'f'),'max':format(high.normalize(),'f')}


def sample_scope(project,number,variant):
    # The VOM and shipment date may change without creating another choice.
    return [project,number,str(variant)]


def sample_interval(key, pair, previous, scope):
    if any(pair.get(edge) is None or not str(pair[edge]).strip() for edge in ('min', 'max')):
        return None
    low,high,bounds=numeric_bounds(key,pair)
    if isinstance(previous,dict) and all(previous.get(k)==v for k,v in bounds.items()):
        try:
            numeric(previous.get('value'),key,low,high)
            return previous
        except Stop:
            pass
    step = Decimal('0.1') if key in ('air', 'surface') else Decimal(1)
    first = int((low / step).to_integral_value(rounding=ROUND_CEILING))
    last = int((high / step).to_integral_value(rounding=ROUND_FLOOR))
    if first > last:
        # Numeric bounds give the same grid regardless of trailing zeroes.
        step = Decimal(1).scaleb(min(low.normalize().as_tuple().exponent,
                                     high.normalize().as_tuple().exponent))
        first, last = int(low / step), int(high / step)
    rng = Random(digest([scope, key, bounds]))
    value = format(step * rng.randint(first, last), 'f')
    return {**bounds, 'value': value}


def preview_values(inputs, previous, scope, *, strict=False):
    result = {}
    for key, pair in interval_fields(inputs).items():
        try:
            sample = sample_interval(key, pair, previous.get(key), scope)
        except Stop:
            if strict:
                raise
            continue
        if sample is not None:
            result[key] = sample
    if {'air', 'surface'} <= result.keys():
        try:
            select_temperature_pair(result, scope)
        except Stop:
            if strict:
                raise
            for key in ('air', 'surface'):
                result.pop(key)
    return result


def select_temperature_pair(samples, scope):
    air, surface = (samples[key] for key in ('air', 'surface'))
    if Decimal(air['value']) > Decimal(surface['value']):
        return

    def grid(sample):
        low, high = (Decimal(sample[edge]) for edge in ('min', 'max'))
        first = int((low * 10).to_integral_value(rounding=ROUND_CEILING))
        last = int((high * 10).to_integral_value(rounding=ROUND_FLOOR))
        return sorted({low, high, *(Decimal(i).scaleb(-1) for i in range(first, last + 1))})

    surfaces = grid(surface)
    feasible_air = [value for value in grid(air) if value > surfaces[0]]
    if not feasible_air:
        raise Stop(NO_TEMPERATURE_PAIR)
    rng = Random(digest([scope, 'temperature_pair',
                         [sample[edge] for sample in (air, surface) for edge in ('min', 'max')]]))
    selected_air = rng.choice(feasible_air)
    selected_surface = rng.choice(surfaces[:bisect_left(surfaces, selected_air)])
    samples.update(air={**air, 'value': format(selected_air, 'f')},
                   surface={**surface, 'value': format(selected_surface, 'f')})


def recorded_samples(climate):
    """Read issued values without running the selection algorithm."""
    if climate.get('calculation_samples'):
        return climate['calculation_samples']
    intervals=climate.get('measurement_intervals') or {}
    fields=interval_fields(interval_inputs(intervals))
    values={key:climate[key] for key in ('air','surface','humidity') if key in climate}
    if 'wet_thickness' in climate:
        values['wet']=climate['wet_thickness']
    for row in climate.get('wet_averages',[]):
        values[f"wet_{row['layer']}"]=row['average']
    cumulative=Decimal(0)
    for row in climate.get('dry_averages',[]):
        current=Decimal(row['average'])
        values[f"layer_{row['layer']}"]=format(current-cumulative,'f')
        cumulative=current
    if 'layer_1' not in values and 'thickness' in climate and len(intervals.get('layers',[]))==1:
        values['layer_1']=climate['thickness']
    return {key:{**numeric_bounds(key,fields[key])[2],'value':value}
            for key,value in values.items() if key in fields}


def draft_climate(samples, coats):
    values = {key: sample['value'] for key, sample in samples.items()}
    climate = {k: values[k] for k in ('air', 'surface', 'humidity') if k in values}
    if 'air' in climate and 'humidity' in climate and Decimal(climate['humidity']) > 0:
        climate['dew'] = format(magnus_dew_point(climate['air'], climate['humidity']), 'f')
    if coats == 1 and 'wet' in values:
        climate['wet_thickness'] = values['wet']
    if coats in (1, 2, 3):
        dry, wet = Decimal(0), Decimal(0)
        dry_rows, wet_rows = [], []
        for i in range(1, coats + 1):
            key = f'layer_{i}'
            if key in values and len(dry_rows) == i - 1:
                dry += Decimal(values[key])
                dry_rows.append({'layer': i, 'average': format(dry, 'f')})
            key = f'wet_{i}'
            if key in values and len(wet_rows) == i - 1:
                wet += Decimal(values[key])
                wet_rows.append({'layer': i, 'average': values[key], 'cumulative': format(wet, 'f')})
        if len(dry_rows) == coats:
            climate['thickness'] = format(dry, 'f')
            if coats > 1:
                climate['dry_averages'] = dry_rows
        if coats > 1 and len(wet_rows) == coats:
            climate.update(wet_averages=wet_rows, wet_total=format(wet, 'f'))
    if climate:
        climate['midrange_source'] = DRAFT_SOURCE
    return climate

