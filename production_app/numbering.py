"""Canonical passport and act number syntax for the production workflow."""
import re

_SERIES_PART = r'[0-9A-Za-zА-Яа-яЁё]+'
# Preserve the existing positive-integer rule for wholly numeric series.
_SERIES = rf'(?!0[0-9]*/){_SERIES_PART}(?:[.-]{_SERIES_PART})*'
PASSPORT_PATTERN = rf'[1-9][0-9]*/(?:{_SERIES}/)?20[0-9]{{2}}'
PASSPORT_NUMBER = re.compile(PASSPORT_PATTERN)
ACT_PATTERN = rf'{PASSPORT_PATTERN}(?:-[1-3])?'
ACT_NUMBER = re.compile(rf'(?P<passport>{PASSPORT_PATTERN})(?:-[1-3])?')
