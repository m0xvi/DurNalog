# -*- coding: utf-8 -*-
"""Усадьба: фиксированная структура — сопоставление колонок не требуется.

Регрессия на KeyError ('usd', 'data') в предфазе обработки.
"""
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from schemas import SCHEMAS, needs_mapping


def test_usadba_needs_no_mapping():
    assert not needs_mapping('usd', 'data')
    assert not needs_mapping('usd', 'rooms')
    assert ('usd', 'data') not in SCHEMAS
    assert ('usd', 'rooms') not in SCHEMAS


def test_api_hotels_only_map_manual_room_assignment_files():
    for hotel in ('tch', 'dna'):
        assert needs_mapping(hotel, 'rooms')
        assert not needs_mapping(hotel, 'data')
