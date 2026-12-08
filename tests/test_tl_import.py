# -*- coding: utf-8 -*-
"""Импорт TravelLine: разбор броней в строки Excel (фикстуры, без сети)."""
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from core import (complete_mapping, guess_mapping, mapping_valid,
                  mapping_with_guessed_defaults, read_table)
from schemas import DNA_DATA_SCHEMA, TCH_DATA_SCHEMA, TCH_ROOMS_SCHEMA
from tl_client import (TL_DATA_COLUMNS, TL_DATA_MAP, TL_DIAGNOSTIC_FIELDS,
                       TL_EXTRA, COL_TOTAL, COL_ROOM, COL_CORPUS,
                       COL_TL_GUEST_COUNT,
                       COL_TL_DISCOUNT, COL_TL_DISCOUNT_PERCENT,
                       COL_TL_DISCOUNT_DATES, COL_TL_DAILY_SUM,
                       COL_TL_DAILY_CHECK, COL_TL_DISCOUNT_CAMPAIGN,
                       COL_TL_DISCOUNT_ADDED, COL_TL_DISCOUNT_RETAINED,
                       COL_TL_DISCOUNT_RULE, COL_TL_TAX_BASE,
                       COL_TL_PERIOD_PRICE, COL_TL_PERIOD_STATUS,
                       ROOM_LABEL_TEXT_PREFIX, inclusive_period_bounds,
                       accommodation_room_map, bookings_to_rows, channel_label,
                       tl_data_export_path, write_api_inspection_workbook,
                       write_data_workbook)


def _service(value):
    if isinstance(value, dict):
        service = dict(value)
        amount = service.pop('amount', None)
        if amount is not None:
            service.setdefault('total', {'priceAfterTax': amount})
        return service
    return {'total': {'priceAfterTax': value}}


def _stay(arr='2026-07-10T14:00', dep='2026-07-12T12:00', room=10000.0,
          services=(), guests=(('Иван', 'Петров'),), rt='Стандарт',
          rp='Базовый'):
    return {
        'stayDates': {'arrivalDateTime': arr, 'departureDateTime': dep},
        'total': {'priceAfterTax': room},
        'services': [_service(s) for s in services],
        'extraStayCharges': {'earlyArrival': None, 'lateDeparture': None},
        'guests': [{'firstName': f, 'lastName': l} for f, l in guests],
        'roomType': {'name': rt}, 'ratePlans': [{'name': rp}],
    }


def _book(number='20260701-8186-1', status='Active', stays=None,
          book_services=(), total=10000.0, source=None):
    return {'number': number, 'status': status,
            'roomStays': stays if stays is not None else [_stay()],
            'services': [_service(s) for s in book_services],
            'total': {'priceAfterTax': total},
            'source': source or {'type': 'Channel', 'code': 'YAX'}}

QS, QE = '2026-07-01', '2026-10-01'


def test_plain_booking_no_services():
    rows, rep = bookings_to_rows([_book()], QS, QE)
    assert rep['votes'] == {'A': 0, 'B': 0, '?': 0}  # неинформативна
    assert len(rows) == 1
    r = rows[0]
    assert r['Стоимость'] == 10000.0 and r['Допуслуги'] == 0.0
    assert r['Гость'] == 'Иван Петров' and r['Ночей'] == 2
    assert r[COL_TL_GUEST_COUNT] == 1
    assert r['Источник'] == 'TravelLine YAX'
    assert r['№ брони'] == '20260701-8186-1'


def test_guest_count_uses_each_roomstay_guest_entry_without_deduplication():
    first = _stay(guests=(('Иван', 'Петров'), ('Мария', 'Сидорова')))
    second = _stay(guests=(('Иван', 'Петров'),))
    second['guests'].append({})  # API guest record still counts without a name.
    rows, _ = bookings_to_rows(
        [_book(number='group-guests', stays=[first, second], total=20000)],
        QS, QE)

    assert [row[COL_TL_GUEST_COUNT] for row in rows] == [2, 2]
    assert sum(row[COL_TL_GUEST_COUNT] for row in rows) == 4
    assert rows[1]['Гость'] == 'Иван Петров'


def test_full_stay_discount_keeps_rule_without_inferred_night_dates(tmp_path):
    stay = _stay(arr='2026-08-22T14:00', dep='2026-08-27T12:00',
                 room=88448.20)
    stay['dailyRates'] = [
        {'date': '2026-08-22', 'priceBeforeTax': 17248.20},
        {'date': '2026-08-23', 'priceBeforeTax': 17800.00},
        {'date': '2026-08-24', 'priceBeforeTax': 17800.00},
        {'date': '2026-08-25', 'priceBeforeTax': 17800.00},
        {'date': '2026-08-26', 'priceBeforeTax': 17800.00},
    ]
    stay['total'] = {
        'priceBeforeTax': 88448.20,
        'priceAfterTax': 88448.20,
        'discounts': [{
            'amount': 551.80, 'percent': 3.1,
            'discountType': 'Percentage', 'name': 'Скидка первая ночь',
        }],
    }
    booking = _book(stays=[stay], total=88448.20)
    rows, report = bookings_to_rows([booking], QS, QE)

    row = rows[0]
    assert row['Стоимость'] == 88448.20  # исходная цена проживания со скидкой
    assert row['Итог брони'] == 88448.20  # сумма API остаётся без изменений
    assert row[COL_TL_DISCOUNT] == 551.80
    assert row[COL_TL_DISCOUNT_PERCENT] == '3.1%'
    assert row[COL_TL_DISCOUNT_DATES] == 'Не распределена по датам'
    assert row[COL_TL_DAILY_SUM] == 88448.20
    assert row[COL_TL_DAILY_CHECK] == 'Сошлось по ночным тарифам'
    assert row[COL_TL_DISCOUNT_CAMPAIGN] == 'Скидка первая ночь'
    assert row[COL_TL_DISCOUNT_ADDED] == 551.80
    assert row[COL_TL_DISCOUNT_RETAINED] == 0.0
    assert row[COL_TL_DISCOUNT_RULE] == 'Скидка добавлена к налоговой базе'
    assert row[COL_TL_TAX_BASE] == 89000.0
    audit = report['discount_audit']
    assert audit['stays_with_discount'] == 1
    assert audit['discounts_without_night_attribution'] == 0
    assert audit['discount_base_added'] == 551.80
    assert audit['discount_exception_retained'] == 0.0
    assert audit['daily_rates_matched'] == 1

    import openpyxl

    path = str(tmp_path / 'inspection.xlsx')
    write_api_inspection_workbook(
        rows, report, path, details=[booking],
        details_source='Свежий ответ TravelLine API')
    workbook = openpyxl.load_workbook(path, data_only=True)
    data = workbook['Данные']
    data_headers = [cell.value for cell in data[1]]
    assert data_headers == TL_DATA_COLUMNS
    assert COL_TL_DISCOUNT not in data_headers
    assert COL_TOTAL not in data_headers
    assert COL_ROOM not in data_headers and COL_CORPUS not in data_headers
    assert all(field not in data_headers for field in TL_DIAGNOSTIC_FIELDS)
    guest_count_col = data_headers.index(COL_TL_GUEST_COUNT) + 1
    assert data.cell(2, guest_count_col).value == 1
    for column, expected in {
        COL_TL_DISCOUNT_CAMPAIGN: 'Скидка первая ночь',
        COL_TL_DISCOUNT_ADDED: 551.80,
        COL_TL_DISCOUNT_RETAINED: 0.0,
        COL_TL_TAX_BASE: 89000.0,
    }.items():
        index = data_headers.index(column) + 1
        assert data.cell(2, index).value == expected
    summary = workbook['Сводка']
    summary_values = {summary.cell(row, 1).value: summary.cell(row, 2).value
                      for row in range(1, summary.max_row + 1)}
    assert summary_values['Источник полного ответа API'] == (
        'Свежий ответ TravelLine API')
    assert summary_values['Брони в полном ответе выбранного периода'] == 1
    assert summary_values[
        'Количество гостей в строках выбранного периода'] == 1
    discount_row = next(row for row in range(1, summary.max_row + 1)
                        if summary.cell(row, 1).value == (
                            'Сумма скидок с известной привязкой к периоду, ₽'))
    assert summary_values[
        'Сумма скидок с известной привязкой к периоду, ₽'] == 551.80
    assert summary.cell(discount_row, 2).number_format == '#,##0.00'
    assert summary_values['Добавлено к стоимости для налоговой базы, ₽'] == 551.80
    stays = workbook['Проживания API']
    headers = [cell.value for cell in stays[1]]
    discounts_col = headers.index('Скидки API: название/тип/процент/сумма') + 1
    assert 'Скидка первая ночь' in stays.cell(2, discounts_col).value
    raw_stay = stays['K2'].value
    assert 'Иван' not in raw_stay and 'Петров' not in raw_stay
    assert '<скрыто>' in raw_stay


def test_imported_discount_reaches_tax_base_without_agent_commission(tmp_path):
    import openpyxl
    import core
    from openpyxl.utils import get_column_letter

    stay = _stay(arr='2026-08-22T14:00', dep='2026-08-27T12:00',
                 room=88448.20)
    stay['total'] = {
        'priceBeforeTax': 88448.20, 'priceAfterTax': 88448.20,
        'discounts': [{'amount': 551.80, 'percent': 3.1,
                       'discountType': 'Percentage',
                       'name': 'Скидка первая ночь'}],
    }
    rows, _ = bookings_to_rows(
        [_book(stays=[stay], total=88448.20)], QS, QE)
    output_path = str(tmp_path / 'report.xlsx')

    core.process_tchaikovsky(
        None, None, output_path, TL_DATA_MAP,
        extra_data=TL_EXTRA,
        source_map={'TravelLine YAX': (18, 'Яндекс.Путешествия')},
        tax={'include_extras_in_tax': False}, data_rows=rows)
    report = openpyxl.load_workbook(output_path, data_only=False)['1&2']
    headers = [cell.value for cell in report[1]]
    tax_base_col = get_column_letter(headers.index(COL_TL_TAX_BASE) + 1)
    assert COL_TOTAL not in headers
    assert COL_TL_DISCOUNT not in headers
    assert report['D2'].value == 88448.20
    assert report['E2'].value == 18
    assert report['G2'].value == '=ROUND(D2/(100-E2)*100,2)'
    assert report['I2'].value == (
        f'=ROUND(IF(ISNUMBER({tax_base_col}2),{tax_base_col}2,G2),2)')
    assert report[f'{tax_base_col}2'].value == 89000.0
    guest_count_col = headers.index(COL_TL_GUEST_COUNT) + 1
    guest_count_letter = get_column_letter(guest_count_col)
    assert report.cell(2, guest_count_col).value == 1
    assert report.cell(3, guest_count_col).value == (
        f'=SUM({guest_count_letter}2:{guest_count_letter}2)')


def test_campaign_exception_keeps_discount_in_tax_base():
    stay = _stay(arr='2026-08-22T14:00', dep='2026-08-27T12:00',
                 room=88448.20)
    stay['dailyRates'] = [
        {'date': '2026-08-22', 'priceBeforeTax': 17248.20},
        {'date': '2026-08-23', 'priceBeforeTax': 17800.00},
        {'date': '2026-08-24', 'priceBeforeTax': 17800.00},
        {'date': '2026-08-25', 'priceBeforeTax': 17800.00},
        {'date': '2026-08-26', 'priceBeforeTax': 17800.00},
    ]
    stay['total'] = {
        'priceBeforeTax': 88448.20, 'priceAfterTax': 88448.20,
        'discounts': [{
            'amount': 551.80, 'percent': 3.1,
            'discountType': 'Percentage', 'name': 'Скидка первая ночь',
        }],
    }
    rows, report = bookings_to_rows(
        [_book(stays=[stay], total=88448.20)], QS, QE,
        campaigns_with_discount=['скидка первая ночь'])

    row = rows[0]
    assert row['Стоимость'] == 88448.20
    assert row['Итог брони'] == 88448.20
    assert row[COL_TL_DISCOUNT_ADDED] == 0.0
    assert row[COL_TL_DISCOUNT_RETAINED] == 551.80
    assert row[COL_TL_TAX_BASE] == 88448.20
    assert row[COL_TL_DISCOUNT_RULE] == (
        'Кампания-исключение: скидка сохранена в налоговой базе')
    assert report['discount_audit']['discount_base_added'] == 0.0
    assert report['discount_audit']['discount_exception_retained'] == 551.80
    assert report['discount_audit']['discount_exception_stays'] == 1


def test_discount_dates_are_not_inferred_from_aggregate_totals():
    stay = _stay(arr='2026-07-10T14:00', dep='2026-07-13T12:00', room=180.0)
    stay['dailyRates'] = [
        {'date': '2026-07-10', 'priceBeforeTax': 90.0},
        {'date': '2026-07-11', 'priceBeforeTax': 45.0},
        {'date': '2026-07-12', 'priceBeforeTax': 45.0},
    ]
    stay['total'] = {
        'priceBeforeTax': 180.0, 'priceAfterTax': 180.0,
        'discounts': [{
            'amount': 10.0, 'percent': 10.0,
            'discountType': 'Percentage',
        }],
    }
    rows, report = bookings_to_rows([_book(stays=[stay], total=180.0)], QS, QE)

    row = rows[0]
    assert row[COL_TL_DISCOUNT] == 10.0
    assert row[COL_TL_DISCOUNT_DATES] == 'Не распределена по датам'
    assert report['discount_audit']['discounts_without_night_attribution'] == 0


def test_daily_rate_reconciliation_accounts_for_included_services():
    stay = _stay(arr='2026-07-10T14:00', dep='2026-07-12T12:00',
                 room=250.0, services=({'name': 'Завтрак', 'amount': 50.0},))
    stay['dailyRates'] = [
        {'date': '2026-07-10', 'priceBeforeTax': 100.0},
        {'date': '2026-07-11', 'priceBeforeTax': 100.0},
    ]
    stay['total'] = {'priceBeforeTax': 250.0, 'priceAfterTax': 250.0}
    rows, report = bookings_to_rows([_book(stays=[stay], total=250.0)], QS, QE)

    assert rows[0][COL_TL_DAILY_SUM] == 200.0
    assert rows[0][COL_TL_DAILY_CHECK] == 'Сошлось с услугами'
    assert report['discount_audit']['daily_rates_matched'] == 1
    assert report['discount_audit']['daily_rates_mismatched'] == 0


def test_daily_rates_are_not_compared_to_after_tax_when_before_tax_exists():
    stay = _stay(arr='2026-07-10T14:00', dep='2026-07-12T12:00', room=200.0)
    stay['dailyRates'] = [
        {'date': '2026-07-10', 'priceBeforeTax': 100.0},
        {'date': '2026-07-11', 'priceBeforeTax': 100.0},
    ]
    stay['total'] = {'priceBeforeTax': 220.0, 'priceAfterTax': 200.0}
    rows, report = bookings_to_rows([_book(stays=[stay], total=200.0)], QS, QE)

    assert rows[0][COL_TL_DAILY_CHECK] == 'Расхождение -20.00 ₽'
    assert report['discount_audit']['daily_rates_mismatched'] == 1


def test_mode_a_with_paid_services():
    b = _book(stays=[_stay(services=(1500.0,))], total=11500.0)
    rows, rep = bookings_to_rows([b], QS, QE)
    assert rep['votes']['A'] == 1 and not rep['mismatch']
    assert rows[0]['Стоимость'] == 10000.0
    assert rows[0]['Допуслуги'] == 1500.0


def test_service_names_are_exported_with_amounts():
    stay = _stay(services=({'name': 'Завтрак', 'amount': 1500.0},))
    stay['extraStayCharges'] = {
        'earlyArrival': {'total': {'priceAfterTax': 100.0}},
        'lateDeparture': None,
    }
    b = _book(stays=[stay],
              book_services=({'name': 'Парковка', 'amount': 900.0},),
              total=12500.0)
    rows, _ = bookings_to_rows([b], QS, QE)
    row = rows[0]
    assert row['Допуслуги'] == 2500.0
    names = row['Наименование допуслуг']
    assert 'Завтрак — 1 500,00 ₽' in names
    assert 'Парковка — 900,00 ₽' in names
    assert 'Ранний заезд — 100,00 ₽' in names
    assert row['Сумма продления номера'] == 0


def test_room_extension_amount_is_separated_from_other_extras():
    stay = _stay(services=(
        {'name': 'Продление номера', 'amount': 1200.0},
        {'name': 'Завтрак', 'amount': 800.0},
    ))
    b = _book(stays=[stay], total=12000.0)
    rows, _ = bookings_to_rows([b], QS, QE)
    assert rows[0]['Допуслуги'] == 2000.0
    assert rows[0]['Наименование допуслуг'] == (
        'Продление номера — 1 200,00 ₽; Завтрак — 800,00 ₽')
    assert rows[0]['Сумма продления номера'] == 1200.0


def test_mode_b_extras_inside():
    b = _book(stays=[_stay(room=11500.0, services=(1500.0,))], total=11500.0)
    rows, rep = bookings_to_rows([b], QS, QE)
    assert rep['votes']['B'] == 1
    assert rows[0]['Стоимость'] == 10000.0  # 11500 − 1500
    assert rows[0]['Допуслуги'] == 1500.0


def test_mismatch_flagged_base_kept():
    b = _book(stays=[_stay(services=(1500.0,))], total=99999.0)
    rows, rep = bookings_to_rows([b], QS, QE)
    assert rep['votes']['?'] == 1
    assert len(rep['mismatch']) == 1
    assert rep['mismatch'][0]['number'] == '20260701-8186-1'
    assert rows[0]['Стоимость'] == 10000.0  # база как есть + флаг


def test_inclusive_zero_neutral():
    b = _book(stays=[_stay(services=(0.0,))], total=10000.0)
    rows, rep = bookings_to_rows([b], QS, QE)
    assert rep['votes'] == {'A': 0, 'B': 0, '?': 0}  # неинформативна
    assert rows[0]['Стоимость'] == 10000.0


def test_cancelled_skipped_and_quarter_filter():
    cancelled = _book(number='c', status='Cancelled')
    out_q = _book(number='o', stays=[_stay(arr='2026-10-05T14:00',
                                           dep='2026-10-07T12:00')])
    rows, rep = bookings_to_rows([cancelled, out_q, _book()], QS, QE)
    assert rep['cancelled'] == 1 and rep['in_quarter'] == 1
    assert [r['№ брони'] for r in rows] == ['20260701-8186-1']


def test_group_booking_two_rows():
    b = _book(stays=[_stay(guests=(('А', 'А'),)),
                     _stay(room=8000.0, guests=(('Б', 'Б'),))],
              total=18000.0)
    rows, rep = bookings_to_rows([b], QS, QE)
    assert len(rows) == 2 and rep['rows'] == 2
    assert [r['Гость'] for r in rows] == ['А А', 'Б Б']


def test_group_booking_three_rooms_uses_each_room_stay_for_tax(tmp_path):
    room_values = [(23, 60876.0), (26, 61176.0), (36, 60876.0)]
    stays = []
    for room_number, amount in room_values:
        stay = _stay(
            arr='2026-08-22T14:00', dep='2026-08-28T12:00', room=amount,
            guests=(('Один', 'Гость'),))
        stay.update({'roomId': f'room-{room_number}',
                     'pmsRoomStayId': f'stay-{room_number}'})
        stay['total']['discounts'] = [{
            'amount': 15219.0, 'percent': 20.0,
            'discountType': 'Percentage', 'name': 'Group campaign',
        }]
        stays.append(stay)
    inventory = {'accommodationInventory': {'buildings': [{
        'id': 'building-1', 'name': 'Корпус 1', 'floors': [{
            'id': 'floor-1', 'rooms': [
                {'id': f'room-{number}', 'displayName': str(number)}
                for number, _ in room_values
            ],
        }],
    }]}}
    group_total = sum(amount for _, amount in room_values)
    rows, report = bookings_to_rows(
        [_book(number='group-3-rooms', stays=stays, total=group_total)],
        QS, QE, accommodation_inventory=inventory)

    assert len(rows) == 3 and report['rows'] == 3
    assert [row[COL_ROOM] for row in rows] == [23, 26, 36]
    assert [row['Стоимость'] for row in rows] == [60876.0, 61176.0, 60876.0]
    assert [row[COL_TL_PERIOD_PRICE] for row in rows] == [
        60876.0, 61176.0, 60876.0]
    assert [row[COL_TL_TAX_BASE] for row in rows] == [76095.0, 76395.0, 76095.0]
    assert [row[COL_TOTAL] for row in rows] == [group_total] * 3
    assert [row['Ночей'] for row in rows] == [6, 6, 6]

    import core
    import openpyxl
    from openpyxl.utils import get_column_letter
    output_path = str(tmp_path / 'group-report.xlsx')
    core.process_tchaikovsky(
        None, None, output_path, TL_DATA_MAP, extra_data=TL_EXTRA,
        source_map={'TravelLine YAX': (0, '')}, data_rows=rows)
    report_sheet = openpyxl.load_workbook(output_path, data_only=False)['1&2']
    assert report_sheet.max_row == 5  # заголовок, три проживания и итого
    headers = [cell.value for cell in report_sheet[1]]
    tax_base_col = get_column_letter(headers.index(COL_TL_TAX_BASE) + 1)
    assert [report_sheet.cell(row, 4).value for row in (2, 3, 4)] == [
        60876.0, 61176.0, 60876.0]
    assert [report_sheet.cell(row, 19).value for row in (2, 3, 4)] == [
        None, None, None]
    assert all('Итог брони' != header for header in headers)
    assert [report_sheet[f'{tax_base_col}{row}'].value
            for row in (2, 3, 4)] == [76095.0, 76395.0, 76095.0]
    assert all('IF(ISNUMBER(' in report_sheet.cell(row, 9).value
               for row in (2, 3, 4))


def test_inclusive_period_bounds_include_selected_end_date():
    assert inclusive_period_bounds('2026-09-15', '2026-09-30') == (
        '2026-09-15', '2026-10-01')
    try:
        inclusive_period_bounds('2026-10-01', '2026-09-30')
    except ValueError as exc:
        assert 'раньше даты начала' in str(exc)
    else:
        raise AssertionError('reversed period must fail')


def test_cross_period_stay_is_allocated_by_exact_nightly_rates():
    from datetime import date, timedelta

    stay = _stay(arr='2026-05-15T14:00', dep='2026-06-19T12:00',
                 room=3500.0)
    arrival = date(2026, 5, 15)
    stay['dailyRates'] = [
        {'date': (arrival + timedelta(days=offset)).isoformat(),
         'priceAfterTax': 100.0, 'priceBeforeTax': 100.0}
        for offset in range(35)
    ]
    stay['total'] = {'priceAfterTax': 3500.0, 'priceBeforeTax': 3500.0}
    rows, report = bookings_to_rows(
        [_book(number='cross-period', stays=[stay], total=3500.0)],
        '2026-06-01', '2026-07-01')

    assert len(rows) == 1
    row = rows[0]
    assert row['Ночей'] == 18  # ночи 1–18 июня; checkout 19-го не считается
    assert row['Заезд'].isoformat() == '2026-05-15T14:00:00'
    assert row['Стоимость'] == 3500.0  # API amount kept for commission
    assert row['Итог брони'] == 3500.0
    assert row[COL_TL_PERIOD_PRICE] == 1800.0
    assert row[COL_TL_TAX_BASE] == 1800.0
    assert 'распределено по dailyRates' in row[COL_TL_PERIOD_STATUS]
    assert report['period_allocation']['allocated_partial_stays'] == 1
    assert not report['period_warnings']


def test_cross_period_stay_without_complete_daily_rates_is_skipped_with_warning():
    stay = _stay(arr='2026-05-15T14:00', dep='2026-06-19T12:00',
                 room=3500.0)
    stay['dailyRates'] = [{'date': '2026-05-15', 'priceBeforeTax': 100.0}]
    rows, report = bookings_to_rows(
        [_book(number='missing-rates', stays=[stay], total=3500.0)],
        '2026-06-01', '2026-07-01')

    assert rows == []
    assert report['period_allocation']['skipped_partial_stays'] == 1
    assert report['period_warnings'][0]['number'] == 'missing-rates'
    assert 'dailyRates' in report['period_warnings'][0]['reason']


def test_partial_period_does_not_infer_discount_nights_from_aggregate():
    stay = _stay(arr='2026-05-15T14:00', dep='2026-05-18T12:00', room=290.0)
    stay['dailyRates'] = [
        {'date': '2026-05-15', 'priceAfterTax': 90.0,
         'priceBeforeTax': 90.0},
        {'date': '2026-05-16', 'priceAfterTax': 100.0,
         'priceBeforeTax': 100.0},
        {'date': '2026-05-17', 'priceAfterTax': 100.0,
         'priceBeforeTax': 100.0},
    ]
    stay['total'] = {
        'priceAfterTax': 290.0, 'priceBeforeTax': 290.0,
        'discounts': [{'amount': 10.0, 'percent': 10.0,
                       'discountType': 'Percentage', 'name': 'First-night deal'}],
    }
    rows, report = bookings_to_rows(
        [_book(number='dated-discount', stays=[stay], total=290.0)],
        '2026-05-15', '2026-05-16')

    assert len(rows) == 1
    assert rows[0][COL_TL_PERIOD_PRICE] == 90.0
    assert rows[0][COL_TL_DISCOUNT_DATES] == 'Не распределена по датам'
    assert rows[0][COL_TL_DISCOUNT_ADDED] == 0.0
    assert rows[0][COL_TL_TAX_BASE] == 90.0
    assert 'скидка без даты не восстановлена' in rows[0][COL_TL_PERIOD_STATUS]
    assert report['discount_audit']['discounts_without_night_attribution'] == 1
    assert any(warning['type'] == 'скидка'
               for warning in report['period_warnings'])


def test_partial_period_keeps_discounted_daily_rate_when_discount_date_unknown():
    stay = _stay(arr='2026-05-15T14:00', dep='2026-05-18T12:00', room=290.0)
    stay['dailyRates'] = [
        {'date': '2026-05-15', 'priceAfterTax': 90.0,
         'priceBeforeTax': 90.0},
        {'date': '2026-05-16', 'priceAfterTax': 100.0,
         'priceBeforeTax': 100.0},
        {'date': '2026-05-17', 'priceAfterTax': 100.0,
         'priceBeforeTax': 100.0},
    ]
    stay['total'] = {
        'priceAfterTax': 290.0, 'priceBeforeTax': 290.0,
        'discounts': [{'amount': 10.0, 'discountType': 'Fixed',
                       'name': 'Unattributed deal'}],
    }
    rows, report = bookings_to_rows(
        [_book(number='unknown-discount-date', stays=[stay], total=290.0)],
        '2026-05-15', '2026-05-16')

    assert len(rows) == 1
    assert rows[0][COL_TL_TAX_BASE] == 90.0
    assert rows[0][COL_TL_DISCOUNT_ADDED] == 0.0
    assert 'не восстановлена' in rows[0][COL_TL_PERIOD_STATUS]
    assert any(warning['type'] == 'скидка'
               for warning in report['period_warnings'])


def test_partial_period_includes_only_dated_extra_services():
    stay = _stay(arr='2026-05-15T14:00', dep='2026-05-17T12:00',
                 room=2000.0,
                 services=({'name': 'Завтрак', 'amount': 50.0,
                            'serviceDate': '2026-05-15'},
                           {'name': 'Услуга вне периода', 'amount': 60.0,
                            'serviceDate': '2026-05-16'},
                           {'name': 'Без даты', 'amount': 70.0}))
    stay['dailyRates'] = [
        {'date': '2026-05-15', 'priceAfterTax': 1000.0,
         'priceBeforeTax': 1000.0},
        {'date': '2026-05-16', 'priceAfterTax': 1000.0,
         'priceBeforeTax': 1000.0},
    ]
    rows, report = bookings_to_rows(
        [_book(number='dated-service', stays=[stay], total=2180.0)],
        '2026-05-15', '2026-05-16')

    assert len(rows) == 1
    assert rows[0]['Допуслуги'] == 50.0
    assert rows[0]['Сумма продления номера'] == 0.0
    assert 'Завтрак — 50,00 ₽' in rows[0]['Наименование допуслуг']
    assert rows[0][COL_TL_TAX_BASE] == 1000.0
    assert 'допуслуги без даты исключены' in rows[0][COL_TL_PERIOD_STATUS]
    assert report['period_allocation']['undated_services'] == 1


def test_channels():
    assert channel_label({'type': 'BookingEngine', 'code': 'PropertySite'}) \
        == 'TravelLine сайт'
    assert channel_label({'type': 'PMS', 'code': None}) == 'TravelLine ресепшен'
    assert channel_label({'type': 'Channel', 'code': 'OTK'}) == 'TravelLine OTK'
    assert channel_label({}) == 'TravelLine ?'


def test_accommodation_inventory_maps_room_display_names_to_buildings():
    inventory = {'accommodationInventory': {'buildings': [
        {'id': 'building-1', 'name': 'Корпус № 1', 'floors': [
            {'id': 'floor-1', 'name': '1 этаж', 'rooms': [
                {'id': 'room-111', 'displayName': '111',
                 'roomTypeId': 'type-1', 'floorId': 'floor-1'},
            ]},
        ]},
        {'id': 'building-2', 'name': 'Main building', 'floors': [
            {'id': 'floor-2', 'name': '2 этаж', 'rooms': [
                {'id': 'room-205', 'displayName': '205',
                 'roomTypeId': 'type-2', 'floorId': 'floor-2'},
                {'id': 'room-001', 'displayName': '001',
                 'roomTypeId': 'type-2', 'floorId': 'floor-2'},
                {'roomId': {'id': ' room-A12 '}, 'name': 'A-12'},
            ]},
        ]},
    ]}}

    mapped = accommodation_room_map(inventory)
    assert mapped['room-111'] == {
        'room': 111, 'corpus': 1, 'building_name': 'Корпус № 1'}
    # Arbitrary building names have no number: use their stable API position.
    assert mapped['room-205'] == {
        'room': 205, 'corpus': 2, 'building_name': 'Main building'}
    assert mapped['room-001']['room'] == '001'
    assert mapped['room-a12'] == {
        'room': 'A-12', 'corpus': 2, 'building_name': 'Main building'}
    assert 'room-111' not in accommodation_room_map({'buildings': []})


def test_flat_property_room_list_maps_api_room_and_display_name_fallback():
    from tl_client import bookings_to_rows

    inventory = {'rooms': [
        {'id': 'room-72', 'displayName': '72', 'floorId': 'floor-a'},
        {'id': 'room-A12', 'displayName': 'A-12', 'floorId': 'floor-b'},
    ]}
    mapped = accommodation_room_map(inventory)
    assert mapped['room-72'] == {
        'room': 72, 'corpus': None, 'building_name': ''}
    assert mapped['room-a12']['room'] == 'A-12'

    # Some TravelLine responses carry the actual room object in `room` while
    # `roomId` is a nonphysical identifier; try both exact API references.
    stay = _stay(guests=(('Иван', 'Петров'),))
    stay.update({'roomId': 'room-type-72',
                 'room': {'id': 'room-72', 'displayName': '72'}})
    rows, report = bookings_to_rows(
        [_book(stays=[stay])], QS, QE, accommodation_inventory=inventory)
    assert rows[0]['№ комнаты'] == 72
    assert report['room_assignments']['assigned'] == 1
    assert report['room_assignments']['assigned_by_room_id'] == 1

    upper_id_stay = _stay()
    upper_id_stay.update({'roomId': 'ROOM-A12'})
    rows, _ = bookings_to_rows(
        [_book(stays=[upper_id_stay])], QS, QE,
        accommodation_inventory=inventory)
    assert rows[0]['№ комнаты'] == 'A-12'

    # If only a unique display name is present, use it but never guess when
    # duplicate room labels exist in different buildings.
    label_stay = _stay(guests=(('Иван', 'Петров'),))
    label_stay.update({'roomId': 'not-an-inventory-id', 'room': 'A-12'})
    rows, report = bookings_to_rows(
        [_book(stays=[label_stay])], QS, QE, accommodation_inventory=inventory)
    assert rows[0]['№ комнаты'] == 'A-12'
    assert report['room_assignments']['assigned_by_display_name'] == 1

    duplicate_labels = {'buildings': [
        {'name': 'Корпус 1', 'rooms': [
            {'id': 'room-a', 'displayName': '101'},
        ]},
        {'name': 'Корпус 2', 'rooms': [
            {'id': 'room-b', 'displayName': '101'},
        ]},
    ]}
    ambiguous_stay = _stay()
    ambiguous_stay.update({'roomId': 'unknown', 'room': '101'})
    rows, report = bookings_to_rows(
        [_book(stays=[ambiguous_stay])], QS, QE,
        accommodation_inventory=duplicate_labels)
    assert rows[0]['№ комнаты'] is None
    assert report['room_assignments']['assigned'] == 0


def test_bookings_rows_keep_real_room_assignment_and_leave_missing_blank():
    assigned = _stay(guests=(('Иван', 'Петров'),))
    assigned.update({'roomId': 'room-72', 'pmsRoomStayId': 'stay-assigned'})
    unassigned = _stay(guests=(('Иван', 'Петров'),))
    unassigned.update({'roomId': None, 'pmsRoomStayId': 'stay-unassigned'})
    unknown = _stay(guests=(('Петр', 'Сидоров'),))
    unknown.update({'roomId': 'not-in-inventory', 'pmsRoomStayId': 'stay-unknown'})
    details = [_book(stays=[assigned, unassigned, unknown], total=30000.0)]
    inventory = {'accommodationInventory': {'buildings': [{
        'name': 'Корпус 1', 'floors': [{'rooms': [
            {'id': ' room-72 ', 'displayName': '', 'roomNumber': '72'},
        ]}],
    }]}}

    rows, report = bookings_to_rows(details, QS, QE, inventory)

    assert [row['№ комнаты'] for row in rows] == [72, None, None]
    assert [row['Корпус'] for row in rows] == [1, None, None]
    assert report['room_assignments']['inventory_rooms'] == 1
    assert report['room_assignments']['assigned'] == 1
    assert report['room_assignments']['unassigned'] == 2
    assert report['room_assignments']['room_id_present'] == 2
    assert report['room_assignments']['room_id_missing'] == 1
    assert report['room_assignments']['room_id_not_in_inventory'] == 1


def test_room_diagnostic_workbook_shows_api_ids_and_match_reasons(tmp_path):
    import openpyxl

    assigned = _stay()
    assigned.update({'roomId': 'room-72', 'pmsRoomStayId': 'stay-assigned'})
    missing = _stay()
    missing.update({'roomId': None, 'pmsRoomStayId': 'stay-missing'})
    unknown = _stay()
    unknown.update({'roomId': 'room-new', 'pmsRoomStayId': 'stay-unknown'})
    details = [_book(stays=[assigned, missing, unknown], total=30000.0)]
    inventory = {'accommodationInventory': {'buildings': [{
        'id': 'building-1', 'name': 'Корпус 1', 'floors': [{
            'id': 'floor-1', 'name': '1 этаж', 'rooms': [
                {'id': 'room-72', 'displayName': '72'},
            ],
        }],
    }]}}
    rows, report = bookings_to_rows(details, QS, QE, inventory)
    stats = report['room_assignments']
    assert stats['room_id_present'] == 2
    assert stats['room_id_missing'] == 1
    assert stats['room_id_not_in_inventory'] == 1
    assert stats['unknown_room_id_samples'] == ['room-new']

    path = str(tmp_path / 'inspection.xlsx')
    write_api_inspection_workbook(
        rows, report, path, details=details,
        accommodation_inventory=inventory)
    wb = openpyxl.load_workbook(path, data_only=True)
    stays = wb['Проживания API']
    headers = [cell.value for cell in stays[1]]
    status_col = headers.index('Результат сопоставления') + 1
    room_id_col = headers.index('roomId') + 1
    values = list(stays.iter_rows(min_row=2, values_only=True))
    assert [row[status_col - 1] for row in values] == [
        'Сопоставлено по ID', 'roomId/room отсутствует',
        'ID не найден в инвентаре']
    assert values[2][room_id_col - 1] == 'room-new'
    assert wb['Номерной фонд API']['F2'].value == 'room-72'
    data_headers = [cell.value for cell in wb['Данные'][1]]
    assert COL_ROOM not in data_headers and COL_CORPUS not in data_headers


def test_api_report_uses_manual_rooms_not_api_inventory(tmp_path):
    import openpyxl
    import core
    from datetime import datetime

    first = _stay(guests=(('Иван', 'Петров'),))
    first.update({'roomId': 'room-72', 'pmsRoomStayId': 'stay-1'})
    second = _stay(guests=(('Ольга', 'Сидорова'),))
    second.update({'roomId': 'room-15', 'pmsRoomStayId': 'stay-2'})
    no_room = _stay(guests=(('Павел', 'Соколов'),))
    no_room.update({'roomId': None, 'pmsRoomStayId': 'stay-3'})
    details = [
        _book(number='assigned-1', stays=[first]),
        _book(number='assigned-2', stays=[second]),
        _book(number='unassigned', stays=[no_room]),
    ]
    inventory = {'accommodationInventory': {'buildings': [
        {'name': 'Корпус 1', 'floors': [{'rooms': [
            {'id': 'room-72', 'displayName': '72'},
        ]}]},
        {'name': 'Корпус 2', 'floors': [{'rooms': [
            {'id': 'room-15', 'displayName': '15'},
        ]}]},
    ]}}
    rows, _ = bookings_to_rows(details, QS, QE, inventory)
    assert [row[COL_ROOM] for row in rows] == [72, 15, None]

    rooms_path = str(tmp_path / 'manual_rooms.xlsx')
    output_path = str(tmp_path / 'report.xlsx')
    manual_rooms = openpyxl.Workbook()
    sheet = manual_rooms.active
    sheet.append(['№ брони', 'ФИО', 'Заезд', 'Выезд', '№ комнаты', 'Корпус'])
    sheet.append(['assigned-1', 'Иван Петров', datetime(2026, 7, 10, 14),
                  datetime(2026, 7, 12, 12), 91, 1])
    sheet.append(['assigned-2', 'Ольга Сидорова', datetime(2026, 7, 10, 14),
                  datetime(2026, 7, 12, 12), 82, 2])
    manual_rooms.save(rooms_path)
    room_mapping = {
        'fio': 'ФИО', 'room': '№ комнаты', 'corpus': 'Корпус',
        'bron': '№ брони', 'checkin': 'Заезд', 'checkout': 'Выезд',
    }

    summary, _ = core.process_tchaikovsky(
        None, rooms_path, output_path, TL_DATA_MAP, room_mapping,
        extra_data=TL_EXTRA, source_map={'TravelLine YAX': (0, '')},
        data_rows=rows)
    wb = openpyxl.load_workbook(output_path, data_only=True)
    report = wb['1&2']
    room_by_booking = {
        report.cell(row, 1).value: report.cell(row, 19).value
        for row in range(2, report.max_row)
    }
    corpus_by_booking = {
        report.cell(row, 1).value: report.cell(row, 20).value
        for row in range(2, report.max_row)
    }
    assert room_by_booking == {'assigned-1': 91, 'assigned-2': 82,
                               'unassigned': None}
    assert corpus_by_booking == {'assigned-1': 1, 'assigned-2': 2,
                                 'unassigned': None}
    assert summary['Отсутствует № комнаты (КРАСНЫЙ)'] == 1



def test_dona_api_rows_use_manual_room_file_and_curated_discount_fields(tmp_path):
    import openpyxl
    import core
    from datetime import datetime
    from openpyxl.utils import get_column_letter

    stay = _stay(arr='2026-08-22T14:00', dep='2026-08-27T12:00',
                 room=88448.20)
    stay['dailyRates'] = [
        {'date': '2026-08-22', 'priceBeforeTax': 17248.20},
        {'date': '2026-08-23', 'priceBeforeTax': 17800.00},
        {'date': '2026-08-24', 'priceBeforeTax': 17800.00},
        {'date': '2026-08-25', 'priceBeforeTax': 17800.00},
        {'date': '2026-08-26', 'priceBeforeTax': 17800.00},
    ]
    stay['total'] = {
        'priceBeforeTax': 88448.20,
        'priceAfterTax': 88448.20,
        'discounts': [{'amount': 551.80, 'percent': 3.1,
                       'discountType': 'Percentage',
                       'name': 'Скидка первая ночь'}],
    }
    booking = _book(number='dona-api-91', stays=[stay], total=88448.20)
    rows, _ = bookings_to_rows([booking], QS, QE)
    room_path = str(tmp_path / 'dona_manual_rooms.xlsx')
    output_path = str(tmp_path / 'dona_api_report.xlsx')

    room_file = openpyxl.Workbook()
    sheet = room_file.active
    sheet.append(['№ брони', 'ФИО', 'Заезд', 'Выезд', '№ комнаты', 'Корпус'])
    sheet.append(['dona-api-91', 'Иван Петров', datetime(2026, 8, 22, 14),
                  datetime(2026, 8, 27, 12), 88, 2])
    room_file.save(room_path)

    summary, _ = core.process_dona(
        None, output_path, TL_DATA_MAP, extra_data=TL_EXTRA,
        source_map={'TravelLine YAX': (18, 'Яндекс.Путешествия')},
        tax={'include_extras_in_tax': False}, data_rows=rows,
        rooms_path=room_path,
        map_rooms={'fio': 'ФИО', 'room': '№ комнаты', 'corpus': 'Корпус',
                   'bron': '№ брони', 'checkin': 'Заезд', 'checkout': 'Выезд'})

    report = openpyxl.load_workbook(output_path, data_only=False)['Дона']
    headers = [cell.value for cell in report[1]]
    tax_base_col = get_column_letter(headers.index(COL_TL_TAX_BASE) + 1)
    assert report['T2'].value == 88 and report['U2'].value == 2
    assert report['D2'].value == 88448.20
    assert report['E2'].value == 18
    assert report['I2'].value == (
        f'=ROUND(IF(ISNUMBER({tax_base_col}2),{tax_base_col}2,G2),2)')
    assert report[f'{tax_base_col}2'].value == 89000.0
    guest_count_col = headers.index(COL_TL_GUEST_COUNT) + 1
    guest_count_letter = get_column_letter(guest_count_col)
    assert report.cell(2, guest_count_col).value == 1
    assert report.cell(3, guest_count_col).value == (
        f'=SUM({guest_count_letter}2:{guest_count_letter}2)')
    assert COL_TOTAL not in headers and COL_TL_DISCOUNT not in headers
    assert COL_TL_DISCOUNT_CAMPAIGN in headers
    assert COL_TL_DISCOUNT_ADDED in headers
    assert COL_TL_DISCOUNT_RETAINED in headers
    assert COL_TL_DISCOUNT_RULE in headers
    assert COL_TL_PERIOD_PRICE in headers
    assert COL_TL_PERIOD_STATUS in headers
    assert summary['Отсутствует № комнаты (КРАСНЫЙ)'] == 0


def test_manual_room_file_matches_same_booking_by_exact_stay_dates(tmp_path):
    from datetime import datetime
    import openpyxl
    import core

    guest = (('Иван', 'Петров'),)
    first = _stay(arr='2026-07-10T14:00', dep='2026-07-12T12:00',
                  guests=guest)
    first.update({'roomId': None, 'pmsRoomStayId': 'stay-1'})
    second = _stay(arr='2026-07-12T14:00', dep='2026-07-14T12:00',
                   guests=guest)
    second.update({'roomId': None, 'pmsRoomStayId': 'stay-2'})
    rows, _ = bookings_to_rows(
        [_book(number='group-1', stays=[first, second], total=20000)],
        QS, QE)
    data_path = str(tmp_path / 'TL_tch_2026III_data.xlsx')
    rooms_path = str(tmp_path / 'rooms.xlsx')
    output_path = str(tmp_path / 'report.xlsx')
    write_data_workbook(rows, data_path)

    room_file = openpyxl.Workbook()
    sheet = room_file.active
    sheet.append(['ФИО', '№ комнаты', 'Корпус', '№ брони', 'Заезд', 'Выезд'])
    sheet.append(['Иван Петров', 72, 1, 'group-1',
                  datetime(2026, 7, 10, 14), datetime(2026, 7, 12, 12)])
    sheet.append(['Иван Петров', 15, 2, 'group-1',
                  datetime(2026, 7, 12, 14), datetime(2026, 7, 14, 12)])
    room_file.save(rooms_path)

    core.process_tchaikovsky(
        data_path, rooms_path, output_path, TL_DATA_MAP,
        {'fio': 'ФИО', 'room': '№ комнаты', 'corpus': 'Корпус',
         'bron': '№ брони', 'checkin': 'Заезд', 'checkout': 'Выезд'},
        extra_data=TL_EXTRA, source_map={'TravelLine YAX': (0, '')})
    report = openpyxl.load_workbook(output_path, data_only=True)['1&2']
    assert (report['S2'].value, report['T2'].value) == (72, 1)
    assert (report['S3'].value, report['T3'].value) == (15, 2)


def test_manual_rooms_fill_blank_direct_room_from_exported_data(tmp_path):
    import openpyxl
    import core

    stay = _stay(guests=(('Иван', 'Петров'),))
    stay.update({'roomId': None, 'pmsRoomStayId': 'stay-unassigned'})
    rows, _ = bookings_to_rows([_book(stays=[stay])], QS, QE)
    data_path = str(tmp_path / 'TL_tch_2026III_data.xlsx')
    rooms_path = str(tmp_path / 'manual_rooms.xlsx')
    output_path = str(tmp_path / 'report.xlsx')
    write_data_workbook(rows, data_path)

    manual_rooms = openpyxl.Workbook()
    sheet = manual_rooms.active
    sheet.title = 'Номера'
    sheet.append(['ФИО', '№ комнаты', 'Корпус'])
    sheet.append(['Иван Петров', 72, 1])
    manual_rooms.save(rooms_path)

    summary, _ = core.process_tchaikovsky(
        data_path, rooms_path, output_path, TL_DATA_MAP,
        {'fio': 'ФИО', 'room': '№ комнаты', 'corpus': 'Корпус'},
        extra_data=TL_EXTRA, source_map={'TravelLine YAX': (0, '')})

    report = openpyxl.load_workbook(output_path, data_only=False)['1']
    assert report['S2'].value == 72 and report['T2'].value == 1
    assert summary['Отсутствует № комнаты (КРАСНЫЙ)'] == 0


def test_manual_rooms_prefer_booking_number_when_guest_repeats(tmp_path):
    import openpyxl
    import core

    stay = _stay(guests=(('Иван', 'Петров'),))
    stay.update({'roomId': None, 'pmsRoomStayId': 'stay-unassigned'})
    data = _book(number='book-1', stays=[stay])
    rows, _ = bookings_to_rows([data], QS, QE)
    data_path = str(tmp_path / 'TL_tch_2026III_data.xlsx')
    rooms_path = str(tmp_path / 'manual_rooms.xlsx')
    output_path = str(tmp_path / 'report.xlsx')
    write_data_workbook(rows, data_path)

    manual_rooms = openpyxl.Workbook()
    sheet = manual_rooms.active
    sheet.append(['ФИО', '№ комнаты', 'Корпус', '№ брони'])
    sheet.append(['Иван Петров', 55, 2, 'other-book'])
    sheet.append(['Иван Петров', 72, 1, 'book-1'])
    manual_rooms.save(rooms_path)

    core.process_tchaikovsky(
        data_path, rooms_path, output_path, TL_DATA_MAP,
        {'fio': 'ФИО', 'room': '№ комнаты', 'corpus': 'Корпус',
         'bron': '№ брони'},
        extra_data=TL_EXTRA, source_map={'TravelLine YAX': (0, '')})
    report = openpyxl.load_workbook(output_path, data_only=False)['1']
    assert report['S2'].value == 72 and report['T2'].value == 1


def test_manual_rooms_can_join_by_booking_without_guest_column(tmp_path):
    import openpyxl
    import core

    stay = _stay(guests=(('Иван', 'Петров'),))
    stay.update({'roomId': None, 'pmsRoomStayId': 'stay-unassigned'})
    rows, _ = bookings_to_rows(
        [_book(number='book-91', stays=[stay])], QS, QE)
    data_path = str(tmp_path / 'TL_tch_2026III_data.xlsx')
    rooms_path = str(tmp_path / 'manual_rooms.xlsx')
    output_path = str(tmp_path / 'report.xlsx')
    write_data_workbook(rows, data_path)

    manual_rooms = openpyxl.Workbook()
    sheet = manual_rooms.active
    sheet.append(['№ брони', '№ комнаты', 'Корпус'])
    sheet.append(['book-91', 91, 2])
    manual_rooms.save(rooms_path)

    core.process_tchaikovsky(
        data_path, rooms_path, output_path, TL_DATA_MAP,
        {'fio': None, 'room': '№ комнаты', 'corpus': 'Корпус',
         'bron': '№ брони'},
        extra_data=TL_EXTRA, source_map={'TravelLine YAX': (0, '')})
    report = openpyxl.load_workbook(output_path, data_only=False)['2']
    assert report['S2'].value == 91 and report['T2'].value == 2


def test_manual_multi_room_booking_uses_unique_guest_after_booking_is_ambiguous(tmp_path):
    import openpyxl
    import core

    first = _stay(guests=(('Иван', 'Петров'),))
    first.update({'roomId': None, 'pmsRoomStayId': 'stay-1'})
    second = _stay(guests=(('Ольга', 'Сидорова'),))
    second.update({'roomId': None, 'pmsRoomStayId': 'stay-2'})
    rows, _ = bookings_to_rows(
        [_book(number='group-booking', stays=[first, second])], QS, QE)
    data_path = str(tmp_path / 'TL_tch_2026III_data.xlsx')
    rooms_path = str(tmp_path / 'manual_rooms.xlsx')
    output_path = str(tmp_path / 'report.xlsx')
    write_data_workbook(rows, data_path)

    manual_rooms = openpyxl.Workbook()
    sheet = manual_rooms.active
    sheet.append(['ФИО', '№ комнаты', 'Корпус', '№ брони'])
    sheet.append(['Иван Петров', 31, 1, 'group-booking'])
    sheet.append(['Ольга Сидорова', 82, 2, 'group-booking'])
    manual_rooms.save(rooms_path)

    core.process_tchaikovsky(
        data_path, rooms_path, output_path, TL_DATA_MAP,
        {'fio': 'ФИО', 'room': '№ комнаты', 'corpus': 'Корпус',
         'bron': '№ брони'},
        extra_data=TL_EXTRA, source_map={'TravelLine YAX': (0, '')})
    wb = openpyxl.load_workbook(output_path, data_only=False)
    assert wb['1']['S2'].value == 31
    assert wb['2']['S2'].value == 82


def test_arrivals_report_columns_auto_map_booking_and_stay_dates():
    mapping = guess_mapping(
        ['№ брони', 'ФИО гостей', 'Заезд', 'Выезд', '№ комнаты'],
        TCH_ROOMS_SCHEMA)
    assert mapping['bron'] == '№ брони'
    assert mapping['fio'] == 'ФИО гостей'
    assert mapping['room'] == '№ комнаты'
    assert mapping['checkin'] == 'Заезд'
    assert mapping['checkout'] == 'Выезд'


def test_old_arrivals_mapping_autofills_recognized_matching_columns():
    headers = ['№ брони', 'ФИО гостей', 'Заезд', 'Выезд', '№ комнаты']
    old_mapping = {
        'fio': None, 'room': '№ комнаты', 'corpus': None,
        'bron': None, 'checkin': None, 'checkout': None,
    }
    mapping = mapping_with_guessed_defaults(
        old_mapping, headers, TCH_ROOMS_SCHEMA)
    assert mapping == {
        'fio': 'ФИО гостей', 'room': '№ комнаты', 'corpus': None,
        'bron': '№ брони', 'checkin': 'Заезд', 'checkout': 'Выезд',
    }
    assert mapping_valid(mapping, headers, TCH_ROOMS_SCHEMA)


def test_arrivals_report_disambiguates_same_date_group_rooms_by_guest_tokens(tmp_path):
    import openpyxl
    import core
    from datetime import datetime

    first = _stay(arr='2026-07-10T14:00', dep='2026-07-12T12:00',
                  guests=(('Иван', 'Иванов'),))
    first.update({'roomId': None, 'pmsRoomStayId': 'same-date-1'})
    second = _stay(arr='2026-07-10T14:00', dep='2026-07-12T12:00',
                   guests=(('Мария', 'Сидорова'),))
    second.update({'roomId': None, 'pmsRoomStayId': 'same-date-2'})
    rows, _ = bookings_to_rows(
        [_book(number='group-same-date', stays=[first, second], total=20000)],
        QS, QE)
    data_path = str(tmp_path / 'TL_tch_2026III_data.xlsx')
    rooms_path = str(tmp_path / 'ArrivalsReport.xlsx')
    output_path = str(tmp_path / 'report.xlsx')
    write_data_workbook(rows, data_path)

    arrivals = openpyxl.Workbook()
    sheet = arrivals.active
    sheet.append(['№ брони', 'ФИО гостей', 'Заезд', 'Выезд', '№ комнаты'])
    sheet.append(['group-same-date', 'Иванов Иван Иванович',
                  datetime(2026, 7, 10, 14), datetime(2026, 7, 12, 12), 72])
    sheet.append(['group-same-date', 'Сидорова Мария Петровна',
                  datetime(2026, 7, 10, 14), datetime(2026, 7, 12, 12), 15])
    arrivals.save(rooms_path)

    headers = ['№ брони', 'ФИО гостей', 'Заезд', 'Выезд', '№ комнаты']
    room_mapping = mapping_with_guessed_defaults(
        {'fio': None, 'room': '№ комнаты', 'corpus': None,
         'bron': None, 'checkin': None, 'checkout': None},
        headers, TCH_ROOMS_SCHEMA)
    summary, _ = core.process_tchaikovsky(
        data_path, rooms_path, output_path, TL_DATA_MAP, room_mapping,
        extra_data=TL_EXTRA, source_map={'TravelLine YAX': (0, '')})

    report = openpyxl.load_workbook(output_path, data_only=True)['1&2']
    rooms_by_guest = {
        report.cell(row, 3).value: report.cell(row, 19).value
        for row in range(2, report.max_row)
    }
    assert rooms_by_guest == {'Иван Иванов': 72, 'Мария Сидорова': 15}
    assert summary['Отсутствует № комнаты (КРАСНЫЙ)'] == 0


def test_arrivals_report_keeps_room_blank_when_guest_matches_two_rooms(tmp_path):
    import openpyxl
    import core
    from datetime import datetime

    first = _stay(arr='2026-07-10T14:00', dep='2026-07-12T12:00',
                  guests=(('Иван', 'Петров'),))
    first.update({'roomId': None, 'pmsRoomStayId': 'ambiguous-1'})
    second = _stay(arr='2026-07-10T14:00', dep='2026-07-12T12:00',
                   guests=(('Иван', 'Петров'),))
    second.update({'roomId': None, 'pmsRoomStayId': 'ambiguous-2'})
    rows, _ = bookings_to_rows(
        [_book(number='group-ambiguous-name', stays=[first, second],
               total=20000)], QS, QE)
    data_path = str(tmp_path / 'TL_tch_2026III_data.xlsx')
    rooms_path = str(tmp_path / 'ArrivalsReport.xlsx')
    output_path = str(tmp_path / 'report.xlsx')
    write_data_workbook(rows, data_path)

    arrivals = openpyxl.Workbook()
    sheet = arrivals.active
    sheet.append(['№ брони', 'ФИО гостей', 'Заезд', 'Выезд', '№ комнаты'])
    for room in (31, 82):
        sheet.append(['group-ambiguous-name', 'Иванов Иван Иванович',
                      datetime(2026, 7, 10, 14),
                      datetime(2026, 7, 12, 12), room])
    arrivals.save(rooms_path)

    room_mapping = mapping_with_guessed_defaults(
        None, ['№ брони', 'ФИО гостей', 'Заезд', 'Выезд', '№ комнаты'],
        TCH_ROOMS_SCHEMA)
    summary, _ = core.process_tchaikovsky(
        data_path, rooms_path, output_path, TL_DATA_MAP, room_mapping,
        extra_data=TL_EXTRA, source_map={'TravelLine YAX': (0, '')})
    report = openpyxl.load_workbook(output_path, data_only=True)['1&2']
    assert [report.cell(row, 19).value for row in range(2, report.max_row)] == [None, None]
    assert summary['Отсутствует № комнаты (КРАСНЫЙ)'] == 2


def test_legacy_room_mapping_gains_date_columns_without_overriding_choices():
    headers = ['№ брони', 'ФИО гостей', 'Заезд', 'Выезд', '№ комнаты']
    legacy = {'bron': '№ брони', 'fio': 'ФИО гостей',
              'room': '№ комнаты', 'corpus': None}
    updated = complete_mapping(legacy, headers, TCH_ROOMS_SCHEMA)
    assert updated['checkin'] == 'Заезд'
    assert updated['checkout'] == 'Выезд'

    legacy['checkin'] = None
    updated = complete_mapping(legacy, headers, TCH_ROOMS_SCHEMA)
    assert updated['checkin'] is None
    assert updated['checkout'] == 'Выезд'


def test_manual_multi_room_booking_uses_exact_stay_dates(tmp_path):
    import openpyxl
    import core

    first = _stay(arr='2026-07-10T14:00', dep='2026-07-12T12:00',
                  guests=(('Иван', 'Петров'),))
    first.update({'roomId': None, 'pmsRoomStayId': 'stay-1'})
    second = _stay(arr='2026-07-12T14:00', dep='2026-07-14T12:00',
                   guests=(('Ольга', 'Сидорова'),))
    second.update({'roomId': None, 'pmsRoomStayId': 'stay-2'})
    rows, _ = bookings_to_rows(
        [_book(number='group-dates', stays=[first, second])], QS, QE)
    data_path = str(tmp_path / 'TL_tch_2026III_data.xlsx')
    rooms_path = str(tmp_path / 'arrivals.xlsx')
    output_path = str(tmp_path / 'report.xlsx')
    write_data_workbook(rows, data_path)

    arrivals = openpyxl.Workbook()
    sheet = arrivals.active
    sheet.append(['№ брони', 'Заезд', 'Выезд', '№ комнаты'])
    sheet.append(['group-dates', '10.07.2026, 14:00',
                  '12.07.2026, 12:00', 31])
    sheet.append(['group-dates', '12.07.2026, 14:00',
                  '14.07.2026, 12:00', 82])
    arrivals.save(rooms_path)

    summary, _ = core.process_tchaikovsky(
        data_path, rooms_path, output_path, TL_DATA_MAP,
        {'fio': None, 'room': '№ комнаты', 'corpus': None,
         'bron': '№ брони', 'checkin': 'Заезд', 'checkout': 'Выезд'},
        extra_data=TL_EXTRA, source_map={'TravelLine YAX': (0, '')})
    ws = openpyxl.load_workbook(output_path, data_only=False)['1&2']
    rooms_by_guest = {
        ws.cell(row, 3).value: ws.cell(row, 19).value
        for row in range(2, ws.max_row)
    }
    corpora_by_guest = {
        ws.cell(row, 3).value: ws.cell(row, 20).value
        for row in range(2, ws.max_row)
    }
    assert rooms_by_guest == {'Иван Петров': 31, 'Ольга Сидорова': 82}
    # The data workbook has a Corpus column, but TravelLine left its cells
    # blank. Manual rooms still get literal corpora based on their room numbers.
    assert corpora_by_guest == {'Иван Петров': 1, 'Ольга Сидорова': 2}
    assert summary['Отсутствует корпус (КРАСНЫЙ)'] == 0


def test_manual_same_booking_and_stay_dates_remain_ambiguous(tmp_path):
    import openpyxl
    import core

    first = _stay(arr='2026-07-10T14:00', dep='2026-07-12T12:00',
                  guests=(('Иван', 'Петров'),))
    first.update({'roomId': None, 'pmsRoomStayId': 'stay-1'})
    second = _stay(arr='2026-07-10T14:00', dep='2026-07-12T12:00',
                   guests=(('Ольга', 'Сидорова'),))
    second.update({'roomId': None, 'pmsRoomStayId': 'stay-2'})
    rows, _ = bookings_to_rows(
        [_book(number='group-ambiguous', stays=[first, second])], QS, QE)
    data_path = str(tmp_path / 'TL_tch_2026III_data.xlsx')
    rooms_path = str(tmp_path / 'arrivals.xlsx')
    output_path = str(tmp_path / 'report.xlsx')
    write_data_workbook(rows, data_path)

    arrivals = openpyxl.Workbook()
    sheet = arrivals.active
    sheet.append(['№ брони', 'Заезд', 'Выезд', '№ комнаты'])
    sheet.append(['group-ambiguous', '10.07.2026, 14:00',
                  '12.07.2026, 12:00', 31])
    sheet.append(['group-ambiguous', '10.07.2026, 14:00',
                  '12.07.2026, 12:00', 82])
    arrivals.save(rooms_path)

    summary, _ = core.process_tchaikovsky(
        data_path, rooms_path, output_path, TL_DATA_MAP,
        {'fio': None, 'room': '№ комнаты', 'corpus': None,
         'bron': '№ брони', 'checkin': 'Заезд', 'checkout': 'Выезд'},
        extra_data=TL_EXTRA, source_map={'TravelLine YAX': (0, '')})
    ws = openpyxl.load_workbook(output_path, data_only=False)['1&2']
    assert [ws.cell(row, 19).value for row in range(2, ws.max_row)] == [None, None]
    assert summary['Отсутствует № комнаты (КРАСНЫЙ)'] == 2


def test_api_room_inventory_values_are_not_in_compact_financial_export(tmp_path):
    stay = _stay(guests=())
    stay.update({'roomId': 'room-44', 'pmsRoomStayId': 'stay-44'})
    inventory = {'accommodationInventory': {'buildings': [{
        'name': 'Корпус 1', 'floors': [{'rooms': [
            {'id': 'room-44', 'displayName': '44'},
        ]}],
    }]}}
    rows, _ = bookings_to_rows([_book(stays=[stay])], QS, QE, inventory)
    assert rows[0][COL_ROOM] == 44  # diagnostic normalization only
    path = str(tmp_path / 'api-data.xlsx')
    write_data_workbook(rows, path)
    data = read_table(path)
    assert COL_ROOM not in data.columns
    assert COL_CORPUS not in data.columns


def test_string_room_label_survives_manual_room_assignment(tmp_path):
    import openpyxl
    import core
    from datetime import datetime

    stay = _stay(guests=(('Иван', 'Петров'),))
    stay.update({'roomId': 'room-zero', 'pmsRoomStayId': 'stay-zero'})
    inventory = {'accommodationInventory': {'buildings': [{
        'name': 'Корпус API', 'floors': [{'rooms': [
            {'id': 'room-zero', 'displayName': 'API-001'},
        ]}],
    }]}}
    booking = _book(number='stay-zero-booking', stays=[stay])
    rows, _ = bookings_to_rows([booking], QS, QE, inventory)
    assert rows[0][COL_ROOM] == 'API-001'

    rooms_path = str(tmp_path / 'manual_rooms.xlsx')
    output_path = str(tmp_path / 'report.xlsx')
    manual = openpyxl.Workbook()
    sheet = manual.active
    sheet.append(['№ брони', 'ФИО', 'Заезд', 'Выезд', '№ комнаты', 'Корпус'])
    sheet.append(['stay-zero-booking', 'Иван Петров', datetime(2026, 7, 10, 14),
                  datetime(2026, 7, 12, 12), '001', 1])
    manual.save(rooms_path)

    data_path = str(tmp_path / 'TL_tch_2026III_data.xlsx')
    write_data_workbook(rows, data_path)
    data = read_table(data_path)
    assert COL_ROOM not in data.columns and COL_CORPUS not in data.columns
    core.process_tchaikovsky(
        None, rooms_path, output_path, TL_DATA_MAP,
        {'fio': 'ФИО', 'room': '№ комнаты', 'corpus': 'Корпус',
         'bron': '№ брони', 'checkin': 'Заезд', 'checkout': 'Выезд'},
        extra_data=TL_EXTRA, source_map={'TravelLine YAX': (0, '')},
        data_rows=rows)
    report = openpyxl.load_workbook(output_path, data_only=False)['1']
    assert report['S2'].value == '001'
    assert report['T2'].value == 1


def test_workbooks_roundtrip_and_mapping(tmp_path):
    rows, _ = bookings_to_rows([_book()], QS, QE)
    data_path = tl_data_export_path(
        str(tmp_path), 'tch', 2026, 'III')
    write_data_workbook(rows, data_path)
    import openpyxl
    data_sheet = openpyxl.load_workbook(data_path, data_only=True)['Брони']
    headers = [cell.value for cell in data_sheet[1]]
    assert headers == TL_DATA_COLUMNS
    tax_base_col = headers.index(COL_TL_TAX_BASE) + 1
    assert data_sheet.cell(2, tax_base_col).value == 10000.0
    assert data_path.endswith('TL_tch_2026III_data.xlsx')

    df = read_table(data_path)
    assert list(df.columns) == TL_DATA_COLUMNS
    assert df.iloc[0]['Стоимость'] == 10000.0
    assert df.iloc[0]['Гость'] == 'Иван Петров'
    headers = [str(column) for column in df.columns]
    assert mapping_valid(TL_DATA_MAP, headers, TCH_DATA_SCHEMA)
    assert mapping_valid(TL_DATA_MAP, headers, DNA_DATA_SCHEMA)
    assert all(column in headers for column in TL_EXTRA)
    assert not any(column in headers for column in TL_DIAGNOSTIC_FIELDS)
    assert COL_ROOM not in headers and COL_CORPUS not in headers
    assert 'room' not in TL_DATA_MAP and 'corpus' not in TL_DATA_MAP


def _fake_http_factory(log):
    def fake(method, path, token=None, params=None, data=None, ctype=None):
        log.append(path)
        if path == '/auth/token':
            return 200, {'access_token': 'tok'}
        if path.endswith('/reservations/search'):
            numbers = ['n1', 'n2'] if params.get('state') == 'Active' else []
            return 200, {'reservations': [{'number': number} for number in numbers],
                         'hasNextPage': False}
        if '/api/read-reservation/v1/properties/8186/bookings/' in path:
            return 200, {'booking': {'number': path.rsplit('/', 1)[-1],
                                     'status': 'Active'}}
        raise AssertionError(f'unexpected API request: {path}')
    return fake


def test_fetch_details_progress(monkeypatch):
    import threading
    import tl_client
    log = []
    calls = []
    monkeypatch.setattr(tl_client, '_http', _fake_http_factory(log))
    monkeypatch.setattr(tl_client.time, 'sleep', lambda s: None)
    out = tl_client.fetch_details('id', 'sec', '8186',
                                  period_start='2026-07-01',
                                  period_end_exclusive='2026-10-01',
                                  progress=lambda st, d, t: calls.append((st, d, t)),
                                  cancel_event=threading.Event())
    assert [b['number'] for b in out] == ['n1', 'n2']
    assert ('list', 2, 0) in calls
    assert ('details', 2, 2) in calls


def test_fetch_details_batches_only_the_selected_period_without_retaining_all(monkeypatch):
    import tl_client
    monkeypatch.setattr(tl_client, 'get_token', lambda *args: 'tok')
    monkeypatch.setattr(tl_client.time, 'sleep', lambda seconds: None)
    searches, batches = [], []

    def fake(method, path, token=None, params=None, data=None, ctype=None):
        if path.endswith('/reservations/search'):
            searches.append(dict(params))
            numbers = ['n0', 'n1', 'n2'] if params['state'] == 'Active' else []
            return 200, {'reservations': [{'number': number} for number in numbers],
                         'hasNextPage': False}
        return 200, {'booking': {'number': path.rsplit('/', 1)[-1]}}

    monkeypatch.setattr(tl_client, '_http', fake)
    out = tl_client.fetch_details(
        'id', 'secret', '8186', period_start='2026-07-01',
        period_end_exclusive='2026-10-01', details_callback=batches.append,
        retain_details=False, details_batch_size=2)

    assert out == []
    assert len(batches) == 2
    assert [[booking['number'] for booking in batch] for batch in batches] == [
        ['n0', 'n1'], ['n2']]
    assert {call['state'] for call in searches} == {'Active', 'Cancelled'}
    assert all(call['startAffectPeriodDateTime'] == '2026-07-01T00:00'
               for call in searches)
    assert all(call['endAffectPeriodDateTime'] == '2026-10-01T00:00'
               for call in searches)
    assert all('lastModification' not in call for call in searches)
    assert all('pageToken' not in call for call in searches)


def test_fetch_details_requires_a_selected_period_and_rejects_old_full_history(monkeypatch):
    import tl_client
    calls = []
    monkeypatch.setattr(tl_client, 'get_token', lambda *args: calls.append('token'))
    monkeypatch.setattr(tl_client, '_http', lambda *args, **kwargs: calls.append('http'))

    try:
        tl_client.fetch_details('id', 'secret', '8186')
    except ValueError as exc:
        assert 'обязательно задайте выбранный период' in str(exc)
    else:
        raise AssertionError('a full-history query must not be possible')
    assert calls == []  # reject before credentials or network are used

    for start, end in (
            ('2026-07-02', '2026-07-01'),
            ('2025-01-01', '2026-01-02')):
        try:
            tl_client.fetch_details(
                'id', 'secret', '8186', period_start=start,
                period_end_exclusive=end)
        except ValueError:
            pass
        else:
            raise AssertionError('invalid or over-365-day range must fail')
    assert calls == []

def test_fetch_details_uses_summary_number_when_detail_omits_it(monkeypatch):
    import tl_client
    monkeypatch.setattr(tl_client, 'get_token', lambda *args: 'tok')
    monkeypatch.setattr(tl_client.time, 'sleep', lambda seconds: None)

    def fake(method, path, token=None, params=None, data=None, ctype=None):
        if path.endswith('/reservations/search'):
            return 200, {'reservations': [{'number': 'TL-17'}],
                         'hasNextPage': False}
        return 200, {'booking': {'status': 'Active'}}

    monkeypatch.setattr(tl_client, '_http', fake)
    assert tl_client.fetch_details(
        'id', 'secret', '8186', period_start='2026-07-01',
        period_end_exclusive='2026-10-01') == [
            {'status': 'Active', 'number': 'TL-17'}]



def test_fetch_details_searches_only_selected_period_via_pms(monkeypatch):
    import tl_client
    monkeypatch.setattr(tl_client, 'get_token', lambda *args: 'tok')
    monkeypatch.setattr(tl_client.time, 'sleep', lambda seconds: None)
    progress = []
    search_calls, detail_calls = [], []
    search_path = '/api/pms/v2/properties/8186/reservations/search'

    def fake(method, path, token=None, params=None, data=None, ctype=None):
        if path == search_path:
            search_calls.append(dict(params))
            state, page_token = params['state'], params.get('pageToken')
            if state == 'Active' and not page_token:
                return 200, {
                    'reservations': [{'number': 'n1'}, {'number': 'n2'}],
                    'hasNextPage': True, 'nextPageToken': 'active-page-2',
                }
            if state == 'Active':
                return 200, {
                    'reservations': [{'number': 'n3'}], 'hasNextPage': False,
                }
            return 200, {
                'reservations': [{'number': 'n2'}, {'number': 'n4'}],
                'hasNextPage': False,
            }
        if path.startswith('/api/read-reservation/v1/properties/8186/bookings/'):
            number = path.rsplit('/', 1)[-1]
            detail_calls.append(number)
            return 200, {'booking': {'number': number, 'status': 'Active'}}
        raise AssertionError(f'unexpected API request: {path}')

    monkeypatch.setattr(tl_client, '_http', fake)
    out = tl_client.fetch_details(
        'id', 'secret', '8186',
        period_start='2026-07-01', period_end_exclusive='2026-10-01',
        progress=lambda stage, done, total: progress.append((stage, done, total)))

    assert [booking['number'] for booking in out] == ['n1', 'n2', 'n3', 'n4']
    assert detail_calls == ['n1', 'n2', 'n3', 'n4']
    assert len(search_calls) == 3
    assert {call['state'] for call in search_calls} == {'Active', 'Cancelled'}
    assert all(call['startAffectPeriodDateTime'] == '2026-07-01T00:00'
               for call in search_calls)
    assert all(call['endAffectPeriodDateTime'] == '2026-10-01T00:00'
               for call in search_calls)
    assert all(call['maxPageSize'] == 100 for call in search_calls)
    assert all('lastModification' not in call for call in search_calls)
    assert search_calls[1]['pageToken'] == 'active-page-2'
    assert ('list', 4, 0) in progress
    assert ('details', 4, 4) in progress


def test_fetch_details_period_search_requires_next_page_token(monkeypatch):
    import tl_client
    monkeypatch.setattr(tl_client, 'get_token', lambda *args: 'tok')
    monkeypatch.setattr(tl_client, '_http', lambda *args, **kwargs: (
        200, {'reservations': [], 'hasNextPage': True}))
    try:
        tl_client.fetch_details(
            'id', 'secret', '8186', period_start='2026-07-01',
            period_end_exclusive='2026-10-01')
    except tl_client.TLApiError as exc:
        assert 'nextPageToken' in str(exc)
    else:
        raise AssertionError('period search must not silently drop a result page')


def test_fetch_details_period_search_403_names_the_required_api(monkeypatch):
    import tl_client
    monkeypatch.setattr(tl_client, 'get_token', lambda *args: 'tok')
    monkeypatch.setattr(tl_client, '_http', lambda *args, **kwargs: (
        (_ for _ in ()).throw(tl_client.TLApiError('HTTP 403: forbidden'))))
    try:
        tl_client.fetch_details(
            'id', 'secret', '8186', period_start='2026-07-01',
            period_end_exclusive='2026-10-01')
    except tl_client.TLApiError as exc:
        assert 'PMS API/PropertyReservation' in str(exc)
        assert 'secret' not in str(exc)
    else:
        raise AssertionError('period search should report missing PMS permission')


def test_retry_after_parser_accepts_seconds_and_http_dates():
    from datetime import datetime, timedelta, timezone
    from email.utils import format_datetime
    from tl_client import _retry_after_seconds

    assert _retry_after_seconds('7200') == 7200
    assert _retry_after_seconds('inf') is None
    value = format_datetime(datetime.now(timezone.utc) + timedelta(seconds=30),
                            usegmt=True)
    parsed = _retry_after_seconds(value)
    assert parsed is not None and 0 <= parsed <= 30


def test_fetch_details_retries_rate_limit_and_honors_retry_after(monkeypatch):
    import tl_client
    waits, detail_calls, progress = [], [], []
    monkeypatch.setattr(tl_client, 'get_token', lambda *args: 'tok')
    monkeypatch.setattr(tl_client.time, 'sleep', waits.append)

    def fake(method, path, token=None, params=None, data=None, ctype=None):
        if path.endswith('/reservations/search'):
            return 200, {'reservations': [{'number': 'n1'}],
                         'hasNextPage': False}
        detail_calls.append(path)
        if len(detail_calls) == 1:
            raise tl_client.TLRateLimitError(
                'HTTP 429: API rate limit exceeded', retry_after_seconds=3)
        return 200, {'booking': {'number': 'n1', 'status': 'Active'}}

    monkeypatch.setattr(tl_client, '_http', fake)
    out = tl_client.fetch_details(
        'id', 'secret', '8186', period_start='2026-07-01',
        period_end_exclusive='2026-10-01',
        progress=lambda *args: progress.append(args))

    assert out == [{'number': 'n1', 'status': 'Active'}]
    assert len(detail_calls) == 2
    assert waits == [3]
    assert ('rate_limit', 3, 1) in progress


def test_fetch_details_exponential_rate_limit_backoff(monkeypatch):
    import tl_client
    waits, detail_calls = [], []
    monkeypatch.setattr(tl_client, 'get_token', lambda *args: 'tok')
    monkeypatch.setattr(tl_client.time, 'sleep', waits.append)

    def fake(method, path, token=None, params=None, data=None, ctype=None):
        if path.endswith('/reservations/search'):
            return 200, {'reservations': [{'number': 'n1'}],
                         'hasNextPage': False}
        detail_calls.append(path)
        if len(detail_calls) <= 2:
            raise tl_client.TLRateLimitError('HTTP 429: API rate limit exceeded')
        return 200, {'booking': {'number': 'n1'}}

    monkeypatch.setattr(tl_client, '_http', fake)
    assert tl_client.fetch_details(
        'id', 'secret', '8186', period_start='2026-07-01',
        period_end_exclusive='2026-10-01') == [{'number': 'n1'}]
    assert waits == [10.0] * 18  # 60 s + 120 s, cancellable in 10 s slices


def test_fetch_details_rate_limit_wait_can_be_cancelled(monkeypatch):
    import threading
    import tl_client
    cancel_event = threading.Event()
    detail_calls, stages, batches = [], [], []
    monkeypatch.setattr(tl_client, 'get_token', lambda *args: 'tok')
    monkeypatch.setattr(tl_client.time, 'sleep', lambda seconds: None)

    def fake(method, path, token=None, params=None, data=None, ctype=None):
        if path.endswith('/reservations/search'):
            return 200, {'reservations': [{'number': 'n1'}, {'number': 'n2'}],
                         'hasNextPage': False}
        number = path.rsplit('/', 1)[-1]
        detail_calls.append(number)
        if number == 'n1':
            return 200, {'booking': {'number': number}}
        raise tl_client.TLRateLimitError('HTTP 429: API rate limit exceeded')

    def progress(stage, done, total):
        stages.append(stage)
        if stage == 'rate_limit':
            cancel_event.set()

    monkeypatch.setattr(tl_client, '_http', fake)
    try:
        tl_client.fetch_details(
            'id', 'secret', '8186', period_start='2026-07-01',
            period_end_exclusive='2026-10-01', cancel_event=cancel_event,
            progress=progress, details_callback=batches.append,
            details_batch_size=25)
    except tl_client.TLCancelled:
        pass
    else:
        raise AssertionError('rate-limit backoff should be cancellable')

    assert detail_calls == ['n1', 'n2']
    assert 'rate_limit' in stages
    assert [[booking['number'] for booking in batch] for batch in batches] == [['n1']]


def test_fetch_details_reuses_cached_period_details_and_checkpoints_batches(monkeypatch):
    import tl_client
    monkeypatch.setattr(tl_client, 'get_token', lambda *args: 'tok')
    monkeypatch.setattr(tl_client.time, 'sleep', lambda seconds: None)
    detail_calls, batches = [], []

    def fake(method, path, token=None, params=None, data=None, ctype=None):
        if path == '/api/pms/v2/properties/8186/reservations/search':
            return 200, {
                'reservations': [{'number': 'n1'}, {'number': 'n2'}],
                'hasNextPage': False,
            }
        if path.startswith('/api/read-reservation/v1/properties/8186/bookings/'):
            detail_calls.append(path.rsplit('/', 1)[-1])
            return 200, {'booking': {'number': detail_calls[-1],
                                     'status': 'Active'}}
        raise AssertionError(f'unexpected API request: {path}')

    monkeypatch.setattr(tl_client, '_http', fake)
    out = tl_client.fetch_details(
        'id', 'secret', '8186', period_start='2026-07-01',
        period_end_exclusive='2026-10-01',
        staged_details={'n1': {'number': 'n1', 'status': 'Active'}},
        details_callback=batches.append, details_batch_size=1)

    assert [booking['number'] for booking in out] == ['n1', 'n2']
    assert detail_calls == ['n2']
    assert [[booking['number'] for booking in batch] for batch in batches] == [['n2']]


def test_fetch_details_falls_back_to_paginated_property_rooms(monkeypatch):
    import tl_client
    monkeypatch.setattr(tl_client, 'get_token', lambda *args: 'tok')
    monkeypatch.setattr(tl_client.time, 'sleep', lambda seconds: None)
    requested_tokens = []

    def fake(method, path, token=None, params=None, data=None, ctype=None):
        if path.endswith('/obtain-accommodation-inventory'):
            return 200, {'accommodationInventory': {'buildings': []}}
        if path.endswith('/rooms'):
            requested_tokens.append(params.get('pageToken'))
            if params.get('pageToken') is None:
                return 200, {
                    'rooms': [{'id': 'room-72', 'displayName': '72',
                               'floorId': 'floor-1'}],
                    'hasNextPage': True, 'nextPageToken': 'rooms-page-2',
                }
            return 200, {
                'rooms': [{'id': 'room-73', 'displayName': '73',
                           'floorId': 'floor-1'}],
                'hasNextPage': False,
            }
        if path.endswith('/reservations/search'):
            return 200, {'reservations': [], 'hasNextPage': False}
        raise AssertionError(f'unexpected API request: {path}')

    monkeypatch.setattr(tl_client, '_http', fake)
    details, inventory = tl_client.fetch_details(
        'id', 'secret', '8186', period_start='2026-07-01',
        period_end_exclusive='2026-10-01', include_room_inventory=True)

    assert details == []
    assert requested_tokens == [None, 'rooms-page-2']
    assert [item['room'] for item in
            tl_client.accommodation_room_map(inventory).values()] == [72, 73]


def test_fetch_details_flushes_downloaded_batch_before_failure(monkeypatch):
    import tl_client
    monkeypatch.setattr(tl_client, 'get_token', lambda *args: 'tok')
    monkeypatch.setattr(tl_client.time, 'sleep', lambda seconds: None)
    batches = []

    def fake(method, path, token=None, params=None, data=None, ctype=None):
        if path == '/api/pms/v2/properties/8186/reservations/search':
            return 200, {
                'reservations': [{'number': 'n1'}, {'number': 'n2'}],
                'hasNextPage': False,
            }
        if path.endswith('/n1'):
            return 200, {'booking': {'number': 'n1'}}
        raise tl_client.TLApiError('HTTP 500: temporary API error')

    monkeypatch.setattr(tl_client, '_http', fake)
    try:
        tl_client.fetch_details(
            'id', 'secret', '8186', period_start='2026-07-01',
            period_end_exclusive='2026-10-01', details_callback=batches.append,
            details_batch_size=25)
    except tl_client.TLApiError:
        pass
    else:
        raise AssertionError('the test booking should fail')
    assert [[booking['number'] for booking in batch] for batch in batches] == [['n1']]


def test_month_week_quarter_presets_are_clipped_to_quarter():
    from tl_client import period_preset_options

    qstart, qend = '2026-04-01', '2026-07-01'
    months = period_preset_options('month', qstart, qend)
    assert [label for label, _, _ in months] == [
        'Апрель 2026', 'Май 2026', 'Июнь 2026']
    assert [(start, end) for _, start, end in months] == [
        ('2026-04-01', '2026-05-01'),
        ('2026-05-01', '2026-06-01'),
        ('2026-06-01', '2026-07-01')]

    weeks = period_preset_options('week', qstart, qend)
    assert len(weeks) == 14
    assert weeks[0][1:] == ('2026-04-01', '2026-04-06')
    assert weeks[-1][1:] == ('2026-06-29', '2026-07-01')
    assert all(qstart <= start < end <= qend for _, start, end in weeks)

    assert period_preset_options('quarter', qstart, qend) == [
        ('Весь квартал', qstart, qend)]


def test_fetch_details_can_also_request_pms_room_inventory(monkeypatch):
    import tl_client
    inventory = {'accommodationInventory': {'buildings': []}}
    seen, progress = [], []
    monkeypatch.setattr(tl_client, 'get_token', lambda *args: 'tok')

    def fake(method, path, token=None, params=None, data=None, ctype=None):
        seen.append(path)
        if path.endswith('/reservations/search'):
            return 200, {'reservations': [], 'hasNextPage': False}
        if path.endswith('/obtain-accommodation-inventory'):
            return 200, inventory
        if path.endswith('/rooms'):
            return 200, {'rooms': [], 'hasNextPage': False}
        raise AssertionError(f'unexpected API request: {path}')

    monkeypatch.setattr(tl_client, '_http', fake)
    result = tl_client.fetch_details(
        'id', 'sec', '8186', period_start='2026-07-01',
        period_end_exclusive='2026-10-01', include_room_inventory=True,
        progress=lambda stage, done, total: progress.append((stage, done, total)))

    assert result == ([], inventory)
    assert seen[0] == (
        '/api/pms/v2/properties/8186/obtain-accommodation-inventory')
    assert seen[1].endswith('/rooms')
    assert seen[2].endswith('/reservations/search')
    assert seen[3].endswith('/reservations/search')
    assert ('inventory', 0, 1) in progress
    assert ('inventory', 1, 1) in progress


def test_pms_room_inventory_403_explains_permission_without_secret(monkeypatch):
    import tl_client
    monkeypatch.setattr(tl_client, 'get_token', lambda *args: 'tok')

    def fake(method, path, token=None, params=None, data=None, ctype=None):
        if path.endswith('/reservations/search'):
            return 200, {'reservations': [], 'hasNextPage': False}
        raise tl_client.TLApiError('HTTP 403: forbidden')

    monkeypatch.setattr(tl_client, '_http', fake)
    try:
        tl_client.fetch_details(
            'id', 'do-not-log-secret', '8186',
            period_start='2026-07-01', period_end_exclusive='2026-10-01',
            include_room_inventory=True)
    except tl_client.TLApiError as exc:
        text = str(exc)
        assert 'PMS API/PropertyRoom' in text
        assert 'номерной фонд' in text.casefold()
        assert 'do-not-log-secret' not in text
    else:
        raise AssertionError('a denied PMS API request should fail explicitly')


def test_cancel_before_start():
    import threading
    import tl_client
    ev = threading.Event()
    ev.set()
    try:
        tl_client.fetch_details(
            'id', 'sec', '8186', period_start='2026-07-01',
            period_end_exclusive='2026-10-01', cancel_event=ev)
    except tl_client.TLCancelled:
        pass
    else:
        raise AssertionError('установленный флаг обязан дать TLCancelled')


def test_cancel_midway(monkeypatch):
    import threading
    import tl_client
    ev = threading.Event()
    monkeypatch.setattr(tl_client, '_http', _fake_http_factory([]))
    monkeypatch.setattr(tl_client.time, 'sleep', lambda s: None)

    def progress(stage, done, total):
        if stage == 'details' and done == 1:
            ev.set()  # отмена после первой детали

    try:
        tl_client.fetch_details(
            'id', 'sec', '8186', period_start='2026-07-01',
            period_end_exclusive='2026-10-01',
            progress=progress, cancel_event=ev)
    except tl_client.TLCancelled:
        pass
    else:
        raise AssertionError('отмена на середине обязана дать TLCancelled')


def test_list_401_refreshes_token_and_retries(monkeypatch):
    import tl_client
    tokens = iter(['expired', 'fresh'])
    monkeypatch.setattr(tl_client, 'get_token', lambda *a: next(tokens))
    calls = []

    def fake(method, path, token=None, params=None, data=None, ctype=None):
        calls.append(token)
        if token == 'expired':
            raise tl_client.TLApiError('HTTP 401: {"message":"Unauthorized"}')
        return 200, {'reservations': [], 'hasNextPage': False}

    monkeypatch.setattr(tl_client, '_http', fake)
    out = tl_client.fetch_details(
        'id', 'secret', '8186', period_start='2026-07-01',
        period_end_exclusive='2026-10-01')
    assert out == []
    assert calls == ['expired', 'fresh', 'fresh']


def test_persistent_list_401_reports_stage_and_setup_hint(monkeypatch):
    import tl_client
    tokens = iter(['expired', 'fresh'])
    monkeypatch.setattr(tl_client, 'get_token', lambda *a: next(tokens))

    def fake(*args, **kwargs):
        raise tl_client.TLApiError('HTTP 401: {"message":"Unauthorized"}')

    monkeypatch.setattr(tl_client, '_http', fake)
    try:
        tl_client.fetch_details(
            'id', 'do-not-log-secret', '8186', period_start='2026-07-01',
            period_end_exclusive='2026-10-01')
    except tl_client.TLApiError as exc:
        assert 'список броней за период (Active, страница 1)' in str(exc)
        assert 'даже после выдачи нового токена' in str(exc)
        assert 'PMS API/PropertyReservation' in str(exc)
        assert 'do-not-log-secret' not in str(exc)
    else:
        raise AssertionError('persisting HTTP 401 should raise a diagnostic error')


def test_booking_401_refreshes_token_and_retries(monkeypatch):
    import tl_client
    tokens = iter(['expired', 'fresh'])
    monkeypatch.setattr(tl_client, 'get_token', lambda *a: next(tokens))
    calls = []

    def fake(method, path, token=None, params=None, data=None, ctype=None):
        calls.append((path, token))
        if path.endswith('/reservations/search'):
            return 200, {'reservations': [{'number': 'n1'}],
                         'hasNextPage': False}
        if token == 'expired':
            raise tl_client.TLApiError('HTTP 401: {"message":"Unauthorized"}')
        return 200, {'booking': {'number': 'n1', 'status': 'Active'}}

    monkeypatch.setattr(tl_client, '_http', fake)
    monkeypatch.setattr(tl_client.time, 'sleep', lambda s: None)
    out = tl_client.fetch_details(
        'id', 'secret', '8186', period_start='2026-07-01',
        period_end_exclusive='2026-10-01')
    assert out == [{'number': 'n1', 'status': 'Active'}]
    assert [token for path, token in calls if path.endswith('/n1')] == [
        'expired', 'fresh']



def test_http_converts_read_timeout_to_diagnostic(monkeypatch):
    import socket
    import tl_client

    def timeout(*args, **kwargs):
        raise socket.timeout('The read operation timed out')

    monkeypatch.setattr(tl_client.urllib.request, 'urlopen', timeout)
    try:
        tl_client._http('GET', '/test')
    except tl_client.TLNetworkError as exc:
        assert 'Тайм-аут ответа TravelLine' in str(exc)
        assert '90 с' in str(exc)
    else:
        raise AssertionError('socket read timeout should be diagnosed')


def test_http_converts_429_and_preserves_retry_after(monkeypatch):
    import io
    import urllib.error
    import tl_client

    def rate_limited(*args, **kwargs):
        raise urllib.error.HTTPError(
            'https://partner.tlintegration.com/test', 429, 'Too Many Requests',
            {'Retry-After': '42'}, io.BytesIO(b'API rate limit exceeded'))

    monkeypatch.setattr(tl_client.urllib.request, 'urlopen', rate_limited)
    try:
        tl_client._http('GET', '/test')
    except tl_client.TLRateLimitError as exc:
        assert 'HTTP 429' in str(exc)
        assert exc.retry_after_seconds == 42
    else:
        raise AssertionError('HTTP 429 should retain rate-limit metadata')


def test_fetch_details_retries_a_transient_timeout(monkeypatch):
    import tl_client
    monkeypatch.setattr(tl_client, 'get_token', lambda *args: 'tok')
    monkeypatch.setattr(tl_client.time, 'sleep', lambda seconds: None)
    detail_calls = []

    def fake(method, path, token=None, params=None, data=None, ctype=None):
        if path.endswith('/reservations/search'):
            return 200, {'reservations': [{'number': 'n1'}],
                         'hasNextPage': False}
        detail_calls.append(path)
        if len(detail_calls) == 1:
            raise tl_client.TLNetworkError('Тайм-аут ответа TravelLine (90 с)')
        return 200, {'booking': {'number': 'n1', 'status': 'Active'}}

    monkeypatch.setattr(tl_client, '_http', fake)
    out = tl_client.fetch_details(
        'id', 'secret', '8186', period_start='2026-07-01',
        period_end_exclusive='2026-10-01')
    assert out == [{'number': 'n1', 'status': 'Active'}]
    assert len(detail_calls) == 2


def test_repeated_timeout_reports_api_stage_without_secret(monkeypatch):
    import tl_client
    monkeypatch.setattr(tl_client, 'get_token', lambda *args: 'tok')
    monkeypatch.setattr(tl_client.time, 'sleep', lambda seconds: None)

    def fake(method, path, token=None, params=None, data=None, ctype=None):
        if path.endswith('/reservations/search'):
            return 200, {'reservations': [{'number': 'n1'}],
                         'hasNextPage': False}
        raise tl_client.TLNetworkError('Тайм-аут ответа TravelLine (90 с)')

    monkeypatch.setattr(tl_client, '_http', fake)
    try:
        tl_client.fetch_details(
            'id', 'do-not-log-secret', '8186', period_start='2026-07-01',
            period_end_exclusive='2026-10-01')
    except tl_client.TLApiError as exc:
        assert 'Бронь n1' in str(exc)
        assert '2 попыток' in str(exc)
        assert 'do-not-log-secret' not in str(exc)
    else:
        raise AssertionError('repeated timeout should fail with a stage diagnostic')
