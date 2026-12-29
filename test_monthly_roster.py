"""Regression checks for monthly headcounts and Excel-assigned codes."""
import io
import unittest
from datetime import datetime
from openpyxl import Workbook
from app import parse_excel, validate_monthly_data_before_write


def workbook(*, assigned=True, extra_external=False, extra_internal=False,
             duplicate=False, unmapped_roster=False, missing_date=False):
    wb = Workbook()
    full = wb.active
    full.title = '全隊大表'
    external = wb.create_sheet('外勤')
    date = datetime(2027, 1, 1)
    external['A3'] = date
    external['C2'], external['C3'] = '測試外勤甲', 1
    external['AI3'] = 17  # Vacant slot may retain its rotation number.
    external['AK2'], external['AK3'] = '測試外勤乙', 18
    if extra_external:
        external['AI2'] = '測試外勤丙'
    full['AU3'] = None if missing_date else date
    full['AW2'], full['AW3'] = '測試內勤甲', '休'
    full['BB2'] = '林筠臻'
    full['BQ39'], full['BS39'] = '編號', '姓名'
    full['BQ40'] = 40
    full['BS40'] = '測試內勤甲' if assigned else None
    if extra_internal:
        full['AX2'] = '測試內勤乙'
        full['BQ41'], full['BS41'] = (40 if duplicate else 41), '測試內勤乙'
    if unmapped_roster:
        full['BQ42'], full['BS42'] = 42, '不在表頭'
    # Existing separate supervisor duty block (four approved title slots).
    for col, title in enumerate(('隊長', '林副隊長', '陳副隊長', '李秘書'), 2):
        full.cell(37, col, title)
    full['A38'] = 1
    output = io.BytesIO()
    wb.save(output)
    return output.getvalue()


def parsed(**kwargs):
    result = parse_excel(workbook(**kwargs))['monthlyData']
    validate_monthly_data_before_write(result)
    day = next(iter(result.values()))
    return {p['name']: p for p in day['on_duty'] + day['off_duty']}


class MonthlyRosterTests(unittest.TestCase):
    def test_vacant_external_slot_does_not_count_as_person(self):
        people = parsed()
        self.assertEqual({1, 18}, {p['ban'] for p in people.values()
                                  if p['sourceSheet'] == '外勤'})

    def test_filled_external_slot_automatically_added(self):
        self.assertEqual(parsed(extra_external=True)['測試外勤丙']['ban'], 17)

    def test_internal_code_is_monthly_and_leave_preserved(self):
        self.assertIsNone(parsed(assigned=False)['測試內勤甲']['ban'])
        person = parsed()['測試內勤甲']
        self.assertEqual((person['ban'], person['status']), (40, '休假'))
        self.assertEqual(parsed()['林筠臻']['ban'], 23)

    def test_new_internal_staff_automatically_added(self):
        self.assertEqual(parsed(extra_internal=True)['測試內勤乙']['ban'], 41)

    def test_duplicate_code_still_rejected(self):
        with self.assertRaisesRegex(ValueError, '重複'):
            parsed(extra_internal=True, duplicate=True)

    def test_roster_without_daily_column_rejected(self):
        with self.assertRaisesRegex(ValueError, '不一致'):
            parsed(unmapped_roster=True)

    def test_missing_internal_date_rejected(self):
        with self.assertRaisesRegex(ValueError, '日期'):
            parsed(missing_date=True)


if __name__ == '__main__':
    unittest.main()
