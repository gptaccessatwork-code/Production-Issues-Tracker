import datetime
import io
from contextlib import closing
import json
from pathlib import Path
import sqlite3
import shutil
import uuid
import time
import unittest
from unittest.mock import patch
import openpyxl
from nicegui_pit import core, security
from production_issues_db_backup import run_backup


class MigrationTests(unittest.TestCase):
    def setUp(self):
        self.root = Path(__file__).resolve().parent / ('qa_' + uuid.uuid4().hex)
        self.root.mkdir()
        self.db = self.root/'production_issues.db'
        sqlite3.connect(self.db).close()
        self.path_patch = patch.object(core, 'DB_PATH', str(self.db))
        self.path_patch.start()
        core.init_db()
        self.session = security.AdminSession(time.monotonic()+3600)

    def tearDown(self):
        self.path_patch.stop()
        shutil.rmtree(self.root)

    def insert(self, tracker='Engineering'):
        with security.authorized(self.session):
            return core.insert_issue('2026-10-14','SYS-123\nSYS-456','FEP','BOM Error','Example issue','12345','NCR1',tracker)

    def test_all_writes_deny_locked_visitors(self):
        row_id = self.insert()
        calls = [lambda:core.insert_issue('','','','','','',''),
                 lambda:core.update_issue(row_id,*(['']*15)),
                 lambda:core.delete_by_ids([row_id]),
                 lambda:core.import_bulk_issues(io.BytesIO())]
        for call in calls:
            with self.assertRaises(PermissionError):
                call()
        self.assertEqual(len(core.fetch_issues()),1)

    def test_authorized_crud_filter_and_trends(self):
        row_id = self.insert()
        self.insert('Material')
        self.assertEqual(len(core.fetch_issues(tracker_type='Material')),1)
        self.assertEqual(len(core.fetch_issues(year_f='2026',month_f='October',family_f='FEP')),1)
        with security.authorized(self.session):
            core.update_issue(row_id,'2026-10-14','SYS-123','FEP','BOM Error','Example issue','12345','NCR1',
                              'Closed','Fixed','2026-10-15','CRF1','ESW1','SCV1','done','Engineering')
        self.assertEqual(core.get_counts(),(1,0,1,0))
        self.assertEqual(core.fetch_trend_data()['totals']['BOM Error'],2)
        with security.authorized(self.session):
            core.delete_by_ids([row_id])
        self.assertIsNone(core.fetch_by_id(row_id))

    def test_template_import_and_both_excel_formats(self):
        output = io.BytesIO()
        core.create_bulk_import_template(output)
        wb = openpyxl.load_workbook(io.BytesIO(output.getvalue()))
        ws = wb['Bulk Import']
        ws.append(['2026-10-14','SYS-X','ETCH','Design Error','Import example','678','NCR2','Open','','','','','','','Material'])
        stream = io.BytesIO()
        wb.save(stream)
        with security.authorized(self.session):
            imported, _ = core.import_bulk_issues(io.BytesIO(stream.getvalue()))
        self.assertEqual(imported,1)
        self.insert()
        for customer in [False,True]:
            stream = io.BytesIO()
            core.export_excel(core.fetch_issues(),core.fetch_issues(tracker_type='Material'),stream,customer)
            workbook = openpyxl.load_workbook(stream)
            self.assertEqual(workbook.sheetnames, ['Production Issues'])
            sheet = workbook.active
            self.assertEqual(sheet['A1'].value,'ENGINEERING ISSUES LOG')
            self.assertEqual(sheet.max_column,7 if customer else 14)

    def test_customer_sps_trend_includes_all_statuses_and_spans_years(self):
        class ReportDate(datetime.date):
            @classmethod
            def today(cls):
                return cls(2027, 1, 14)

        with security.authorized(self.session):
            for date, family, sps, tracker, status in [
                ('2026-10-31', 'FEP', 'old', 'Engineering', 'Open'),
                ('2026-11-01', 'FEP', '123', 'Engineering', 'Closed'),
                ('2026-11-02', 'FEP', '123', 'Engineering', 'Open'),
                ('2026-12-01', 'DDP', '', 'Engineering', 'Open'),
                ('2026-12-15', 'EPI', 'closed-sps', 'Engineering', 'Closed'),
                ('2026-12-31', 'FEP', '456', 'Material', 'Clarification'),
                ('2027-01-14 09:30:00', 'DDP', '789', 'Engineering', 'Open'),
                ('2027-01-15', 'DDP', 'future', 'Engineering', 'Open'),
            ]:
                row_id = core.insert_issue(date, 'SYS', family, 'BOM Error', 'Example', sps, '', tracker)
                core.update_issue(row_id, date, 'SYS', family, 'BOM Error', 'Example', sps, '', status,
                                  '', '', '', '', '', '', tracker)
        stream = io.BytesIO()
        open_issues = core.fetch_issues(status_f='Open')
        with patch.object(core.datetime, 'date', ReportDate):
            core.export_excel(open_issues, [], stream, True, 'Engineering', include_sps_trend=True)
        workbook = openpyxl.load_workbook(stream)
        self.assertEqual(workbook.sheetnames, ['Production Issues', 'Dashboard'])
        self.assertNotIn('closed-sps', [cell.value for cell in workbook.active['F']])
        sheet = workbook['Dashboard']
        self.assertEqual(sheet['A1'].value, 'Ichor SPS - 3-month trend')
        self.assertIn('Jan 2027', sheet['A3'].value)
        self.assertIsNone(sheet['M3'].value)
        self.assertEqual(sheet['M35'].value, 'Both')
        self.assertEqual(sheet['I39'].value, 'January is month-to-date.')
        self.assertIsNone(sheet['A41'].value)
        self.assertEqual(sheet['M5'].value, 'JANUARY MTD')
        self.assertEqual(sheet['I27'].font.name, 'Verdana')
        self.assertEqual(sheet['I27'].font.size, 10)
        self.assertEqual(sheet['A6'].data_type, 'f')
        self.assertEqual(sheet['J34'].number_format, '0.0%')
        self.assertEqual(len(sheet.conditional_formatting), 1)
        self.assertEqual(len(sheet.data_validations.dataValidation), 1)

        monthly, by_family, issue_mix = sheet._charts
        self.assertEqual([chart.type for chart in sheet._charts], ['col', 'col', 'bar'])
        self.assertEqual([point.v for point in monthly.series[0].cat.strRef.strCache.pt],
                         ['Nov 2026', 'Dec 2026', 'Jan 2027 MTD'])
        self.assertEqual([point.v for point in monthly.series[0].val.numRef.numCache.pt], [1, 2, 1])
        self.assertEqual([point.v for point in by_family.series[0].cat.strRef.strCache.pt], sorted(core.FAMILIES))
        self.assertEqual(len(issue_mix.series[0].cat.strRef.strCache.pt), len(core.ISSUE_TYPES))
        self.assertEqual([point.v for point in issue_mix.series[0].val.numRef.numCache.pt], [4, 0, 0, 0, 0, 0, 0])

        stream = io.BytesIO()
        core.export_excel([], [], stream, include_sps_trend=True)
        self.assertEqual(openpyxl.load_workbook(stream).sheetnames, ['Production Issues'])

    def test_expired_and_other_sessions_cannot_write(self):
        other = security.AdminSession()
        with self.assertRaises(PermissionError):
            with security.authorized(other):
                core.delete_by_ids([1])
        self.session.lock()
        with self.assertRaises(PermissionError):
            with security.authorized(self.session):
                core.delete_by_ids([1])

    def test_password_persistence_and_rate_limit(self):
        with patch.object(security,'SETTINGS_PATH',self.root/'settings.json'):
            security.save_password('TestPassword123!')
            text = (self.root/'settings.json').read_text()
            self.assertNotIn('TestPassword123!',text)
            viewer = security.AdminSession()
            viewer.login('TestPassword123!','unit-test-correct')
            self.assertTrue(viewer.active)
            for _ in range(5):
                with self.assertRaisesRegex(ValueError,'Incorrect'):
                    security.AdminSession().login('bad','unit-test-wrong')
            with self.assertRaisesRegex(ValueError,'Too many'):
                security.AdminSession().login('TestPassword123!','unit-test-wrong')

    def test_backup_live_wal_integrity_and_retention(self):
        with closing(sqlite3.connect(self.db)) as conn:
            conn.execute('PRAGMA journal_mode=WAL')
            self.insert()
            destination = self.root/'backups'
            destination.mkdir()
            unrelated = destination/'important.db'
            unrelated.write_bytes(b'preserve')
            for _ in range(3):
                target = run_backup(self.db,destination,2)
            self.assertEqual(len(list(destination.glob('backup_*.db'))),2)
            self.assertTrue(unrelated.exists())
            with closing(sqlite3.connect(target)) as backup:
                self.assertEqual(backup.execute('SELECT COUNT(*) FROM issues').fetchone()[0],1)
                self.assertEqual(backup.execute('PRAGMA integrity_check').fetchone()[0],'ok')

    def test_missing_database_is_not_silently_created(self):
        missing = self.root/'missing.db'
        with patch.object(core,'DB_PATH',str(missing)):
            with self.assertRaises(sqlite3.OperationalError):
                core.fetch_issues()
        self.assertFalse(missing.exists())
        with self.assertRaises(FileNotFoundError):
            run_backup(missing,self.root/'backups')

    def test_existing_rows_and_ids_survive_schema_init(self):
        row_id = self.insert()
        before = core.fetch_by_id(row_id)
        core.init_db()
        self.assertEqual(core.fetch_by_id(row_id),before)

    def test_legacy_schema_adds_optional_fields_without_losing_rows(self):
        legacy = self.root/'legacy.db'
        with closing(sqlite3.connect(legacy)) as conn:
            conn.execute("CREATE TABLE issues (id INTEGER PRIMARY KEY, date_reported TEXT, system_number TEXT, product_family TEXT, issue_type TEXT, issue_desc TEXT, sps_number TEXT, status TEXT, created_at TEXT)")
            conn.execute("INSERT INTO issues VALUES (42,'2026-10-14','LEGACY','FEP','BOM Error','Preserve me','123','Open','2026-10-14')")
            conn.commit()
        with patch.object(core,'DB_PATH',str(legacy)):
            core.init_db()
            row = core.fetch_by_id(42)
            self.assertEqual(row['issue_desc'],'Preserve me')
            self.assertEqual(row['tracker_type'],'Engineering')
            self.assertEqual(row['solution'],'')


if __name__ == '__main__':
    unittest.main()
