# -*- coding: utf-8 -*-
"""اختبارات منطق الجدول. تشغيل: python -m unittest test_core -v"""
import tempfile
import unittest
from pathlib import Path

import hirasa_core as core
from hirasa_core import Settings, Teacher


class ParseTests(unittest.TestCase):
    def test_semicolon_and_header_skipped(self):
        text = "الاسم ; المادة ; الشعب\nأحمد ; الرياضيات ; 3ت ر\nفاطمة ; الفيزياء ; 2ع ت، 3ع ت\n"
        teachers = core.parse_teachers(text)
        self.assertEqual([t.name for t in teachers], ["أحمد", "فاطمة"])
        self.assertEqual(teachers[1].classes, "2ع ت، 3ع ت")

    def test_tab_separated_from_excel_paste(self):
        teachers = core.parse_teachers("علي\tالعربية\t\nسارة\tالفلسفة\t3آداب")
        self.assertEqual(teachers[0].subject, "العربية")
        self.assertEqual(teachers[1].classes, "3آداب")

    def test_empty_lines_ignored(self):
        self.assertEqual(len(core.parse_teachers("\n\nأحمد\n\n")), 1)


class MergeTests(unittest.TestCase):
    def test_duplicates_skipped(self):
        existing = [Teacher(name="أحمد")]
        added, skipped = core.merge_teachers(existing, [Teacher(name="أحمد"), Teacher(name="سمير")])
        self.assertEqual((added, skipped), (1, 1))
        self.assertEqual(len(existing), 2)


class ExclusionTests(unittest.TestCase):
    def test_subject_excluded(self):
        t = Teacher(name="أ", subject="الرياضيات")
        self.assertTrue(core.is_excluded(t, {"الرياضيات"}))

    def test_class_excluded(self):
        t = Teacher(name="أ", subject="الفيزياء", classes="2ع ت، 3ت ر")
        self.assertTrue(core.is_excluded(t, {"3ت ر"}))
        self.assertFalse(core.is_excluded(t, {"الرياضيات"}))

    def test_empty_exam_set_excludes_nobody(self):
        self.assertFalse(core.is_excluded(Teacher(name="أ", subject="x"), set()))


class ScheduleTests(unittest.TestCase):
    def setUp(self):
        self.teachers = [Teacher(name=f"أستاذ{i}", subject="م" + str(i % 3), id=f"id{i}") for i in range(8)]

    def test_no_teacher_twice_in_same_period(self):
        s = Settings(start="2026-12-01", num_days=3, periods=["صباحاً", "مساءً"], rooms=2, per_room=2, reserve=1)
        days = core.build_schedule(self.teachers, s, {})
        for day in days:
            for period in day["periods"]:
                self.assertEqual(len(period["assigned"]), len(set(period["assigned"])))

    def test_balanced_load(self):
        s = Settings(start="2026-12-01", num_days=4, periods=["صباحاً"], rooms=2, per_room=2, reserve=0)
        days = core.build_schedule(self.teachers, s, {})
        counts = {}
        for day in days:
            for p in day["periods"]:
                for tid in p["assigned"]:
                    counts[tid] = counts.get(tid, 0) + 1
        self.assertLessEqual(max(counts.values()) - min(counts.values()), 1)

    def test_per_day_exam_subjects(self):
        # يوم 1: نستبعد مادة م0، ويوم 2: لا استبعاد
        s = Settings(start="2026-12-01", num_days=2, periods=["صباحاً"], rooms=1, per_room=1, reserve=0)
        exam = {"2026-12-01": ["م0"]}
        days = core.build_schedule(self.teachers, s, exam)
        excluded_ids = {t.id for t in self.teachers if t.subject == "م0"}
        day1_ids = set(days[0]["periods"][0]["assigned"])
        self.assertFalse(day1_ids & excluded_ids)
        self.assertEqual(days[0]["periods"][0]["exam"], ["م0"])
        self.assertEqual(days[1]["periods"][0]["exam"], [])

    def test_short_flag_when_not_enough_teachers(self):
        s = Settings(start="2026-12-01", num_days=1, periods=["صباحاً"], rooms=5, per_room=5, reserve=0)
        days = core.build_schedule(self.teachers, s, {})
        self.assertTrue(days[0]["periods"][0]["short"])

    def test_missing_start_raises(self):
        with self.assertRaises(ValueError):
            core.build_schedule(self.teachers, Settings(start=""), {})


class LayoutTests(unittest.TestCase):
    def test_rooms_and_reserve(self):
        groups, reserve = core.layout_rooms(list("abcdefg"), rooms=2, per_room=2)
        self.assertEqual(groups, [["a", "b"], ["c", "d"]])
        self.assertEqual(reserve, ["e", "f", "g"])


class PersistenceTests(unittest.TestCase):
    def test_round_trip(self):
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "hirasa.json"
            state = core.empty_state()
            state["header"]["wilaya"] = "الجزائر"
            state["teachers"] = [{"name": "أحمد", "subject": "x", "classes": "", "id": "1"}]
            core.save_state(path, state)
            loaded = core.load_state(path)
            self.assertEqual(loaded["header"]["wilaya"], "الجزائر")
            self.assertEqual(loaded["teachers"][0]["name"], "أحمد")

    def test_missing_file_gives_empty_state(self):
        with tempfile.TemporaryDirectory() as tmp:
            state = core.load_state(Path(tmp) / "none.json")
            self.assertEqual(state["teachers"], [])


class ExportTests(unittest.TestCase):
    def test_xlsx_export_writes_file(self):
        try:
            import openpyxl  # noqa: F401
        except ImportError:
            self.skipTest("openpyxl غير مثبت")
        teachers = [Teacher(name=f"أستاذ{i}", id=f"id{i}") for i in range(6)]
        s = Settings(start="2026-12-01", num_days=2, periods=["صباحاً"], rooms=2, per_room=2, reserve=1)
        days = core.build_schedule(teachers, s, {"2026-12-01": ["الرياضيات"]})
        with tempfile.TemporaryDirectory() as tmp:
            out = Path(tmp) / "t.xlsx"
            core.export_xlsx(str(out), {"wilaya": "الجزائر", "school": "متوسطة"}, teachers, days, s)
            self.assertTrue(out.exists() and out.stat().st_size > 0)


if __name__ == "__main__":
    unittest.main()
