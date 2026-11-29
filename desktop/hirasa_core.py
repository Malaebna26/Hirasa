# -*- coding: utf-8 -*-
"""
منطق جدول الحراسة.

هذه الوحدة لا تعتمد على أي واجهة رسومية، لذلك يمكن اختبارها بدون تشغيل البرنامج.
تشمل: قراءة قائمة الأساتذة، توليد الجدول، حفظ البيانات، وتصدير Excel.
"""
from __future__ import annotations

import json
import re
import uuid
from dataclasses import dataclass, field, asdict
from datetime import date, timedelta
from pathlib import Path

PERIOD_CHOICES = ["صباحاً", "مساءً"]
EXPORT_HEADERS = ["التاريخ", "الفترة", "المواد الممتحنة", "القاعة", "الأستاذ"]


@dataclass
class Teacher:
    """أستاذ واحد: الاسم، المادة، والشعب التي يدرّسها."""
    name: str
    subject: str = ""
    classes: str = ""
    id: str = field(default_factory=lambda: uuid.uuid4().hex)


@dataclass
class Settings:
    """إعدادات توليد الجدول."""
    start: str = ""          # تاريخ البداية بصيغة YYYY-MM-DD
    num_days: int = 5
    periods: list = field(default_factory=lambda: ["صباحاً"])
    rooms: int = 4
    per_room: int = 2
    reserve: int = 1


def split_list(text: str) -> list[str]:
    """يقسّم نصاً مفصولاً بفاصلة عربية أو لاتينية إلى قائمة نظيفة."""
    return [p.strip() for p in re.split(r"[,،]", text or "") if p.strip()]


def parse_teachers(text: str) -> list[Teacher]:
    """
    يقرأ قائمة أساتذة من نص. كل سطر أستاذ، والأعمدة:
    الاسم ; المادة ; الشعب
    يقبل الفاصلة المنقوطة أو الفاصلة أو Tab للفصل بين الأعمدة.
    """
    out: list[Teacher] = []
    for raw in text.splitlines():
        line = raw.strip()
        if not line:
            continue
        cells = [c.strip().strip('"') for c in re.split(r"\t|[;,]", line)]
        name = cells[0]
        if not name or name in {"الاسم", "اسم", "name", "Name"}:
            continue  # سطر العناوين
        subject = cells[1] if len(cells) > 1 else ""
        classes = cells[2] if len(cells) > 2 else ""
        out.append(Teacher(name=name, subject=subject, classes=classes))
    return out


def read_teachers_xlsx(path: str) -> list[Teacher]:
    """يقرأ قائمة الأساتذة من ملف Excel (.xlsx) بنفس ترتيب الأعمدة."""
    from openpyxl import load_workbook

    wb = load_workbook(path, read_only=True, data_only=True)
    ws = wb.active
    lines = []
    for row in ws.iter_rows(values_only=True):
        cells = ["" if v is None else str(v).strip() for v in row[:3]]
        if any(cells):
            lines.append(";".join(cells))
    wb.close()
    return parse_teachers("\n".join(lines))


def merge_teachers(existing: list[Teacher], new: list[Teacher]) -> tuple[int, int]:
    """يضيف الأساتذة الجدد ويتخطى الأسماء المكررة. يعيد (المضاف، المتخطّى)."""
    names = {t.name for t in existing}
    added = skipped = 0
    for t in new:
        if t.name in names:
            skipped += 1
            continue
        existing.append(t)
        names.add(t.name)
        added += 1
    return added, skipped


def is_excluded(teacher: Teacher, exam_set: set[str]) -> bool:
    """هل يُستبعد الأستاذ من الحراسة لأن مادته أو إحدى شعبه ممتحنة في ذلك اليوم؟"""
    if not exam_set:
        return False
    if teacher.subject in exam_set:
        return True
    return any(c in exam_set for c in split_list(teacher.classes))


def build_schedule(teachers: list[Teacher], settings: Settings,
                   exam_by_day: dict[str, list[str]]) -> list[dict]:
    """
    يولّد جدول الحراسة.

    - لكل يوم قائمة مواد ممتحنة خاصة به (exam_by_day)، ويُستبعد أساتذتها من ذلك اليوم.
    - يُسند الأستاذ الأقل حراسة أولاً، وعند التساوي يُعتمد ترتيب القائمة (توزيع ثابت وقابل للتكرار).
    - لا يُكلَّف الأستاذ بأكثر من مكان في الفترة نفسها.
    """
    if not settings.start:
        raise ValueError("اختر تاريخ البداية")
    start = date.fromisoformat(settings.start)
    needed = settings.rooms * settings.per_room + settings.reserve

    counts = {t.id: 0 for t in teachers}
    order = {t.id: i for i, t in enumerate(teachers)}
    days: list[dict] = []

    for d in range(settings.num_days):
        iso = (start + timedelta(days=d)).isoformat()
        exam_list = list(exam_by_day.get(iso, []))
        exam_set = set(exam_list)
        periods = []
        for pname in settings.periods:
            eligible = [t for t in teachers if not is_excluded(t, exam_set)]
            eligible.sort(key=lambda t: (counts[t.id], order[t.id]))
            chosen = eligible[:needed]
            for t in chosen:
                counts[t.id] += 1
            periods.append({
                "name": pname,
                "exam": exam_list,
                "assigned": [t.id for t in chosen],
                "short": len(eligible) < needed,
            })
        days.append({"date": iso, "periods": periods})
    return days


def layout_rooms(names: list[str], rooms: int, per_room: int) -> tuple[list[list[str]], list[str]]:
    """يوزّع الأسماء على القاعات، ويعيد (مجموعات القاعات، الاحتياط)."""
    groups = [names[i * per_room:(i + 1) * per_room] for i in range(rooms)]
    reserve = names[rooms * per_room:]
    return groups, reserve


def teacher_name_map(teachers: list[Teacher]) -> dict[str, str]:
    return {t.id: t.name for t in teachers}


def default_data_path() -> Path:
    """مجلد البيانات في منزل المستخدم، حتى لا تضيع عند تحديث البرنامج."""
    base = Path.home() / "HirasaData"
    base.mkdir(parents=True, exist_ok=True)
    return base / "hirasa.json"


def empty_state() -> dict:
    return {
        "header": {"wilaya": "", "school": "", "title": "", "year": ""},
        "teachers": [],
        "settings": asdict(Settings()),
        "exam_by_day": {},
        "schedule": None,
    }


def load_state(path: Path) -> dict:
    if not path.exists():
        return empty_state()
    with open(path, encoding="utf-8") as fh:
        state = json.load(fh)
    base = empty_state()
    base.update(state)
    return base


def save_state(path: Path, state: dict) -> None:
    """حفظ آمن: يكتب في ملف مؤقت ثم يستبدل الملف الأصلي، فلا تضيع البيانات عند انقطاع الكهرباء."""
    tmp = path.with_suffix(".tmp")
    with open(tmp, "w", encoding="utf-8") as fh:
        json.dump(state, fh, ensure_ascii=False, indent=2)
    tmp.replace(path)


def export_xlsx(path: str, header: dict, teachers: list[Teacher], schedule: list[dict],
                settings: Settings) -> None:
    """يصدّر الجدول إلى Excel مع ترويسة رسمية، وجاهز للطباعة أفقياً."""
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font
    from openpyxl.utils import get_column_letter

    names = teacher_name_map(teachers)
    wb = Workbook()
    ws = wb.active
    ws.title = "جدول الحراسة"
    ws.sheet_view.rightToLeft = True

    title_lines = [
        "الجمهورية الجزائرية الديمقراطية الشعبية",
        "وزارة التربية الوطنية",
        f"مديرية التربية لولاية {header.get('wilaya', '') or '..............................'}",
        f"المؤسسة: {header.get('school', '') or '..............................'}",
        header.get("title") or "جدول حراسة الامتحانات",
    ]
    if header.get("year"):
        title_lines.append(f"السنة الدراسية: {header['year']}")

    row = 1
    for i, line in enumerate(title_lines):
        cell = ws.cell(row=row, column=1, value=line)
        cell.font = Font(bold=(i >= len(title_lines) - 1 or i == 0), size=12 if i < len(title_lines) - 1 else 14)
        cell.alignment = Alignment(horizontal="center")
        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=len(EXPORT_HEADERS))
        row += 1
    row += 1

    head_row = row
    for col, title in enumerate(EXPORT_HEADERS, start=1):
        cell = ws.cell(row=row, column=col, value=title)
        cell.font = Font(bold=True)
        cell.alignment = Alignment(horizontal="center")
    row += 1

    for day in schedule:
        for period in day["periods"]:
            exam = "، ".join(period.get("exam", []))
            ids = period["assigned"]
            room_names = [names.get(i, "—") for i in ids]
            groups, reserve = layout_rooms(room_names, settings.rooms, settings.per_room)
            for r, group in enumerate(groups, start=1):
                for teacher in group or ["—"]:
                    values = [day["date"], period["name"], exam, f"قاعة {r}", teacher]
                    for col, v in enumerate(values, start=1):
                        ws.cell(row=row, column=col, value=v).alignment = Alignment(horizontal="center")
                    row += 1
            for teacher in reserve:
                values = [day["date"], period["name"], exam, "احتياط", teacher]
                for col, v in enumerate(values, start=1):
                    ws.cell(row=row, column=col, value=v).alignment = Alignment(horizontal="center")
                row += 1
            if period.get("short"):
                ws.cell(row=row, column=1,
                        value=f"تنبيه: عدد الأساتذة المتاحين غير كافٍ ({day['date']} - {period['name']})")
                row += 1

    widths = [14, 12, 28, 14, 28]
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w

    ws.page_setup.orientation = "landscape"
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.print_title_rows = f"{head_row}:{head_row}"
    wb.save(path)
