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


# ---------------------------------------------------------------------------
# عرض حسب الأستاذ و تصدير PDF
# ---------------------------------------------------------------------------

def teacher_rows(teachers: list[Teacher], schedule: list[dict], settings: Settings) -> dict[str, list[tuple]]:
    """
    يعيد لكل أستاذ قائمة حراساته: (التاريخ، الفترة، المكان، المواد الممتحنة).
    المكان: "قاعة N" أو "احتياط".
    """
    rows: dict[str, list[tuple]] = {t.id: [] for t in teachers}
    for day in schedule:
        for p in day["periods"]:
            groups, reserve = layout_rooms(p["assigned"], settings.rooms, settings.per_room)
            exam = "، ".join(p.get("exam", []))
            for r, group in enumerate(groups, start=1):
                for tid in group:
                    rows.setdefault(tid, []).append((day["date"], p["name"], f"قاعة {r}", exam))
            for tid in reserve:
                rows.setdefault(tid, []).append((day["date"], p["name"], "احتياط", exam))
    for tid in rows:
        rows[tid].sort(key=lambda x: (x[0], PERIOD_CHOICES.index(x[1]) if x[1] in PERIOD_CHOICES else 9))
    return rows


_FONT_CANDIDATES = [
    "C:/Windows/Fonts/tahoma.ttf",
    "C:/Windows/Fonts/arial.ttf",
    "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
]


def _arabic_shape(text: str) -> str:
    """يربط الحروف العربية ويعكس الاتجاه. إن لم تتوفر المكتبتان يعيد النص كما هو."""
    try:
        import arabic_reshaper
        from bidi.algorithm import get_display
    except ImportError:
        return str(text)
    return get_display(arabic_reshaper.reshape(str(text)))


def export_pdf(path: str, header: dict, teachers: list[Teacher], schedule: list[dict],
               settings: Settings) -> None:
    """
    يصدّر PDF من صفحات:
    1) الترويسة والجدول الكامل.
    2) لكل أستاذ كتلة مستقلة بتوقيت حراسته.
    """
    from reportlab.lib import colors
    from reportlab.lib.enums import TA_CENTER, TA_RIGHT
    from reportlab.lib.pagesizes import A4
    from reportlab.lib.styles import ParagraphStyle
    from reportlab.lib.units import mm
    from reportlab.pdfbase import pdfmetrics
    from reportlab.pdfbase.ttfonts import TTFont
    from reportlab.platypus import (KeepTogether, Paragraph, SimpleDocTemplate,
                                    Spacer, Table, TableStyle)
    import os

    font_path = next((p for p in _FONT_CANDIDATES if os.path.exists(p)), None)
    if font_path is None:
        raise RuntimeError("لم يُعثر على خط عربي في النظام")
    pdfmetrics.registerFont(TTFont("Arabic", font_path))
    FONT = "Arabic"

    def style(size, align=TA_RIGHT, bold=False):
        return ParagraphStyle(name=f"s{size}{align}{bold}", fontName=FONT, fontSize=size,
                              leading=size * 1.6, alignment=align)

    s_title = style(15, TA_CENTER)
    s_center = style(11, TA_CENTER)
    s_right = style(11, TA_RIGHT)
    s_cell = style(9, TA_CENTER)

    def P(text, st):
        return Paragraph(_arabic_shape(text), st)

    def rtl_table(head, body, widths):
        """جدول RTL: تُعكس الأعمدة لتظهر من اليمين."""
        head_r = list(reversed(head))
        body_r = [list(reversed(r)) for r in body]
        widths_r = list(reversed(widths))
        data = [[P(h, s_cell) for h in head_r]]
        for r in body_r:
            data.append([P(str(c), s_cell) for c in r])
        t = Table(data, colWidths=widths_r, repeatRows=1)
        t.setStyle(TableStyle([
            ("GRID", (0, 0), (-1, -1), 0.4, colors.grey),
            ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#eaf1f6")),
            ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
            ("TOPPADDING", (0, 0), (-1, -1), 3),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 3),
        ]))
        return t

    story = []
    story.append(P("الجمهورية الجزائرية الديمقراطية الشعبية", s_center))
    story.append(P("وزارة التربية الوطنية", s_center))
    story.append(P(f"مديرية التربية لولاية {header.get('wilaya') or '......................'}", s_center))
    story.append(P(f"المؤسسة: {header.get('school') or '......................'}", s_center))
    story.append(Spacer(1, 4 * mm))
    story.append(P(header.get("title") or "جدول حراسة الامتحانات", s_title))
    if header.get("year"):
        story.append(P(f"السنة الدراسية: {header['year']}", s_center))
    story.append(Spacer(1, 6 * mm))

    names = core_names = {t.id: t.name for t in teachers}
    width = A4[0] - 30 * mm
    story.append(P("أولاً: الجدول الكامل", style(12, TA_RIGHT)))
    full_rows = []
    for day in schedule:
        for p in day["periods"]:
            groups, reserve = layout_rooms(p["assigned"], settings.rooms, settings.per_room)
            exam = "، ".join(p.get("exam", []))
            for r, group in enumerate(groups, start=1):
                for tid in group or [None]:
                    full_rows.append([day["date"], p["name"], exam, f"قاعة {r}", names.get(tid, "—")])
            for tid in reserve:
                full_rows.append([day["date"], p["name"], exam, "احتياط", names.get(tid, "—")])
            if p.get("short"):
                full_rows.append([day["date"], p["name"], "", "⚠", "عدد الأساتذة غير كافٍ"])
    if full_rows:
        story.append(rtl_table(["التاريخ", "الفترة", "المواد الممتحنة", "القاعة", "الأستاذ"],
                               full_rows,
                               [width * 0.16, width * 0.12, width * 0.30, width * 0.14, width * 0.28]))
    else:
        story.append(P("لا يوجد جدول بعد.", s_right))

    story.append(Spacer(1, 8 * mm))
    story.append(P("ثانياً: حراسة كل أستاذ", style(12, TA_RIGHT)))
    story.append(Spacer(1, 3 * mm))
    per = teacher_rows(teachers, schedule, settings)
    for t in teachers:
        block = [P(f"الأستاذ: {t.name}", style(12, TA_RIGHT))]
        meta = []
        if t.subject:
            meta.append(f"المادة: {t.subject}")
        if t.classes:
            meta.append(f"الشعب: {t.classes}")
        if meta:
            block.append(P("   ".join(meta), s_right))
        rows = per.get(t.id, [])
        if rows:
            body = [[d, p, place, exam or "—"] for d, p, place, exam in rows]
            block.append(rtl_table(["التاريخ", "الفترة", "المكان", "المواد الممتحنة"], body,
                                   [width * 0.20, width * 0.15, width * 0.20, width * 0.45]))
        else:
            block.append(P("لم يُكلَّف بأي حراسة في هذا الجدول.", s_right))
        block.append(Spacer(1, 5 * mm))
        story.append(KeepTogether(block))

    doc = SimpleDocTemplate(path, pagesize=A4, leftMargin=15 * mm, rightMargin=15 * mm,
                            topMargin=15 * mm, bottomMargin=15 * mm,
                            title=header.get("title") or "جدول حراسة الامتحانات")
    doc.build(story)
