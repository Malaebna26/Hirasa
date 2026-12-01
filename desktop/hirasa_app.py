# -*- coding: utf-8 -*-
"""
واجهة سطح المكتب لجدول حراسة الامتحانات (Tkinter).
تشغيل: python hirasa_app.py
"""
import os
import sys
import tkinter as tk
from dataclasses import asdict
from datetime import date
from tkinter import filedialog, messagebox, ttk

import hirasa_core as core
from hirasa_core import PERIOD_CHOICES, Settings, Teacher

FONT = ("Tahoma", 10)


class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("جدول حراسة الامتحانات")
        self._set_icon()
        self.geometry("1000x660")
        self.minsize(860, 560)
        self.option_add("*Font", FONT)

        self.path = core.default_data_path()
        state = core.load_state(self.path)
        self.header = dict(state.get("header", {}))
        self.teachers = [Teacher(**t) for t in state.get("teachers", [])]
        self.settings = Settings(**state.get("settings", {}))
        self.exam_by_day = dict(state.get("exam_by_day", {}))
        self.schedule = state.get("schedule")
        self.day_entries = {}

        self.notebook = ttk.Notebook(self)
        self.notebook.pack(fill="both", expand=True, padx=8, pady=8)
        self.header_tab = ttk.Frame(self.notebook, padding=14)
        self.teachers_tab = ttk.Frame(self.notebook, padding=14)
        self.settings_tab = ttk.Frame(self.notebook, padding=14)
        self.schedule_tab = ttk.Frame(self.notebook, padding=14)
        self.notebook.add(self.header_tab, text="الترويسة")
        self.notebook.add(self.teachers_tab, text="الأساتذة")
        self.notebook.add(self.settings_tab, text="إعدادات الحراسة")
        self.notebook.add(self.schedule_tab, text="الجدول")

        self.build_header()
        self.build_teachers()
        self.build_settings()
        self.build_schedule()
        self.refresh_teachers()
        self.refresh_schedule()
        self.rebuild_days()

        self.protocol("WM_DELETE_WINDOW", self.on_close)

    def _set_icon(self):
        """يضبط أيقونة النافذة. إن لم يُعثر على الملف يكمل التطبيق بالأيقونة الافتراضية."""
        base = getattr(sys, "_MEIPASS", os.path.dirname(os.path.abspath(__file__)))
        try:
            self.iconbitmap(os.path.join(base, "app.ico"))
        except tk.TclError:
            pass

    # ------------------------------------------------------------------ الحفظ
    def save(self):
        state = {
            "header": self.collect_header(),
            "teachers": [asdict(t) for t in self.teachers],
            "settings": asdict(self.settings),
            "exam_by_day": self.exam_by_day,
            "schedule": self.schedule,
        }
        core.save_state(self.path, state)

    def on_close(self):
        try:
            self.read_settings()
        except ValueError:
            pass  # نحفظ آخر إعدادات صالحة
        self.save()
        self.destroy()

    # ------------------------------------------------------------ الترويسة
    def build_header(self):
        f = self.header_tab
        self.h_entries = {}
        fields = [("wilaya", "مديرية التربية لولاية:"), ("school", "اسم المؤسسة:"),
                  ("title", "عنوان الامتحان:"), ("year", "السنة الدراسية:")]
        for i, (key, label) in enumerate(fields):
            ttk.Label(f, text=label).grid(row=i, column=0, sticky="e", pady=6, padx=6)
            e = ttk.Entry(f, width=50, justify="right")
            e.insert(0, self.header.get(key, ""))
            e.grid(row=i, column=1, sticky="we", pady=6)
            self.h_entries[key] = e
        f.columnconfigure(1, weight=1)
        ttk.Button(f, text="حفظ الترويسة", command=self.save_header).grid(row=len(fields), column=1, sticky="w", pady=12)
        ttk.Label(f, text="تظهر هذه البيانات أعلى ملف Excel المُصدَّر، وجاهزة للطباعة الرسمية.",
                  foreground="#666").grid(row=len(fields) + 1, column=1, sticky="w")

    def collect_header(self):
        if not hasattr(self, "h_entries"):
            return self.header
        return {k: e.get().strip() for k, e in self.h_entries.items()}

    def save_header(self):
        self.header = self.collect_header()
        self.save()
        messagebox.showinfo("تم", "تم حفظ الترويسة.")

    # ------------------------------------------------------------- الأساتذة
    def build_teachers(self):
        f = self.teachers_tab
        form = ttk.Frame(f)
        form.pack(fill="x")
        ttk.Label(form, text="الاسم:").grid(row=0, column=5, sticky="e", padx=4)
        self.t_name = ttk.Entry(form, width=28, justify="right")
        self.t_name.grid(row=0, column=4, padx=4)
        ttk.Label(form, text="المادة:").grid(row=0, column=3, sticky="e", padx=4)
        self.t_subject = ttk.Entry(form, width=18, justify="right")
        self.t_subject.grid(row=0, column=2, padx=4)
        ttk.Label(form, text="الشعب:").grid(row=0, column=1, sticky="e", padx=4)
        self.t_classes = ttk.Entry(form, width=18, justify="right")
        self.t_classes.grid(row=0, column=0, padx=4)
        ttk.Button(form, text="إضافة", command=self.add_teacher).grid(row=0, column=6, padx=6)

        cols = ("name", "subject", "classes", "count")
        self.tree = ttk.Treeview(f, columns=cols, show="headings", height=16)
        for col, title, width in [("name", "الاسم", 260), ("subject", "المادة", 160),
                                  ("classes", "الشعب", 200), ("count", "عدد الحراسات", 110)]:
            self.tree.heading(col, text=title)
            self.tree.column(col, anchor="center", width=width)
        self.tree.pack(fill="both", expand=True, pady=10)

        bar = ttk.Frame(f)
        bar.pack(fill="x")
        ttk.Button(bar, text="حذف المحدد", command=self.delete_teacher).pack(side="right", padx=4)
        ttk.Button(bar, text="استيراد من ملف (Excel / CSV)", command=self.import_file).pack(side="right", padx=4)
        ttk.Button(bar, text="لصق قائمة", command=self.paste_dialog).pack(side="right", padx=4)

    def add_teacher(self):
        name = self.t_name.get().strip()
        if not name:
            messagebox.showwarning("تنبيه", "أدخل اسم الأستاذ")
            return
        self.teachers.append(Teacher(name=name, subject=self.t_subject.get().strip(),
                                     classes=self.t_classes.get().strip()))
        for e in (self.t_name, self.t_subject, self.t_classes):
            e.delete(0, "end")
        self.save()
        self.refresh_teachers()

    def delete_teacher(self):
        sel = self.tree.selection()
        if not sel:
            return
        if not messagebox.askyesno("تأكيد", "حذف الأستاذ المحدد؟"):
            return
        ids = set(sel)
        self.teachers = [t for t in self.teachers if t.id not in ids]
        self.save()
        self.refresh_teachers()

    def refresh_teachers(self):
        counts = {}
        if self.schedule:
            for day in self.schedule:
                for p in day["periods"]:
                    for tid in p["assigned"]:
                        counts[tid] = counts.get(tid, 0) + 1
        self.tree.delete(*self.tree.get_children())
        for t in self.teachers:
            self.tree.insert("", "end", iid=t.id,
                             values=(t.name, t.subject, t.classes, counts.get(t.id, 0)))

    def finish_import(self, new):
        if not new:
            messagebox.showwarning("تنبيه", "لم يتم العثور على أسماء. تحقق من صيغة الملف.")
            return
        added, skipped = core.merge_teachers(self.teachers, new)
        self.save()
        self.refresh_teachers()
        msg = f"تمت إضافة {added} أستاذاً"
        if skipped:
            msg += f"، وتخطي {skipped} مكرراً"
        messagebox.showinfo("الاستيراد", msg)

    def import_file(self):
        path = filedialog.askopenfilename(
            filetypes=[("Excel أو CSV", "*.xlsx *.csv *.txt *.tsv"), ("كل الملفات", "*.*")])
        if not path:
            return
        try:
            if path.lower().endswith(".xlsx"):
                new = core.read_teachers_xlsx(path)
            else:
                new = core.parse_teachers(self._read_text(path))
        except Exception as e:  # noqa: BLE001 - نعرض الخطأ للمستخدم
            messagebox.showerror("خطأ", f"تعذّر قراءة الملف:\n{e}")
            return
        self.finish_import(new)

    @staticmethod
    def _read_text(path):
        """يجرّب UTF-8 أولاً، ثم ترميز Windows العربي (cp1256) الذي يستخدمه Excel أحياناً."""
        try:
            with open(path, encoding="utf-8-sig") as fh:
                return fh.read()
        except UnicodeDecodeError:
            with open(path, encoding="cp1256") as fh:
                return fh.read()

    def paste_dialog(self):
        win = tk.Toplevel(self)
        win.title("لصق قائمة الأساتذة")
        win.geometry("520x380")
        ttk.Label(win, text="الصق القائمة هنا (كل سطر أستاذ: الاسم ; المادة ; الشعب)").pack(pady=6)
        box = tk.Text(win, height=14, width=60, font=FONT)
        box.pack(fill="both", expand=True, padx=10)

        def do_import():
            new = core.parse_teachers(box.get("1.0", "end"))
            win.destroy()
            self.finish_import(new)

        ttk.Button(win, text="استيراد", command=do_import).pack(pady=8)

    # ---------------------------------------------------- إعدادات الحراسة
    def build_settings(self):
        f = self.settings_tab
        top = ttk.Frame(f)
        top.pack(fill="x")

        s = self.settings
        self.s_start = ttk.Entry(top, width=14, justify="center")
        self.s_start.insert(0, s.start)
        self.s_days = tk.Spinbox(top, from_=1, to=60, width=6, justify="center")
        self.s_days.delete(0, "end"); self.s_days.insert(0, s.num_days)
        self.s_rooms = tk.Spinbox(top, from_=1, to=60, width=6, justify="center")
        self.s_rooms.delete(0, "end"); self.s_rooms.insert(0, s.rooms)
        self.s_per = tk.Spinbox(top, from_=1, to=10, width=6, justify="center")
        self.s_per.delete(0, "end"); self.s_per.insert(0, s.per_room)
        self.s_reserve = tk.Spinbox(top, from_=0, to=20, width=6, justify="center")
        self.s_reserve.delete(0, "end"); self.s_reserve.insert(0, s.reserve)

        items = [("تاريخ البداية (YYYY-MM-DD):", self.s_start), ("عدد الأيام:", self.s_days),
                 ("عدد القاعات:", self.s_rooms), ("الأساتذة في القاعة:", self.s_per),
                 ("الاحتياط:", self.s_reserve)]
        for i, (label, widget) in enumerate(items):
            ttk.Label(top, text=label).grid(row=0, column=i * 2, sticky="e", padx=4)
            widget.grid(row=0, column=i * 2 + 1, padx=4, pady=4)

        self.period_vars = {}
        pframe = ttk.Frame(f)
        pframe.pack(fill="x", pady=6)
        ttk.Label(pframe, text="الفترات:").pack(side="right", padx=4)
        for name in PERIOD_CHOICES:
            var = tk.BooleanVar(value=name in s.periods)
            self.period_vars[name] = var
            ttk.Checkbutton(pframe, text=name, variable=var).pack(side="right", padx=6)

        ttk.Button(f, text="تحديث قائمة الأيام", command=self.rebuild_days).pack(anchor="w", pady=4)

        ttk.Label(f, text="المواد أو الشعب الممتحنة في كل يوم (مفصولة بفاصلة). أساتذتها يُستبعدون من حراسة ذلك اليوم:",
                  foreground="#444").pack(anchor="w")
        wrap = ttk.Frame(f)
        wrap.pack(fill="both", expand=True, pady=4)
        canvas = tk.Canvas(wrap, highlightthickness=0)
        scroll = ttk.Scrollbar(wrap, orient="vertical", command=canvas.yview)
        self.days_frame = ttk.Frame(canvas)
        self.days_frame.bind("<Configure>", lambda e: canvas.configure(scrollregion=canvas.bbox("all")))
        canvas.create_window((0, 0), window=self.days_frame, anchor="nw")
        canvas.configure(yscrollcommand=scroll.set)
        canvas.pack(side="left", fill="both", expand=True)
        scroll.pack(side="right", fill="y")

        ttk.Button(f, text="توليد الجدول", command=self.generate).pack(anchor="e", pady=6)

    def read_settings(self):
        """يقرأ الإعدادات من الواجهة ويتحقق منها."""
        try:
            start = date.fromisoformat(self.s_start.get().strip()).isoformat()
        except ValueError:
            raise ValueError("تاريخ البداية غير صحيح. الصيغة: YYYY-MM-DD مثل 2026-12-01")
        try:
            num_days = int(self.s_days.get())
            rooms = int(self.s_rooms.get())
            per_room = int(self.s_per.get())
            reserve = int(self.s_reserve.get())
        except ValueError:
            raise ValueError("الأرقام في الإعدادات غير صحيحة")
        periods = [p for p in PERIOD_CHOICES if self.period_vars[p].get()]
        if not periods:
            raise ValueError("اختر فترة واحدة على الأقل")
        self.settings = Settings(start=start, num_days=num_days, periods=periods,
                                 rooms=rooms, per_room=per_room, reserve=reserve)
        return self.settings

    def rebuild_days(self):
        """يبني حقلاً لكل يوم، ويحتفظ بالقيم المكتوبة سابقاً."""
        for w in self.days_frame.winfo_children():
            w.destroy()
        self.day_entries = {}
        try:
            start = date.fromisoformat(self.s_start.get().strip())
            num = int(self.s_days.get())
        except ValueError:
            ttk.Label(self.days_frame, text="أدخل تاريخ البداية وعدد الأيام ثم اضغط «تحديث قائمة الأيام»").pack(anchor="w")
            return
        from datetime import timedelta
        for d in range(num):
            iso = (start + timedelta(days=d)).isoformat()
            row = ttk.Frame(self.days_frame)
            row.pack(fill="x", pady=2)
            ttk.Label(row, text=iso, width=14).pack(side="right", padx=4)
            e = ttk.Entry(row, width=60, justify="right")
            e.insert(0, "، ".join(self.exam_by_day.get(iso, [])))
            e.pack(side="right", fill="x", expand=True, padx=4)
            self.day_entries[iso] = e

    def generate(self):
        try:
            settings = self.read_settings()
        except ValueError as e:
            messagebox.showerror("خطأ في الإعدادات", str(e))
            return
        if not self.teachers:
            messagebox.showwarning("تنبيه", "أضف الأساتذة أولاً")
            return
        for iso, entry in self.day_entries.items():
            self.exam_by_day[iso] = core.split_list(entry.get())
        needed = settings.rooms * settings.per_room + settings.reserve
        if needed > len(self.teachers):
            messagebox.showwarning(
                "تنبيه", f"المطلوب {needed} أستاذاً في الفترة الواحدة، والمتوفر {len(self.teachers)}.\n"
                         "سيظهر تنبيه في الجدول للفترات الناقصة.")
        try:
            self.schedule = core.build_schedule(self.teachers, settings, self.exam_by_day)
        except ValueError as e:
            messagebox.showerror("خطأ", str(e))
            return
        self.save()
        self.refresh_teachers()
        self.refresh_schedule()
        self.notebook.select(self.schedule_tab)

    # ------------------------------------------------------------- الجدول
    def build_schedule(self):
        f = self.schedule_tab
        cols = ("date", "period", "exam", "room", "teacher")
        self.sched_tree = ttk.Treeview(f, columns=cols, show="headings", height=18)
        for col, title, width in [("date", "التاريخ", 110), ("period", "الفترة", 90),
                                  ("exam", "المواد الممتحنة", 240), ("room", "القاعة", 110),
                                  ("teacher", "الأستاذ", 240)]:
            self.sched_tree.heading(col, text=title)
            self.sched_tree.column(col, anchor="center", width=width)
        self.sched_tree.pack(fill="both", expand=True)
        bar = ttk.Frame(f)
        bar.pack(fill="x", pady=8)
        ttk.Button(bar, text="تصدير PDF (للطباعة)", command=self.export_pdf).pack(side="right", padx=4)
        ttk.Button(bar, text="تصدير إلى Excel", command=self.export).pack(side="right", padx=4)

    def refresh_schedule(self):
        self.sched_tree.delete(*self.sched_tree.get_children())
        if not self.schedule:
            return
        names = core.teacher_name_map(self.teachers)
        s = self.settings
        for day in self.schedule:
            for p in day["periods"]:
                exam = "، ".join(p.get("exam", []))
                room_names = [names.get(i, "—") for i in p["assigned"]]
                groups, reserve = core.layout_rooms(room_names, s.rooms, s.per_room)
                for r, group in enumerate(groups, start=1):
                    for teacher in group or ["—"]:
                        self.sched_tree.insert("", "end", values=(day["date"], p["name"], exam, f"قاعة {r}", teacher))
                for teacher in reserve:
                    self.sched_tree.insert("", "end", values=(day["date"], p["name"], exam, "احتياط", teacher))
                if p.get("short"):
                    self.sched_tree.insert("", "end", values=(day["date"], p["name"], "", "⚠", "عدد الأساتذة غير كافٍ"))

    def export_pdf(self):
        if not self.schedule:
            messagebox.showwarning("تنبيه", "لا يوجد جدول لتصديره. اضغط «توليد الجدول» أولاً.")
            return
        path = filedialog.asksaveasfilename(defaultextension=".pdf", filetypes=[("PDF", "*.pdf")],
                                            initialfile="جدول_الحراسة.pdf")
        if not path:
            return
        try:
            core.export_pdf(path, self.collect_header(), self.teachers, self.schedule, self.settings)
        except Exception as e:  # noqa: BLE001
            messagebox.showerror("خطأ", f"تعذّر إنشاء PDF:\n{e}")
            return
        messagebox.showinfo("تم", f"تم حفظ ملف PDF:\n{path}")

    def export(self):
        if not self.schedule:
            messagebox.showwarning("تنبيه", "لا يوجد جدول لتصديره. اضغط «توليد الجدول» أولاً.")
            return
        path = filedialog.asksaveasfilename(defaultextension=".xlsx", filetypes=[("Excel", "*.xlsx")],
                                            initialfile="جدول_الحراسة.xlsx")
        if not path:
            return
        try:
            core.export_xlsx(path, self.collect_header(), self.teachers, self.schedule, self.settings)
        except Exception as e:  # noqa: BLE001
            messagebox.showerror("خطأ", f"تعذّر التصدير:\n{e}")
            return
        messagebox.showinfo("تم", f"تم حفظ الملف:\n{path}")


if __name__ == "__main__":
    App().mainloop()
