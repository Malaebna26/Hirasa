# -*- coding: utf-8 -*-
"""
اختبار سريع لعرض العربية في Tkinter.
شغّله: python check_arabic_display.py
إذا ظهرت الحروف العربية متصلة وصحيحة في النافذة، فالعرض سليم.
إذا ظهرت منفصلة أو مقلوبة، أخبرني بذلك لننتقل إلى واجهة بديلة.
"""
import tkinter as tk

root = tk.Tk()
root.title("اختبار العربية")
root.geometry("520x160")
tk.Label(root, text="جدول حراسة الامتحانات — مديرية التربية لولاية الجزائر",
         font=("Tahoma", 14)).pack(pady=20)
tk.Label(root, text="الأستاذ: أحمد بن علي | المادة: الرياضيات", font=("Tahoma", 11)).pack()
root.mainloop()
