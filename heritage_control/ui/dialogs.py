# -*- coding: utf-8 -*-
"""نوافذ الأدوات المتقدمة: مدقّق البيانات، الإحصائيات وتتبع المباني،
مركز تشخيص الفشل، معاين المخرجات، طابور المهام، والنسخ الاحتياطي."""
import os
import json
import tkinter as tk
from tkinter import ttk, filedialog, messagebox

from core import db as db_mod
from core import state as state_mod
from core.auditor import audit_path, preview_output_folder
from core.launcher import build_command
from core.engine import AutomationRunner
from core.sys_utils import cleanup_temp_controls

UIFONT = "Segoe UI"
MONO = "Consolas"


def _modal(app, title, size="820x560"):
    t = app.T
    win = tk.Toplevel(app)
    win.title(title)
    win.geometry(size)
    win.configure(bg=t["bg"])
    win.transient(app)
    return win


def _btn(parent, text, cmd, bg, fg="#fff", border=None, padx=12, pady=5):
    kw = dict(text=text, command=cmd, bg=bg, fg=fg, relief="flat", bd=0,
              cursor="hand2", font=(UIFONT, 9, "bold"), padx=padx, pady=pady)
    if border:
        kw.update(highlightthickness=1, highlightbackground=border)
    return tk.Button(parent, **kw)


# ====================================================================== 1) مدقّق البيانات
def open_auditor(app, initial_path=""):
    t = app.T
    win = _modal(app, "🔍 مدقّق البيانات والملفات قبل التشغيل", "820x540")
    path_var = tk.StringVar(value=initial_path)

    top = tk.Frame(win, bg=t["card"], highlightthickness=1, highlightbackground=t["border"])
    top.pack(fill="x", padx=14, pady=12)
    tk.Label(top, text="اختر مجلد القرى أو ملف Excel لفحصه قبل التشغيل:",
             bg=t["card"], fg=t["fg"], font=(UIFONT, 10, "bold"), anchor="e").pack(fill="x", padx=12, pady=(10, 4))

    row = tk.Frame(top, bg=t["card"])
    row.pack(fill="x", padx=12, pady=(0, 10))
    tk.Entry(row, textvariable=path_var, justify="right", bg=t["panel"], fg=t["fg"],
             insertbackground=t["fg"], relief="flat", highlightthickness=1,
             highlightbackground=t["border"], font=(UIFONT, 10)).pack(side="right", fill="x", expand=True, ipady=4)

    def pick_dir():
        v = filedialog.askdirectory(parent=win)
        if v:
            path_var.set(v)

    def pick_xl():
        v = filedialog.askopenfilename(parent=win, filetypes=[("Excel", "*.xlsx *.xlsm")])
        if v:
            path_var.set(v)

    _btn(row, "📁 مجلد", pick_dir, t["primary"]).pack(side="left", padx=4)
    _btn(row, "📄 Excel", pick_xl, t["accent"]).pack(side="left", padx=4)

    stats_lbl = tk.Label(win, text="اختر مساراً واضغط «فحص الآن».", bg=t["bg"], fg=t["muted"],
                         font=(UIFONT, 10, "bold"), anchor="e")
    stats_lbl.pack(fill="x", padx=16)

    txt = tk.Text(win, bg=t["logbg"], fg=t["logfg"], font=(MONO, 10), relief="flat", padx=10, pady=8)
    txt.pack(fill="both", expand=True, padx=14, pady=(6, 10))
    txt.tag_configure("err", foreground=t["err"])
    txt.tag_configure("warn", foreground=t["warn"])
    txt.tag_configure("ok", foreground=t["ok"])

    def run_audit():
        p = path_var.get().strip()
        if not p:
            return
        res = audit_path(p)
        stats_lbl.configure(
            text=f"ملفات Excel: {res['files']}  ·  الصفوف: {res['rows']:,}  ·  "
                 f"الصور: {res['images']:,}  ·  أخطاء: {len(res['errors'])}  ·  تحذيرات: {len(res['warnings'])}"
        )
        txt.configure(state="normal")
        txt.delete("1.0", "end")
        if not res["errors"] and not res["warnings"]:
            txt.insert("end", "✅ ممتاز! لم يتم العثور على أي أخطاء أو تحذيرات في البيانات.\n", "ok")
        for e in res["errors"]:
            txt.insert("end", f"❌ [خطأ] {e}\n", "err")
        for w in res["warnings"]:
            txt.insert("end", f"⚠ [تحذير] {w}\n", "warn")
        txt.configure(state="disabled")

    _btn(row, "▶ فحص الآن", run_audit, t["ok"]).pack(side="left", padx=4)
    if initial_path:
        run_audit()


# ====================================================================== 2) الإحصائيات وتتبع المباني (SQLite)
def open_analytics(app):
    t = app.T
    win = _modal(app, "📊 الإحصائيات وتتبع المباني (SQLite)", "880x580")

    nb = ttk.Notebook(win)
    nb.pack(fill="both", expand=True, padx=12, pady=12)

    # ---- تبويب 1: الإحصائيات ----
    tab1 = tk.Frame(nb, bg=t["bg"])
    nb.add(tab1, text="  📊 إحصائيات الجلسات  ")

    data = db_mod.get_analytics()
    hrs = data["duration_sec"] / 3600.0
    tot_all = data["done"] + data["failed"]
    rate = (data["done"] / tot_all * 100.0) if tot_all else 0.0

    cards = tk.Frame(tab1, bg=t["bg"])
    cards.pack(fill="x", padx=10, pady=10)
    for title, val, col in (
        ("إجمالي الجلسات", f"{data['sessions']:,}", t["primary"]),
        ("المواقع المنجزة", f"{data['done']:,}", t["ok"]),
        ("نسبة النجاح", f"{rate:.1f}%", t["accent"]),
        ("ساعات التشغيل", f"{hrs:.1f} س", t["gold"]),
    ):
        c = tk.Frame(cards, bg=t["card"], highlightthickness=1, highlightbackground=t["border"])
        c.pack(side="right", fill="x", expand=True, padx=5)
        tk.Label(c, text=title, bg=t["card"], fg=t["muted"], font=(UIFONT, 9)).pack(pady=(8, 2))
        tk.Label(c, text=val, bg=t["card"], fg=col, font=(UIFONT, 18, "bold")).pack(pady=(0, 8))

    txt1 = tk.Text(tab1, bg=t["logbg"], fg=t["logfg"], font=(MONO, 9), relief="flat", padx=10, pady=8)
    txt1.pack(fill="both", expand=True, padx=10, pady=(0, 10))
    txt1.insert("end", "آخر 30 جلسة تشغيل:\n" + "─" * 78 + "\n")
    for title, st_at, st, tot, dn, fl, dur in data["recent"]:
        txt1.insert("end", f"[{st_at}]  {title}  |  الحالة: {st}  |  نجح: {dn}/{tot}  |  فشل: {fl}  |  المدة: {dur}ث\n")
    txt1.configure(state="disabled")

    # ---- تبويب 2: تتبع كود مبنى ----
    tab2 = tk.Frame(nb, bg=t["bg"])
    nb.add(tab2, text="  🔎 تتبع مبنى بالكود  ")

    sbar = tk.Frame(tab2, bg=t["card"], highlightthickness=1, highlightbackground=t["border"])
    sbar.pack(fill="x", padx=10, pady=10)
    code_var = tk.StringVar()
    tk.Label(sbar, text="أدخل كود المبنى:", bg=t["card"], fg=t["fg"], font=(UIFONT, 10, "bold")).pack(side="right", padx=10, pady=8)
    tk.Entry(sbar, textvariable=code_var, width=20, justify="center", bg=t["panel"], fg=t["fg"],
             insertbackground=t["fg"], relief="flat", highlightthickness=1,
             highlightbackground=t["border"], font=(UIFONT, 10)).pack(side="right", padx=4, ipady=3)

    txt2 = tk.Text(tab2, bg=t["logbg"], fg=t["logfg"], font=(MONO, 10), relief="flat", padx=10, pady=8)
    txt2.pack(fill="both", expand=True, padx=10, pady=(0, 10))
    txt2.tag_configure("ok", foreground=t["ok"])
    txt2.tag_configure("err", foreground=t["err"])

    def do_search():
        rows = db_mod.search_building(code_var.get())
        txt2.configure(state="normal")
        txt2.delete("1.0", "end")
        if not rows:
            txt2.insert("end", "لا توجد سجلات مطابقة لهذا الكود.\n")
        for ts, ptitle, status, detail in rows:
            tag = "err" if status == "failed" else "ok"
            txt2.insert("end", f"[{ts}]  {ptitle}  |  {status}  |  {detail}\n", tag)
        txt2.configure(state="disabled")

    _btn(sbar, "🔍 بحث", do_search, t["primary"]).pack(side="right", padx=8)


# ====================================================================== 3) مركز تشخيص الفشل
def open_failure_inspector(app, failures, on_retry_codes=None):
    t = app.T
    win = _modal(app, f"🩺 مركز تشخيص الفشل ({len(failures)} حالة)", "840x520")

    bar = tk.Frame(win, bg=t["bg"])
    bar.pack(fill="x", padx=14, pady=10)
    tk.Label(bar, text=f"إجمالي الإخفاقات المسجّلة: {len(failures)}", bg=t["bg"], fg=t["err"],
             font=(UIFONT, 11, "bold")).pack(side="right")

    def export_xl():
        if not failures:
            return
        p = filedialog.asksaveasfilename(parent=win, defaultextension=".xlsx",
                                         filetypes=[("Excel", "*.xlsx")])
        if not p:
            return
        import openpyxl
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Failures"
        ws.append(["كود المبنى", "التصنيف", "الرسالة"])
        for f in failures:
            ws.append([f.get("code", ""), f.get("category", ""), f.get("msg", "")])
        wb.save(p)
        app.toast("📥 تم تصدير قائمة الفاشلين إلى Excel", "ok")

    _btn(bar, "📥 تصدير Excel", export_xl, t["accent"]).pack(side="left", padx=4)
    if on_retry_codes:
        codes = [f["code"] for f in failures if f.get("code")]
        if codes:
            _btn(bar, f"🔄 إعادة تشغيل الفاشل ({len(codes)})",
                 lambda: (win.destroy(), on_retry_codes(codes)), t["ok"]).pack(side="left", padx=4)

    txt = tk.Text(win, bg=t["logbg"], fg=t["logfg"], font=(MONO, 10), relief="flat", padx=10, pady=8)
    txt.pack(fill="both", expand=True, padx=14, pady=(0, 12))
    txt.tag_configure("err", foreground=t["err"])
    txt.tag_configure("cat", foreground=t["warn"])
    if not failures:
        txt.insert("end", "لا توجد إخفاقات مسجّلة في هذه الجلسة 🎉\n")
    for f in failures:
        txt.insert("end", f"[{f.get('category', 'أخرى')}] ", "cat")
        if f.get("code"):
            txt.insert("end", f"كود {f['code']} — ", "err")
        txt.insert("end", f"{f.get('msg', '')}\n")
    txt.configure(state="disabled")


# ====================================================================== 4) معاين المخرجات السريع
def open_output_preview(app, folder):
    t = app.T
    win = _modal(app, "📂 معاينة المخرجات السريعة", "820x500")
    info = preview_output_folder(folder)

    top = tk.Frame(win, bg=t["card"], highlightthickness=1, highlightbackground=t["border"])
    top.pack(fill="x", padx=14, pady=12)
    tk.Label(
        top,
        text=f"المجلد: {folder}\n📄 PDF: {info['pdf']:,}    ·    🖼️ صور: {info['images']:,}    ·    📊 Excel: {info['excel']:,}",
        bg=t["card"], fg=t["fg"], font=(UIFONT, 10, "bold"), justify="right", anchor="e",
    ).pack(fill="x", padx=12, pady=10)

    txt = tk.Text(win, bg=t["logbg"], fg=t["logfg"], font=(MONO, 9), relief="flat", padx=10, pady=8)
    txt.pack(fill="both", expand=True, padx=14, pady=(0, 12))
    if info["latest_excel"]:
        txt.insert("end", f"أحدث ملف Excel: {info['latest_excel']}\n" + "─" * 70 + "\n")
        if info["headers"]:
            txt.insert("end", " | ".join(info["headers"]) + "\n" + "─" * 70 + "\n")
        for r in info["rows"]:
            txt.insert("end", " | ".join(r) + "\n")
    else:
        txt.insert("end", "لا توجد ملفات Excel للمعاينة في هذا المجلد.\n")
    txt.configure(state="disabled")


# ====================================================================== 5) طابور المهام المتسلسل
def open_batch_queue(app):
    t = app.T
    win = _modal(app, "📋 طابور المهام المتسلسل (Batch Queue)", "780x540")
    tk.Label(win, text="اختر الأتمتات لتشغيلها بالتتابع تلقائياً باستخدام آخر إعدادات محفوظة لكل أتمتة:",
             bg=t["bg"], fg=t["muted"], font=(UIFONT, 9), anchor="e").pack(fill="x", padx=14, pady=(10, 4))

    box = tk.Frame(win, bg=t["card"], highlightthickness=1, highlightbackground=t["border"])
    box.pack(fill="x", padx=14, pady=6)
    checks = []
    for p in app.plugins:
        var = tk.BooleanVar(value=False)
        cb = tk.Checkbutton(box, text=p["title"], variable=var, bg=t["card"], fg=t["fg"],
                            selectcolor=t["panel"], activebackground=t["card"],
                            font=(UIFONT, 10), anchor="e")
        cb.pack(fill="x", padx=12, pady=3)
        checks.append((p, var))

    status_lbl = tk.Label(win, text="جاهز لبدء الطابور", bg=t["bg"], fg=t["gold"],
                          font=(UIFONT, 10, "bold"), anchor="e")
    status_lbl.pack(fill="x", padx=14, pady=(6, 2))

    log_txt = tk.Text(win, bg=t["logbg"], fg=t["logfg"], font=(MONO, 9), relief="flat", height=10, padx=10, pady=8)
    log_txt.pack(fill="both", expand=True, padx=14, pady=(2, 10))

    runner = AutomationRunner()
    state = {"idx": 0, "queue": [], "running": False}
    scripts_dir = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "scripts")
    root_dir = os.path.dirname(scripts_dir)

    def append(msg):
        log_txt.insert("end", msg + "\n")
        log_txt.see("end")

    def run_next():
        if not state["running"] or state["idx"] >= len(state["queue"]):
            state["running"] = False
            status_lbl.configure(text="✅ اكتمل تشغيل طابور المهام!")
            app.toast("🎉 اكتمل طابور المهام!", "ok")
            return
        pl = state["queue"][state["idx"]]
        vals = app.state_data.get("last", {}).get(pl["id"], {})
        try:
            cmd, env = build_command(pl, vals, app.creds(), scripts_dir)
        except ValueError as exc:
            append(f"⚠ تخطّي {pl['title']}: {exc}")
            state["idx"] += 1
            win.after(100, run_next)
            return
        status_lbl.configure(text=f"▶ مهمة {state['idx']+1} من {len(state['queue'])}: {pl['title']}")
        append(f"\n═══ بدء: {pl['title']} ═══")
        cwd = scripts_dir if pl.get("cwd_scripts") else root_dir
        runner.start(cmd, cwd=cwd, env_extra=env)
        poll()

    def poll():
        if not win.winfo_exists():
            runner.kill()
            return
        for ev in runner.drain():
            if ev["type"] == "log":
                append(ev["msg"])
            elif ev["type"] == "exit":
                append(f"═══ انتهى ({ev['state']}) ═══")
                runner.cleanup()
                state["idx"] += 1
                win.after(300, run_next)
                return
        if runner.running:
            win.after(200, poll)

    def start_q():
        sel = [p for p, v in checks if v.get()]
        if not sel:
            messagebox.showwarning("تنبيه", "اختر أتمتة واحدة على الأقل.", parent=win)
            return
        state["queue"] = sel
        state["idx"] = 0
        state["running"] = True
        run_next()

    def stop_q():
        state["running"] = False
        runner.kill()
        status_lbl.configure(text="⏹ تم إيقاف الطابور")

    btns = tk.Frame(win, bg=t["bg"])
    btns.pack(fill="x", padx=14, pady=(0, 12))
    _btn(btns, "▶ تشغيل الطابور", start_q, t["ok"]).pack(side="right", padx=4)
    _btn(btns, "⏹ إيقاف الطابور", stop_q, t["err"]).pack(side="right", padx=4)


# ====================================================================== 6) النسخ الاحتياطي والصيانة
def open_backup_tools(app):
    t = app.T
    win = _modal(app, "💾 النسخ الاحتياطي والصيانة", "560x340")

    box = tk.Frame(win, bg=t["card"], highlightthickness=1, highlightbackground=t["border"])
    box.pack(fill="both", expand=True, padx=16, pady=16)

    def do_export():
        p = filedialog.asksaveasfilename(parent=win, defaultextension=".json",
                                         filetypes=[("JSON", "*.json")])
        if not p:
            return
        with open(p, "w", encoding="utf-8") as f:
            json.dump(app.state_data, f, ensure_ascii=False, indent=2)
        app.toast("📤 تم تصدير الإعدادات بنجاح", "ok")

    def do_import():
        p = filedialog.askopenfilename(parent=win, filetypes=[("JSON", "*.json")])
        if not p:
            return
        try:
            with open(p, encoding="utf-8") as f:
                data = json.load(f)
            if isinstance(data, dict):
                app.state_data.update(data)
                state_mod.save(app.state_data)
                app.toast("📥 تم استيراد الإعدادات بنجاح", "ok")
        except Exception as exc:
            messagebox.showerror("خطأ", str(exc), parent=win)

    def do_clean():
        n = cleanup_temp_controls()
        app.toast(f"🧹 تم تنظيف {n} ملف تحكم مؤقت", "info")

    for txt, cmd, col in (
        ("📤 تصدير الإعدادات والـ Presets", do_export, t["primary"]),
        ("📥 استيراد إعدادات من ملف", do_import, t["accent"]),
        ("🧹 تنظيف ملفات التحكم المؤقتة", do_clean, t["gold"]),
    ):
        _btn(box, txt, cmd, col, pady=10).pack(fill="x", padx=24, pady=10)
