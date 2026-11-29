# -*- coding: utf-8 -*-
"""مركز تحكم أتمتة التراث العمراني — الواجهة النهائية (v3.0).

تتضمن:
- ثيم عسير الليلي / فاتح + شريط زخرفة تراثي + أيقونة مخصصة
- شبكة بطاقات مع بحث وفلترة وعرض «آخر تشغيل» لكل أتمتة
- إعدادات قابلة للطيّ + إدارة Presets كاملة (حفظ/تحميل/حذف/افتراضي)
- تشغيل متوازٍ (1–3 عمّال)، بدء مؤجّل، إعادة محاولة عند الانهيار، ومنع سكون ويندوز
- شريط مراحل، حلقة تقدّم متدرّجة (Pillow)، رسم حيّ للسرعة (Sparkline)
- سجل ذكي ملوّن تلقائياً مع فلترة وبحث وأرشفة تلقائية في logs/
- تقارير HTML، مركز تشخيص الفشل، معاين المخرجات، مدقّق البيانات، طابور المهام، وSQLite Audit Trail
"""
import os
import math
from datetime import datetime
import tkinter as tk
from tkinter import ttk, filedialog, messagebox, simpledialog

from core.engine import AutomationRunner
from core.launcher import build_command
from core import state as state_mod
from core import db as db_mod
from core.smart_log import (
    classify_log_level,
    classify_error_category,
    extract_building_code,
    split_items_for_workers,
)
from core.sys_utils import set_keep_awake, play_chime, export_html_report
from ui.icon_gen import ensure_icon
from ui.visuals import render_progress_ring, render_sparkline, render_heritage_strip
from ui.dialogs import (
    open_auditor,
    open_analytics,
    open_failure_inspector,
    open_output_preview,
    open_batch_queue,
    open_backup_tools,
)
from plugins.registry import discover

HERE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
SCRIPTS = os.path.join(HERE, "scripts")
ASSETS = os.path.join(HERE, "assets")
LOGS_DIR = os.path.join(HERE, "logs")

# ── الهوية / حقوق العمل والنشر (تظهر دائماً أسفل البرنامج) ──
APP_NAME   = "مركز تحكم أتمتة التراث العمراني"
APP_VER    = "3.0"
AUTHOR_AR  = "المهندس حمزة السلايمة"
AUTHOR_EN  = "ENG. Hamza ALsalaymeh"
COPYRIGHT  = f"© 2026  تطوير: {AUTHOR_AR}  ({AUTHOR_EN})  ·  جميع الحقوق محفوظة"

UIFONT  = "Segoe UI"
MONO    = "Consolas"

THEMES = {
    "light": {
        "bg": "#f1f4fa", "card": "#ffffff", "fg": "#0f172a", "muted": "#64748b",
        "primary": "#4f46e5", "primaryd": "#4338ca",
        "gold": "#d97706", "gold_soft": "#fef3c7",
        "head": "#0f172a", "head2": "#1e293b", "headfg": "#ffffff", "headmut": "#94a3b8",
        "ok": "#059669", "err": "#e11d48", "warn": "#d97706", "accent": "#0891b2",
        "ring": "#4f46e5", "ring_end": "#10b981", "ringtrack": "#e2e8f0", "panel": "#f8fafc",
        "border": "#dbe3ef", "logbg": "#0b1220", "logfg": "#cbd5e1",
        "footer": "#e2e8f0", "footerfg": "#475569", "pill": "#eef2ff",
    },
    "dark": {
        "bg": "#090d16", "card": "#111827", "fg": "#f1f5f9", "muted": "#94a3b8",
        "primary": "#6366f1", "primaryd": "#4f46e5",
        "gold": "#f59e0b", "gold_soft": "#292011",
        "head": "#060911", "head2": "#0f172a", "headfg": "#f8fafc", "headmut": "#8899b4",
        "ok": "#10b981", "err": "#fb7185", "warn": "#fbbf24", "accent": "#22d3ee",
        "ring": "#818cf8", "ring_end": "#10b981", "ringtrack": "#1e293b", "panel": "#0f172a",
        "border": "#1f2937", "logbg": "#05080f", "logfg": "#cbd5e1",
        "footer": "#060911", "footerfg": "#7c8aa5", "pill": "#1e293b",
    },
}

LEVEL_COLORS = {"ok": "ok", "error": "err", "fail": "err", "warn": "warn",
                "skip": "muted", "preview": "primary", "info": "logfg"}


def _shade(hexc, f):
    hexc = hexc.lstrip("#")
    if len(hexc) == 3:
        hexc = "".join(c * 2 for c in hexc)
    if len(hexc) != 6:
        hexc = "808080"
    r, g, b = int(hexc[0:2], 16), int(hexc[2:4], 16), int(hexc[4:6], 16)
    r, g, b = (max(0, min(255, int(c * f))) for c in (r, g, b))
    return f"#{r:02x}{g:02x}{b:02x}"


def _rgb(hexc):
    hexc = hexc.lstrip("#")
    if len(hexc) == 3:
        hexc = "".join(c * 2 for c in hexc)
    return int(hexc[0:2], 16), int(hexc[2:4], 16), int(hexc[4:6], 16)


def _mix(c1, c2, t):
    a, b = _rgb(c1), _rgb(c2)
    r, g, bl = (int(a[i] + (b[i] - a[i]) * t) for i in range(3))
    return f"#{r:02x}{g:02x}{bl:02x}"


def enable_clipboard(widget):
    def is_text(w):
        return isinstance(w, tk.Text)

    def do(w, ev):
        try:
            w.event_generate(ev)
        except Exception:
            pass

    def select_all(w):
        try:
            if is_text(w):
                w.tag_add("sel", "1.0", "end-1c")
            else:
                w.select_range(0, "end")
        except Exception:
            pass

    def attach(w):
        if not isinstance(w, (tk.Entry, tk.Text)):
            return
        menu = tk.Menu(w, tearoff=0)
        menu.add_command(label="قص", command=lambda: do(w, "<<Cut>>"))
        menu.add_command(label="نسخ", command=lambda: do(w, "<<Copy>>"))
        menu.add_command(label="لصق", command=lambda: do(w, "<<Paste>>"))
        menu.add_separator()
        menu.add_command(label="تحديد الكل", command=lambda: select_all(w))

        def popup(e):
            try:
                menu.tk_popup(e.x_root, e.y_root)
            finally:
                menu.grab_release()
            return "break"

        def on_ctrl(e):
            kc = getattr(e, "keycode", None)
            if kc == 86:
                do(w, "<<Paste>>"); return "break"
            if kc == 67:
                do(w, "<<Copy>>"); return "break"
            if kc == 88:
                do(w, "<<Cut>>"); return "break"
            if kc == 65:
                select_all(w); return "break"

        w.bind("<Button-3>", popup, add="+")
        w.bind("<Control-KeyPress>", on_ctrl, add="+")

    attach(widget)
    for child in widget.winfo_children():
        enable_clipboard(child)


def flat_button(parent, text, command, bg, fg, hover=None, font=(UIFONT, 10, "bold"),
                padx=16, pady=8, border=None, width=None):
    hover = hover or _shade(bg, 0.90)
    kw = dict(text=text, command=command, relief="flat", bd=0, cursor="hand2",
              font=font, fg=fg, bg=bg, activebackground=hover, activeforeground=fg,
              padx=padx, pady=pady, highlightthickness=0)
    if width:
        kw["width"] = width
    if border:
        kw.update(highlightthickness=1, highlightbackground=border, highlightcolor=border)
    b = tk.Button(parent, **kw)
    b._bg, b._hover = bg, hover
    b.bind("<Enter>", lambda e: e.widget["state"] == "normal" and e.widget.config(bg=e.widget._hover))
    b.bind("<Leave>", lambda e: e.widget["state"] == "normal" and e.widget.config(bg=e.widget._bg))
    return b


class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title(f"{APP_NAME}  v{APP_VER}")
        self.geometry("1160x840")
        self.minsize(960, 700)
        try:
            ico = ensure_icon(ASSETS)
            if ico and os.path.exists(ico):
                self.iconbitmap(ico)
        except Exception:
            pass

        self.state_data = state_mod.load()
        self.theme_name = self.state_data.get("theme", "dark")
        self.muted = bool(self.state_data.get("muted", False))
        self.plugins = discover()
        self.user_var = tk.StringVar(value=self.state_data.get("username", "H.qurah"))
        self.pw_var = tk.StringVar(value="313146")   # معبّأة، لا تُحفظ على القرص
        self._pw_shown = False
        self._cmd_override = None                      # للاختبار فقط
        self._strip_img = None
        self._toast_win = None
        self._toast_after = None
        self._active_runview = None

        self.style = ttk.Style(self)
        try:
            self.style.theme_use("clam")
        except tk.TclError:
            pass
        self.protocol("WM_DELETE_WINDOW", self._on_close)
        self._build()
        self.apply_theme()
        self.show_gallery()

    @property
    def T(self):
        return THEMES[self.theme_name]

    def _on_close(self):
        rv = self._active_runview
        if rv and rv.is_running():
            if not messagebox.askyesno("تشغيل جارٍ", "هناك أتمتة قيد التشغيل حالياً. هل تريد إغلاق البرنامج؟", parent=self):
                return
            rv.force_stop_all()
        set_keep_awake(False)
        self.destroy()

    def toggle_theme(self):
        self.theme_name = "dark" if self.theme_name == "light" else "light"
        self.state_data["theme"] = self.theme_name
        state_mod.save(self.state_data)
        self.apply_theme()
        cur = getattr(self, "_current", "gallery")
        if cur == "gallery":
            self.show_gallery()
        else:
            pl = next((p for p in self.plugins if p["id"] == cur), None)
            if pl:
                self.open_plugin(pl)

    def toggle_mute(self):
        self.muted = not self.muted
        self.state_data["muted"] = self.muted
        state_mod.save(self.state_data)
        self.mute_btn.configure(text=("🔇" if self.muted else "🔊"))
        self.toast("تم كتم الصوت" if self.muted else "تم تفعيل التنبيه الصوتي", "info")

    def _toggle_pw(self):
        self._pw_shown = not self._pw_shown
        self.pw_entry.configure(show="" if self._pw_shown else "•")
        self.pw_eye.configure(text="🙈" if self._pw_shown else "👁")

    def _style_ttk(self):
        t = self.T
        s = self.style
        s.configure("HC.Horizontal.TProgressbar", troughcolor=_shade(t["bg"], 0.94),
                    background=t["primary"], bordercolor=t["bg"], lightcolor=t["primary"],
                    darkcolor=t["primary"], thickness=14, borderwidth=0)
        s.configure("TCombobox", fieldbackground=t["card"], background=t["card"],
                    foreground=t["fg"], arrowcolor=t["fg"], bordercolor=t["border"],
                    lightcolor=t["border"], darkcolor=t["border"])
        s.map("TCombobox", fieldbackground=[("readonly", t["card"])],
              foreground=[("readonly", t["fg"])])
        s.configure("Vertical.TScrollbar", background=t["border"], troughcolor=t["bg"],
                    bordercolor=t["bg"], arrowcolor=t["muted"])

    def apply_theme(self):
        t = self.T
        self._style_ttk()
        btn_bg = _shade(t["head"], 1.6) if self.theme_name == "dark" else _shade(t["head"], 1.35)
        btn_hv = _shade(t["head"], 1.8)
        for b in (self.theme_btn, self.mute_btn, *self.tool_btns):
            b.configure(bg=btn_bg, fg=t["headfg"], activebackground=btn_hv)
            b._bg, b._hover = btn_bg, btn_hv
        self.theme_btn.configure(text=("🌙 داكن" if self.theme_name == "light" else "☀️ فاتح"))
        self.mute_btn.configure(text=("🔇" if self.muted else "🔊"))

        self.configure(bg=t["bg"])
        self.header.configure(bg=t["head"])
        self.titles_box.configure(bg=t["head"])
        self.title_lbl.configure(bg=t["head"], fg=t["headfg"])
        self.sub_lbl.configure(bg=t["head"], fg=t["headmut"])
        self.heritage_bar.configure(bg=t["head"])
        self._redraw_heritage_strip()
        for w in self.cred_widgets:
            try:
                w.configure(bg=t["head"], fg=t["headfg"])
            except tk.TclError:
                pass
        for e in self.cred_entries:
            e.configure(bg=t["pill"], fg=t["fg"], insertbackground=t["fg"],
                        highlightbackground=t["border"], highlightcolor=t["gold"])
        self.pw_eye.configure(bg=t["head"], fg=t["headmut"], activebackground=t["head"])
        self.body.configure(bg=t["bg"])
        self.footer.configure(bg=t["footer"])
        self.footer_lbl.configure(bg=t["footer"], fg=t["footerfg"])
        self.footer_brand.configure(bg=t["footer"], fg=t["gold"])

    def _redraw_heritage_strip(self, event=None):
        t = self.T
        w = max(400, self.heritage_bar.winfo_width() or 1160)
        img = render_heritage_strip(w, 8, t["head"], t["gold"], t["primary"])
        self.heritage_bar.delete("all")
        if img is not None:
            self._strip_img = img
            self.heritage_bar.create_image(0, 0, anchor="nw", image=img)
        else:
            self.heritage_bar.create_rectangle(0, 0, w, 8, fill=t["primary"], outline="")

    def toast(self, msg, kind="info", duration_ms=2600):
        t = self.T
        colors = {"ok": t["ok"], "err": t["err"], "warn": t["warn"], "info": t["primary"]}
        col = colors.get(kind, t["primary"])
        if self._toast_after:
            try:
                self.after_cancel(self._toast_after)
            except Exception:
                pass
        if self._toast_win and self._toast_win.winfo_exists():
            self._toast_win.destroy()

        box = tk.Frame(self, bg=_mix(t["card"], col, 0.16),
                       highlightthickness=1, highlightbackground=col)
        tk.Frame(box, bg=col, width=4).pack(side="right", fill="y")
        tk.Label(box, text=msg, bg=_mix(t["card"], col, 0.16), fg=t["fg"],
                 font=(UIFONT, 10, "bold"), padx=14, pady=9).pack(side="right")
        box.place(relx=0.02, rely=0.93, anchor="sw")
        box.lift()
        self._toast_win = box

        def _hide():
            if self._toast_win and self._toast_win.winfo_exists():
                self._toast_win.destroy()
            self._toast_win = None

        self._toast_after = self.after(duration_ms, _hide)

    def _build(self):
        # ===== الهيدر =====
        self.header = tk.Frame(self, height=74)
        self.header.pack(fill="x", side="top")

        self.heritage_bar = tk.Canvas(self, height=8, highlightthickness=0, bd=0)
        self.heritage_bar.pack(fill="x", side="top")
        self.heritage_bar.bind("<Configure>", self._redraw_heritage_strip)

        self.titles_box = tk.Frame(self.header)
        self.titles_box.pack(side="right", padx=16, pady=10)
        self.title_lbl = tk.Label(self.titles_box, text=f"🏛️  {APP_NAME}",
                                  font=(UIFONT, 15, "bold"), anchor="e")
        self.title_lbl.pack(side="top", anchor="e")
        self.sub_lbl = tk.Label(self.titles_box,
                                text="مركز القيادة الذكي · أتمتة، تدقيق، تتبع، وتقارير موحّدة",
                                font=(UIFONT, 9), anchor="e")
        self.sub_lbl.pack(side="top", anchor="e")

        # أزرار الأدوات المتقدمة في الهيدر
        self.theme_btn = flat_button(self.header, "☀️ فاتح", self.toggle_theme,
                                     bg="#334155", fg="#fff", padx=10, pady=6, font=(UIFONT, 9, "bold"))
        self.theme_btn.pack(side="left", padx=(12, 4))

        self.mute_btn = flat_button(self.header, "🔊", self.toggle_mute,
                                    bg="#334155", fg="#fff", padx=8, pady=6, font=(UIFONT, 9))
        self.mute_btn.pack(side="left", padx=2)

        self.tool_btns = []
        for label, cmd in (
            ("💾 صيانة", lambda: open_backup_tools(self)),
            ("📋 طابور", lambda: open_batch_queue(self)),
            ("🔍 مدقّق", lambda: open_auditor(self)),
            ("📊 إحصائيات", lambda: open_analytics(self)),
        ):
            b = flat_button(self.header, label, cmd, bg="#334155", fg="#fff",
                            padx=9, pady=6, font=(UIFONT, 9, "bold"))
            b.pack(side="left", padx=2)
            self.tool_btns.append(b)

        # بيانات الدخول
        self.cred_widgets = []
        self.cred_entries = []
        cf = tk.Frame(self.header)
        cf.pack(side="left", padx=8)
        self.cred_widgets.append(cf)

        self.pw_eye = tk.Button(cf, text="👁", command=self._toggle_pw, relief="flat", bd=0,
                                cursor="hand2", font=(UIFONT, 9), padx=4, pady=2)
        self.pw_eye.pack(side="left", padx=(2, 0))

        pw_lbl = tk.Label(cf, text="المرور", font=(UIFONT, 8))
        pw_lbl.pack(side="left", padx=(4, 2))
        self.pw_entry = tk.Entry(cf, textvariable=self.pw_var, width=9, show="•", justify="center",
                                 relief="flat", bd=0, highlightthickness=1, font=(UIFONT, 9))
        self.pw_entry.pack(side="left", padx=2, ipady=3)

        user_lbl = tk.Label(cf, text="المستخدم", font=(UIFONT, 8))
        user_lbl.pack(side="left", padx=(6, 2))
        user_en = tk.Entry(cf, textvariable=self.user_var, width=10, justify="center",
                           relief="flat", bd=0, highlightthickness=1, font=(UIFONT, 9))
        user_en.pack(side="left", padx=2, ipady=3)

        self.cred_widgets.extend([pw_lbl, user_lbl])
        self.cred_entries.extend([self.pw_entry, user_en])

        # ===== الفوتر =====
        self.footer = tk.Frame(self, height=32)
        self.footer.pack(fill="x", side="bottom")
        self.footer_brand = tk.Label(self.footer, text=f"  ◆  v{APP_VER}",
                                     font=(UIFONT, 8, "bold"))
        self.footer_brand.pack(side="left", padx=10)
        self.footer_lbl = tk.Label(self.footer, text=COPYRIGHT, font=(UIFONT, 9))
        self.footer_lbl.pack(side="right", padx=14, pady=5)

        self.body = tk.Frame(self)
        self.body.pack(fill="both", expand=True, side="top")

        enable_clipboard(self.header)

    def creds(self):
        return self.user_var.get().strip(), self.pw_var.get().strip()

    def _clear_body(self):
        self._active_runview = None
        try:
            self.unbind_all("<MouseWheel>")
        except Exception:
            pass
        for w in self.body.winfo_children():
            w.destroy()

    # ---------------------------------------------------------------- شاشة البطاقات
    def show_gallery(self):
        self._current = "gallery"
        self._clear_body()
        t = self.T
        self._last_runs = db_mod.get_last_runs()

        head = tk.Frame(self.body, bg=t["bg"])
        head.pack(fill="x", padx=22, pady=(14, 8))

        right_head = tk.Frame(head, bg=t["bg"])
        right_head.pack(side="right")
        tk.Label(right_head, text="اختر الأتمتة المطلوبة", bg=t["bg"], fg=t["fg"],
                 font=(UIFONT, 15, "bold"), anchor="e").pack(side="right")
        tk.Label(right_head, text=f"  {len(self.plugins)} أتمتات متاحة  ", bg=t["pill"], fg=t["gold"],
                 font=(UIFONT, 9, "bold"), padx=8, pady=3).pack(side="right", padx=10)

        tools = tk.Frame(head, bg=t["bg"])
        tools.pack(side="left")
        self._gal_filter = tk.StringVar(value="all")
        self._gal_search = tk.StringVar()

        search_wrap = tk.Frame(tools, bg=t["card"], highlightthickness=1, highlightbackground=t["border"])
        search_wrap.pack(side="left", padx=(0, 8))
        tk.Label(search_wrap, text="🔍", bg=t["card"], fg=t["muted"], font=(UIFONT, 9)).pack(side="right", padx=(6, 4))
        se = tk.Entry(search_wrap, textvariable=self._gal_search, width=18, justify="right",
                      bg=t["card"], fg=t["fg"], insertbackground=t["fg"], relief="flat", bd=0,
                      font=(UIFONT, 9))
        se.pack(side="right", ipady=4, padx=(6, 2))
        enable_clipboard(search_wrap)

        self._filter_btns = {}
        for key, label in (("all", "الكل"), ("full", "● تحكم كامل"), ("live", "○ سجل حيّ")):
            b = flat_button(tools, label, lambda k=key: self._set_gal_filter(k),
                            bg=t["card"], fg=t["muted"], hover=t["pill"],
                            border=t["border"], font=(UIFONT, 9, "bold"), padx=10, pady=4)
            b.pack(side="left", padx=2)
            self._filter_btns[key] = b

        wrap = tk.Frame(self.body, bg=t["bg"])
        wrap.pack(fill="both", expand=True, padx=14, pady=(0, 8))
        canvas = tk.Canvas(wrap, bg=t["bg"], highlightthickness=0)
        sb = ttk.Scrollbar(wrap, orient="vertical", command=canvas.yview)
        self._gal_inner = tk.Frame(canvas, bg=t["bg"])
        self._gal_inner.bind("<Configure>", lambda e: canvas.configure(scrollregion=canvas.bbox("all")))
        win = canvas.create_window((0, 0), window=self._gal_inner, anchor="nw")
        canvas.bind("<Configure>", lambda e: canvas.itemconfigure(win, width=e.width))
        canvas.configure(yscrollcommand=sb.set)
        canvas.pack(side="left", fill="both", expand=True, padx=(0, 4))
        sb.pack(side="right", fill="y")

        def _on_wheel(e):
            try:
                if canvas.winfo_exists():
                    canvas.yview_scroll(int(-e.delta / 120), "units")
            except Exception:
                pass

        canvas.bind("<Enter>", lambda e: canvas.bind_all("<MouseWheel>", _on_wheel))
        canvas.bind("<Leave>", lambda e: canvas.unbind_all("<MouseWheel>"))

        self._gal_search.trace_add("write", lambda *a: self._render_gallery())
        self._set_gal_filter("all")

    def _set_gal_filter(self, key):
        t = self.T
        self._gal_filter.set(key)
        for k, b in self._filter_btns.items():
            if k == key:
                b.configure(bg=t["primary"], fg="#fff", highlightbackground=t["primary"])
                b._bg, b._hover = t["primary"], t["primaryd"]
            else:
                b.configure(bg=t["card"], fg=t["muted"], highlightbackground=t["border"])
                b._bg, b._hover = t["card"], t["pill"]
        self._render_gallery()

    def _render_gallery(self):
        t = self.T
        for w in self._gal_inner.winfo_children():
            w.destroy()

        flt = self._gal_filter.get()
        q = self._gal_search.get().strip().lower()
        items = []
        for p in self.plugins:
            if flt == "full" and not p.get("supports_control"):
                continue
            if flt == "live" and p.get("supports_control"):
                continue
            if q and q not in (p["title"] + " " + p["desc"]).lower():
                continue
            items.append(p)

        if not items:
            tk.Label(self._gal_inner, text="لا توجد أتمتات مطابقة للبحث",
                     bg=t["bg"], fg=t["muted"], font=(UIFONT, 12)).pack(pady=40)
            return

        self._gal_inner.grid_columnconfigure(0, weight=1, uniform="gal")
        self._gal_inner.grid_columnconfigure(1, weight=1, uniform="gal")
        for idx, p in enumerate(items):
            self._gallery_card(self._gal_inner, p, idx // 2, 1 - (idx % 2))

    def _gallery_card(self, parent, p, row, col):
        t = self.T
        full = p.get("supports_control")
        accent = t["ok"] if full else t["accent"]

        card = tk.Frame(parent, bg=t["card"], highlightthickness=1, highlightbackground=t["border"])
        card.grid(row=row, column=col, sticky="nsew", padx=7, pady=7)
        tk.Frame(card, bg=accent, width=5).pack(side="right", fill="y")

        inner = tk.Frame(card, bg=t["card"])
        inner.pack(side="right", fill="both", expand=True, padx=14, pady=12)

        top = tk.Frame(inner, bg=t["card"])
        top.pack(fill="x")
        title = tk.Label(top, text=p["title"], font=(UIFONT, 13, "bold"), bg=t["card"],
                         fg=t["fg"], anchor="e", cursor="hand2")
        title.pack(side="right", fill="x", expand=True)
        title.bind("<Button-1>", lambda e, pl=p: self.open_plugin(pl))

        badge_txt = "● تحكم كامل" if full else "○ سجل حيّ"
        tk.Label(top, text=badge_txt, bg=_mix(t["card"], accent, 0.14), fg=accent,
                 font=(UIFONT, 8, "bold"), padx=8, pady=2).pack(side="left")

        tk.Label(inner, text=p["desc"], bg=t["card"], fg=t["muted"], font=(UIFONT, 9),
                 anchor="e", justify="right", wraplength=440).pack(fill="x", pady=(6, 6))

        lr = self._last_runs.get(p["id"])
        last_txt = (
            f"🕒 آخر تشغيل: {lr['finished_at'][:16]}  ·  نجح {lr['done']}  ·  فشل {lr['failed']}"
            if lr else "🕒 لم يُشغّل بعد"
        )
        tk.Label(inner, text=last_txt, bg=t["card"], fg=t["gold"] if lr else t["muted"],
                 font=(UIFONT, 8), anchor="e").pack(fill="x", pady=(0, 8))

        btns = tk.Frame(inner, bg=t["card"])
        btns.pack(fill="x", side="bottom")
        flat_button(btns, "فتح  ▸", lambda pl=p: self.open_plugin(pl),
                    bg=t["primary"], fg="#fff", hover=t["primaryd"], padx=18, pady=6).pack(side="left")
        flat_button(btns, "؟ مساعدة", lambda pl=p: messagebox.showinfo(
            pl["title"], pl.get("help") or pl["desc"]),
            bg=t["card"], fg=t["muted"], hover=t["pill"], border=t["border"],
            padx=10, pady=6).pack(side="left", padx=6)

        def enter(_): card.configure(highlightbackground=accent)
        def leave(_): card.configure(highlightbackground=t["border"])
        for w in (card, inner, top, title, btns):
            w.bind("<Enter>", enter)
            w.bind("<Leave>", leave)

    def open_plugin(self, plugin):
        self._current = plugin["id"]
        self._clear_body()
        rv = RunView(self.body, self, plugin)
        rv.pack(fill="both", expand=True)
        self._active_runview = rv


class RunView(tk.Frame):
    def __init__(self, parent, app, plugin):
        super().__init__(parent, bg=app.T["bg"])
        self.app = app
        self.plugin = plugin
        self.t = app.T
        self.runner = AutomationRunner()
        self._workers = [self.runner]
        self.vars = {}
        self.rows = {}
        self._polling = False
        self._settings_open = True
        self._ring_img = None
        self._spark_img = None
        self._log_entries = []
        self._log_filter = "all"
        self._log_search = tk.StringVar()
        self._failures = []
        self._building_rows = []
        self._started_at = ""
        self._consec_net_errors = 0
        self._crash_retries = 0
        self._delay_after_id = None
        self._delay_sec_left = 0

        self.workers_var = tk.StringVar(value="1")
        self.delay_min_var = tk.StringVar(value="0")
        self.auto_retry_var = tk.BooleanVar(value=True)
        self._build()
        self._bind_shortcuts()

    def is_running(self):
        return any(w.running for w in self._workers) or bool(self._delay_after_id)

    def force_stop_all(self):
        self._cancel_delay()
        for w in self._workers:
            w.kill()
            w.cleanup()

    def _bind_shortcuts(self):
        self.bind_all("<F5>", lambda e: self.winfo_exists() and self.btn_start["state"] == "normal" and self._start())
        self.bind_all("<Control-p>", lambda e: self.winfo_exists() and self._shortcut_pause())
        self.bind_all("<Control-l>", lambda e: self.winfo_exists() and self._clear_log())
        self.bind_all("<Escape>", lambda e: self.winfo_exists() and self._back())

    def _shortcut_pause(self):
        if self.btn_pause["state"] == "normal":
            self._pause()
        elif self.btn_resume["state"] == "normal":
            self._resume()

    def _build(self):
        t = self.t

        # ---- شريط العنوان ----
        bar = tk.Frame(self, bg=t["bg"])
        bar.pack(fill="x", padx=16, pady=(10, 4))
        flat_button(bar, "⬅  رجوع (Esc)", self._back, bg=t["card"], fg=t["fg"],
                    hover=t["pill"], border=t["border"], padx=12, pady=5, font=(UIFONT, 9, "bold")).pack(side="left")
        flat_button(bar, "🔍 فحص البيانات", self._audit_current, bg=t["card"], fg=t["accent"],
                    hover=t["pill"], border=t["border"], padx=10, pady=5, font=(UIFONT, 9, "bold")).pack(side="left", padx=6)
        tk.Label(bar, text=self.plugin["title"], bg=t["bg"], fg=t["fg"],
                 font=(UIFONT, 15, "bold"), anchor="e").pack(side="right", fill="x", expand=True)

        # ---- بطاقة الإعدادات (قابلة للطيّ) ----
        self.settings_outer = tk.Frame(self, bg=t["card"], highlightthickness=1,
                                       highlightbackground=t["border"])
        self.settings_outer.pack(fill="x", padx=16, pady=4)

        s_head = tk.Frame(self.settings_outer, bg=t["card"])
        s_head.pack(fill="x", padx=12, pady=7)
        tk.Label(s_head, text="⚙  الإعدادات", bg=t["card"], fg=t["fg"],
                 font=(UIFONT, 11, "bold"), anchor="e").pack(side="right")
        self.lbl_settings_summary = tk.Label(s_head, text="", bg=t["card"], fg=t["gold"],
                                             font=(UIFONT, 9), anchor="e")
        self.lbl_settings_summary.pack(side="right", padx=12)
        self.btn_toggle_settings = flat_button(
            s_head, "▾ طيّ", self._toggle_settings,
            bg=t["pill"], fg=t["fg"], hover=t["border"], padx=10, pady=3, font=(UIFONT, 8, "bold")
        )
        self.btn_toggle_settings.pack(side="left")

        self.settings_box = tk.Frame(self.settings_outer, bg=t["card"])
        self.settings_box.pack(fill="x", padx=12, pady=(0, 8))
        if self.plugin.get("self_dialogs"):
            tk.Label(self.settings_box, text="هذه الأتمتة تسأل عن إعداداتها بنوافذها الخاصة عند التشغيل.",
                     bg=t["card"], fg=t["muted"], anchor="e", font=(UIFONT, 10)).pack(fill="x")
        for spec in self.plugin.get("settings", []):
            self._build_row(self.settings_box, spec)
        self._apply_values(self.app.state_data.get("last", {}).get(self.plugin["id"], {}))
        self._refresh_conditional()
        if self.plugin.get("settings"):
            self._presets_bar(self.settings_box)

        # صف خيارات التشغيل المتقدمة (التوازي + التأجيل + التعافي)
        adv = tk.Frame(self.settings_box, bg=t["panel"], highlightthickness=1, highlightbackground=t["border"])
        adv.pack(fill="x", pady=(6, 0))
        if self._supports_parallel():
            tk.Label(adv, text="العمّال المتوازون:", bg=t["panel"], fg=t["fg"], font=(UIFONT, 8, "bold")).pack(side="right", padx=(8, 4), pady=4)
            ttk.Combobox(adv, textvariable=self.workers_var, values=["1", "2", "3"], state="readonly", width=4).pack(side="right", padx=2)
        tk.Label(adv, text="تأجيل البدء (دقائق):", bg=t["panel"], fg=t["fg"], font=(UIFONT, 8, "bold")).pack(side="right", padx=(12, 4), pady=4)
        tk.Entry(adv, textvariable=self.delay_min_var, width=5, justify="center", bg=t["card"], fg=t["fg"],
                 relief="flat", highlightthickness=1, highlightbackground=t["border"], font=(UIFONT, 8)).pack(side="right", padx=2)
        tk.Checkbutton(adv, text="إعادة محاولة تلقائية عند الانهيار (حتى 2)", variable=self.auto_retry_var,
                       bg=t["panel"], fg=t["fg"], selectcolor=t["card"], activebackground=t["panel"],
                       font=(UIFONT, 8)).pack(side="left", padx=8)

        # ---- أزرار التحكم + شريط المراحل ----
        ctl = tk.Frame(self, bg=t["bg"])
        ctl.pack(fill="x", padx=16, pady=(4, 4))
        self.btn_start = flat_button(ctl, "▶  ابدأ (F5)", self._start, bg=t["ok"], fg="#fff",
                                     hover=_shade(t["ok"], 0.88), padx=20, pady=8,
                                     font=(UIFONT, 10, "bold"))
        self.btn_pause = flat_button(ctl, "⏸  إيقاف مؤقت", self._pause, bg=t["card"], fg=t["fg"],
                                     hover=t["pill"], border=t["border"], padx=12, pady=8)
        self.btn_resume = flat_button(ctl, "▶  استئناف", self._resume, bg=t["card"], fg=t["fg"],
                                      hover=t["pill"], border=t["border"], padx=12, pady=8)
        self.btn_stop = flat_button(ctl, "⏹  إيقاف آمن", self._stop, bg=t["err"], fg="#fff",
                                    hover=_shade(t["err"], 0.88), padx=14, pady=8)
        self.btn_pause.configure(state="disabled")
        self.btn_resume.configure(state="disabled")
        self.btn_stop.configure(state="disabled")
        for b in (self.btn_start, self.btn_pause, self.btn_resume, self.btn_stop):
            b.pack(side="right", padx=4)
        if not self.plugin.get("supports_control"):
            self.btn_pause.configure(text="⏸  (غير مدعوم)")

        self.stepper = tk.Frame(ctl, bg=t["bg"])
        self.stepper.pack(side="left", padx=4)
        self._step_labels = []
        for st in ("① التجهيز", "② الجمع", "③ المعالجة", "④ الاكتمال"):
            lbl = tk.Label(self.stepper, text=st, bg=t["pill"], fg=t["muted"],
                           font=(UIFONT, 8, "bold"), padx=8, pady=4)
            lbl.pack(side="right", padx=2)
            self._step_labels.append(lbl)

        # ============ الداش بورد الاحترافي ============
        dash = tk.Frame(self, bg=t["card"], highlightthickness=1, highlightbackground=t["border"])
        dash.pack(fill="x", padx=16, pady=(2, 6))

        topbar = tk.Frame(dash, bg=t["card"])
        topbar.pack(fill="x", padx=16, pady=(10, 4))
        tk.Label(topbar, text="لوحة المتابعة الحيّة", bg=t["card"], fg=t["fg"],
                 font=(UIFONT, 12, "bold"), anchor="e").pack(side="right")

        self.lbl_spotlight = tk.Label(topbar, text="📍 بانتظار بدء التشغيل",
                                      bg=_mix(t["card"], t["gold"], 0.12), fg=t["gold"],
                                      font=(UIFONT, 9, "bold"), padx=10, pady=2)
        self.lbl_spotlight.pack(side="right", padx=12)

        self.state_dot = tk.Canvas(topbar, width=14, height=14, bg=t["card"], highlightthickness=0)
        self.state_dot.pack(side="left")
        self._dot_id = self.state_dot.create_oval(2, 2, 12, 12, fill=t["muted"], outline="")
        self.lbl_state = tk.Label(topbar, text="جاهز", bg=t["card"], fg=t["muted"],
                                  font=(UIFONT, 10, "bold"))
        self.lbl_state.pack(side="left", padx=6)

        body = tk.Frame(dash, bg=t["card"])
        body.pack(fill="x", padx=16, pady=(0, 6))

        ringwrap = tk.Frame(body, bg=t["card"])
        ringwrap.pack(side="right", padx=(8, 0))
        self.RING = 152
        self.ring = tk.Canvas(ringwrap, width=self.RING, height=self.RING,
                              bg=t["card"], highlightthickness=0)
        self.ring.pack()
        self.lbl_pct = tk.Label(ringwrap, text="0%", bg=t["card"], fg=t["ring"],
                                font=(UIFONT, 26, "bold"))
        self.lbl_pct.place(in_=self.ring, relx=0.5, rely=0.43, anchor="center")
        self.lbl_ring_sub = tk.Label(ringwrap, text="جاهز", bg=t["card"], fg=t["muted"],
                                     font=(UIFONT, 9))
        self.lbl_ring_sub.place(in_=self.ring, relx=0.5, rely=0.66, anchor="center")
        self._ring_angle = 0

        grid = tk.Frame(body, bg=t["card"])
        grid.pack(side="right", fill="both", expand=True, padx=(10, 12))
        self.tiles = {}
        specs = [("done", "نجح", t["ok"], "✓"), ("failed", "فشل", t["err"], "✕"),
                 ("remaining", "المتبقّي", t["accent"], "⏳"), ("skipped", "تنبيه/تخطّي", t["warn"], "!"),
                 ("total", "الإجمالي", t["ring"], "∑")]
        posn = [(0, 1), (0, 0), (1, 1), (1, 0), (2, 0, 2)]
        for (spec, pos) in zip(specs, posn):
            key, label, color, icon = spec
            tint = _mix(t["card"], color, 0.11)
            cell = tk.Frame(grid, bg=tint, highlightthickness=1, highlightbackground=_mix(t["card"], color, 0.28))
            if len(pos) == 3:
                cell.grid(row=pos[0], column=pos[1], columnspan=pos[2], sticky="nsew", padx=3, pady=3)
            else:
                cell.grid(row=pos[0], column=pos[1], sticky="nsew", padx=3, pady=3)
            line = tk.Frame(cell, bg=tint)
            line.pack(fill="x", padx=10, pady=(7, 0))
            tk.Label(line, text=label, bg=tint, fg=t["muted"], font=(UIFONT, 9)).pack(side="right")
            tk.Label(line, text=icon, bg=tint, fg=color, font=(UIFONT, 11, "bold")).pack(side="left")
            val = tk.Label(cell, text="0", bg=tint, fg=color, font=(UIFONT, 20, "bold"), anchor="e")
            val.pack(fill="x", padx=10, pady=(0, 7))
            self.tiles[key] = val
        for c in (0, 1):
            grid.grid_columnconfigure(c, weight=1, uniform="k")

        spark_box = tk.Frame(body, bg=t["panel"], highlightthickness=1, highlightbackground=t["border"])
        spark_box.pack(side="left", fill="y", padx=(0, 2), pady=3)
        tk.Label(spark_box, text="📈  سرعة الإنجاز (آخر 25)", bg=t["panel"], fg=t["muted"],
                 font=(UIFONT, 8, "bold"), anchor="e").pack(fill="x", padx=10, pady=(8, 2))
        self.SPARK_W, self.SPARK_H = 190, 82
        self.spark_canvas = tk.Canvas(spark_box, width=self.SPARK_W, height=self.SPARK_H,
                                      bg=t["panel"], highlightthickness=0)
        self.spark_canvas.pack(padx=8, pady=4)
        self.lbl_spark_stats = tk.Label(spark_box, text="متوسط: —  |  متبقٍّ: —",
                                        bg=t["panel"], fg=t["fg"], font=(UIFONT, 8, "bold"))
        self.lbl_spark_stats.pack(padx=8, pady=(2, 8))

        self.pbar = ttk.Progressbar(dash, maximum=100, value=0, style="HC.Horizontal.TProgressbar")
        self.pbar.pack(fill="x", padx=16, pady=(4, 4))
        self._indeterminate = False
        self.lbl_extra = tk.Label(dash, text="— بانتظار بدء التشغيل —", bg=t["card"],
                                  fg=t["muted"], font=(UIFONT, 9), anchor="e")
        self.lbl_extra.pack(fill="x", padx=16, pady=(0, 8))

        # شريط الملخص الختامي
        self.summary_bar = tk.Frame(dash, bg=_mix(t["card"], t["ok"], 0.14),
                                    highlightthickness=1, highlightbackground=t["ok"])
        self.lbl_summary = tk.Label(self.summary_bar, text="", bg=_mix(t["card"], t["ok"], 0.14),
                                    fg=t["fg"], font=(UIFONT, 9, "bold"), anchor="e")
        self.lbl_summary.pack(side="right", padx=10, pady=6)
        for text, cmd, col in (
            ("📂 فتح المخرجات", self._open_output_dir, t["ok"]),
            ("👁 معاينة", self._preview_output, t["accent"]),
            ("🩺 تشخيص الفشل", self._open_failures, t["err"]),
            ("📄 تقرير HTML", self._export_html, t["primary"]),
        ):
            flat_button(self.summary_bar, text, cmd, bg=col, fg="#fff",
                        hover=_shade(col, 0.88), padx=9, pady=4, font=(UIFONT, 8, "bold")).pack(side="left", padx=3, pady=4)

        self._draw_ring(0)
        self._draw_sparkline([])
        self._set_stage(0)
        self._anim()

        # ---- السجل الحيّ ----
        logcard = tk.Frame(self, bg=t["card"], highlightthickness=1, highlightbackground=t["border"])
        logcard.pack(fill="both", expand=True, padx=16, pady=(2, 10))

        lhead = tk.Frame(logcard, bg=t["card"])
        lhead.pack(fill="x", padx=12, pady=(8, 4))
        tk.Label(lhead, text="📜  السجل الحيّ", bg=t["card"], fg=t["fg"],
                 font=(UIFONT, 10, "bold"), anchor="e").pack(side="right")

        self._log_filter_btns = {}
        for key, label in (("all", "الكل"), ("ok", "✓ نجاح"), ("err", "✕ أخطاء/تحذيرات")):
            b = flat_button(lhead, label, lambda k=key: self._set_log_filter(k),
                            bg=t["panel"], fg=t["muted"], hover=t["pill"],
                            border=t["border"], font=(UIFONT, 8, "bold"), padx=8, pady=2)
            b.pack(side="right", padx=2)
            self._log_filter_btns[key] = b

        flat_button(lhead, "📂 السجلات", self._open_logs_dir, bg=t["panel"], fg=t["muted"],
                    hover=t["pill"], border=t["border"], font=(UIFONT, 8), padx=7, pady=2).pack(side="left", padx=2)
        flat_button(lhead, "🧹 مسح", self._clear_log, bg=t["panel"], fg=t["muted"],
                    hover=t["pill"], border=t["border"], font=(UIFONT, 8), padx=7, pady=2).pack(side="left", padx=2)
        flat_button(lhead, "💾 حفظ", self._save_log, bg=t["panel"], fg=t["muted"],
                    hover=t["pill"], border=t["border"], font=(UIFONT, 8), padx=7, pady=2).pack(side="left", padx=2)
        flat_button(lhead, "📋 نسخ", self._copy_log, bg=t["panel"], fg=t["muted"],
                    hover=t["pill"], border=t["border"], font=(UIFONT, 8), padx=7, pady=2).pack(side="left", padx=2)

        lsearch = tk.Entry(lhead, textvariable=self._log_search, width=15, justify="right",
                           bg=t["panel"], fg=t["fg"], insertbackground=t["fg"],
                           relief="flat", bd=0, highlightthickness=1, highlightbackground=t["border"],
                           font=(UIFONT, 8))
        lsearch.pack(side="left", padx=(4, 6), ipady=2)
        self._log_search.trace_add("write", lambda *a: self._rerender_log())

        logf = tk.Frame(logcard, bg=t["card"])
        logf.pack(fill="both", expand=True, padx=8, pady=(0, 8))
        self.log = tk.Text(logf, bg=t["logbg"], fg=t["logfg"], font=(MONO, 10),
                           wrap="word", height=8, state="disabled", relief="flat", bd=0,
                           padx=10, pady=8, insertbackground=t["logfg"])
        sb = ttk.Scrollbar(logf, command=self.log.yview)
        self.log.configure(yscrollcommand=sb.set)
        sb.pack(side="right", fill="y")
        self.log.pack(side="right", fill="both", expand=True)
        for lvl, key in LEVEL_COLORS.items():
            self.log.tag_configure(lvl, foreground=self.t.get(key, self.t["logfg"]))
        self._set_log_filter("all")

        enable_clipboard(self)

    def _supports_parallel(self):
        return any(s.get("nargs") for s in self.plugin.get("settings", []))

    def _get_output_folder(self):
        vals = self._collect()
        for k in ("HERITAGE_OUTPUT", "output", "HERITAGE_FOLDER"):
            p = str(vals.get(k, "")).strip()
            if p and os.path.exists(p):
                return p
        return ""

    def _audit_current(self):
        open_auditor(self.app, self._get_output_folder())

    def _preview_output(self):
        f = self._get_output_folder()
        if not f or not os.path.isdir(f):
            self.app.toast("لم يُحدّد مجلد مخرجات صالح", "warn")
            return
        open_output_preview(self.app, f)

    def _open_failures(self):
        can_retry = any(s["name"] == "only_codes" for s in self.plugin.get("settings", []))
        retry_cb = self._retry_failed_codes if can_retry else None
        open_failure_inspector(self.app, self._failures, on_retry_codes=retry_cb)

    def _retry_failed_codes(self, codes):
        if "only_codes" in self.vars:
            if "scope" in self.vars:
                self.vars["scope"].set("أكواد محددة")
                self._refresh_conditional()
            self.vars["only_codes"].set(" ".join(codes))
            self._start()

    def _export_html(self):
        path = filedialog.asksaveasfilename(parent=self, defaultextension=".html",
                                            filetypes=[("HTML Report", "*.html")])
        if not path:
            return
        s = self._agg_stats()
        el = s["elapsed"]
        dur = f"{el // 60}د {el % 60}ث"
        export_html_report(
            path, self.plugin["title"], s, self._started_at or "—", dur,
            self._failures, [m for m, _ in self._log_entries],
        )
        self.app.toast("📄 تم تصدير تقرير HTML بنجاح", "ok")

    def _open_logs_dir(self):
        os.makedirs(LOGS_DIR, exist_ok=True)
        try:
            os.startfile(LOGS_DIR)
        except Exception:
            pass

    def _toggle_settings(self, force=None):
        want = (not self._settings_open) if force is None else bool(force)
        if want == self._settings_open:
            return
        self._settings_open = want
        if want:
            self.settings_box.pack(fill="x", padx=12, pady=(0, 8))
            self.btn_toggle_settings.configure(text="▾ طيّ")
            self.lbl_settings_summary.configure(text="")
        else:
            self.settings_box.pack_forget()
            self.btn_toggle_settings.configure(text="▸ تعديل الإعدادات")
            self.lbl_settings_summary.configure(text=self._settings_summary_text())

    def _settings_summary_text(self):
        parts = []
        vals = self._collect()
        for spec in self.plugin.get("settings", [])[:3]:
            v = str(vals.get(spec["name"], "")).strip()
            if v and v not in ("False", "0"):
                if len(v) > 22:
                    v = "…" + v[-20:]
                parts.append(v)
        return "  ·  ".join(parts)

    def _set_stage(self, active_idx, done_all=False):
        t = self.t
        running = any(w.running for w in self._workers)
        for i, lbl in enumerate(self._step_labels):
            if done_all or i < active_idx:
                lbl.configure(bg=_mix(t["card"], t["ok"], 0.18), fg=t["ok"])
            elif i == active_idx and running:
                lbl.configure(bg=_mix(t["card"], t["primary"], 0.22), fg=t["primary"])
            else:
                lbl.configure(bg=t["pill"], fg=t["muted"])

    def _build_row(self, parent, spec):
        t = self.t
        name, typ = spec["name"], spec["type"]
        row = tk.Frame(parent, bg=t["card"])
        row.pack(fill="x", pady=3)
        lbl = tk.Label(row, text=spec["label"], bg=t["card"], fg=t["fg"], width=28,
                       anchor="e", justify="right", font=(UIFONT, 9))
        lbl.pack(side="right")
        if typ == "bool":
            var = tk.BooleanVar(value=spec.get("default", False))
            w = tk.Checkbutton(row, variable=var, bg=t["card"], activebackground=t["card"],
                               selectcolor=t["panel"])
        elif typ == "choice":
            var = tk.StringVar(value=spec.get("default", spec["choices"][0]))
            w = ttk.Combobox(row, textvariable=var, values=spec["choices"], state="readonly", width=26)
            var.trace_add("write", lambda *a: self._refresh_conditional())
        elif typ == "textarea":
            var = tk.Text(row, height=3, width=28, relief="flat", bd=0,
                          bg=t["panel"], fg=t["fg"], insertbackground=t["fg"],
                          highlightthickness=1, highlightbackground=t["border"])
            w = var
        elif typ in ("folder", "savefile", "openfile"):
            var = tk.StringVar()
            inner = tk.Frame(row, bg=t["card"])
            tk.Entry(inner, textvariable=var, width=22, justify="right", relief="flat", bd=0,
                     bg=t["panel"], fg=t["fg"], insertbackground=t["fg"],
                     highlightthickness=1, highlightbackground=t["border"],
                     font=(UIFONT, 9)).pack(side="right", ipady=3)
            flat_button(inner, "…", lambda s=spec, v=var: self._pick(s, v),
                        bg=t["primary"], fg="#fff", hover=t["primaryd"],
                        padx=10, pady=3).pack(side="right", padx=4)
            w = inner
        else:
            var = tk.StringVar(value=str(spec.get("default", "")))
            w = tk.Entry(row, textvariable=var, width=28, justify="right", relief="flat", bd=0,
                         bg=t["panel"], fg=t["fg"], insertbackground=t["fg"],
                         highlightthickness=1, highlightbackground=t["border"], font=(UIFONT, 9))
        w.pack(side="right", padx=8, ipady=2)
        self.vars[name] = var
        self.rows[name] = row

    def _pick(self, spec, var):
        if spec["type"] == "folder":
            v = filedialog.askdirectory(parent=self)
        elif spec["type"] == "openfile":
            v = filedialog.askopenfilename(parent=self,
                                           filetypes=[("Excel", "*.xlsx *.xls"), ("الكل", "*.*")])
        else:
            v = filedialog.asksaveasfilename(parent=self, defaultextension=".xlsx",
                                             filetypes=[("Excel", "*.xlsx")])
        if v:
            var.set(v)

    def _value(self, name):
        v = self.vars[name]
        return v.get("1.0", "end").strip() if isinstance(v, tk.Text) else v.get()

    def _collect(self):
        return {n: self._value(n) for n in self.vars}

    def _apply_values(self, values):
        for n, val in (values or {}).items():
            var = self.vars.get(n)
            if var is None:
                continue
            try:
                if isinstance(var, tk.Text):
                    var.delete("1.0", "end"); var.insert("1.0", val)
                elif isinstance(var, tk.BooleanVar):
                    var.set(bool(val))
                else:
                    var.set(val)
            except Exception:
                pass

    def _refresh_conditional(self):
        for spec in self.plugin.get("settings", []):
            cond = spec.get("when")
            if not cond:
                continue
            show = self._value(cond["field"]) in cond["equals"]
            row = self.rows[spec["name"]]
            row.pack(fill="x", pady=3) if show else row.pack_forget()

    def _presets_bar(self, parent):
        t = self.t
        bar = tk.Frame(parent, bg=t["card"])
        bar.pack(fill="x", pady=(6, 0))
        tk.Label(bar, text="إعداد محفوظ:", bg=t["card"], fg=t["muted"],
                 anchor="e", font=(UIFONT, 9)).pack(side="right")
        self._preset_var = tk.StringVar()
        names = sorted(self.app.state_data.get("presets", {}).get(self.plugin["id"], {}).keys())
        self._preset_cb = ttk.Combobox(bar, textvariable=self._preset_var, values=names,
                                       state="readonly", width=15)
        self._preset_cb.pack(side="right", padx=4)
        for lbl, cmd in (("حمّل", self._load_preset), ("احفظ", self._save_preset),
                         ("🗑 حذف", self._del_preset), ("↺ افتراضي", self._reset_defaults)):
            flat_button(bar, lbl, cmd, bg=t["panel"], fg=t["fg"],
                        hover=t["pill"], border=t["border"], padx=8, pady=3, font=(UIFONT, 8)).pack(side="right", padx=2)

    def _load_preset(self):
        p = self.app.state_data.get("presets", {}).get(self.plugin["id"], {}).get(self._preset_var.get())
        if p:
            self._apply_values(p); self._refresh_conditional()
            self.app.toast(f"تم تحميل الإعداد: {self._preset_var.get()}", "info")

    def _save_preset(self):
        name = simpledialog.askstring("حفظ إعداد", "اسم الإعداد:", parent=self)
        if not name:
            return
        self.app.state_data.setdefault("presets", {}).setdefault(self.plugin["id"], {})[name] = self._collect()
        state_mod.save(self.app.state_data)
        self._preset_cb["values"] = sorted(self.app.state_data["presets"][self.plugin["id"]].keys())
        self._preset_var.set(name)
        self.app.toast(f"💾 تم حفظ الإعداد: {name}", "ok")

    def _del_preset(self):
        name = self._preset_var.get()
        if not name:
            return
        presets = self.app.state_data.get("presets", {}).get(self.plugin["id"], {})
        if name in presets:
            del presets[name]
            state_mod.save(self.app.state_data)
            self._preset_cb["values"] = sorted(presets.keys())
            self._preset_var.set("")
            self.app.toast(f"🗑 تم حذف الإعداد: {name}", "warn")

    def _reset_defaults(self):
        defs = {s["name"]: s.get("default", False if s["type"] == "bool" else "")
                for s in self.plugin.get("settings", [])}
        self._apply_values(defs)
        self._refresh_conditional()
        self.app.toast("↺ تمت استعادة الإعدادات الافتراضية", "info")

    # ---- السجل الذكي ----
    def _set_log_filter(self, key):
        t = self.t
        self._log_filter = key
        for k, b in self._log_filter_btns.items():
            if k == key:
                b.configure(bg=t["primary"], fg="#fff", highlightbackground=t["primary"])
                b._bg, b._hover = t["primary"], t["primaryd"]
            else:
                b.configure(bg=t["panel"], fg=t["muted"], highlightbackground=t["border"])
                b._bg, b._hover = t["panel"], t["pill"]
        self._rerender_log()

    def _matches_log_filter(self, msg, level):
        flt = self._log_filter
        if flt == "ok" and level != "ok":
            return False
        if flt == "err" and level not in ("error", "fail", "warn"):
            return False
        q = self._log_search.get().strip().lower()
        if q and q not in msg.lower():
            return False
        return True

    def _append_log(self, msg, level="info"):
        lvl = classify_log_level(msg, level)
        self._log_entries.append((msg, lvl))
        if len(self._log_entries) > 2500:
            self._log_entries = self._log_entries[-2000:]

        code = extract_building_code(msg)
        if lvl in ("error", "fail"):
            cat = classify_error_category(msg)
            self._failures.append({"code": code, "category": cat, "msg": msg})
            if code:
                self._building_rows.append({"code": code, "status": "failed", "detail": msg[:180]})
            if cat == "شبكة / سيرفر":
                self._consec_net_errors += 1
                if self._consec_net_errors == 5 and self.plugin.get("supports_control") and len(self._workers) == 1:
                    self._auto_heal_pause()
            else:
                self._consec_net_errors = 0
        elif lvl == "ok":
            self._consec_net_errors = 0
            if code:
                self._building_rows.append({"code": code, "status": "ok", "detail": msg[:180]})

        if not self._matches_log_filter(msg, lvl):
            return
        self.log.configure(state="normal")
        tag = lvl if lvl in LEVEL_COLORS else "info"
        self.log.insert("end", msg + "\n", tag)
        if int(self.log.index("end-1c").split(".")[0]) > 1500:
            self.log.delete("1.0", "500.0")
        self.log.see("end")
        self.log.configure(state="disabled")

    def _auto_heal_pause(self):
        self._append_log("🛡️ تعافي ذكي: رُصدت 5 أخطاء شبكة متتالية — تهدئة مؤقتة 15ث لتعافي السيرفر…", "warn")
        self.runner.pause()
        self.after(15000, lambda: self.winfo_exists() and self.runner.running and self.runner.resume())

    def _rerender_log(self):
        self.log.configure(state="normal")
        self.log.delete("1.0", "end")
        for msg, lvl in self._log_entries:
            if self._matches_log_filter(msg, lvl):
                tag = lvl if lvl in LEVEL_COLORS else "info"
                self.log.insert("end", msg + "\n", tag)
        self.log.see("end")
        self.log.configure(state="disabled")

    def _copy_log(self):
        txt = self.log.get("1.0", "end-1c")
        if not txt.strip():
            return
        self.clipboard_clear()
        self.clipboard_append(txt)
        self.app.toast("📋 تم نسخ السجل للحافظة", "ok")

    def _save_log(self):
        txt = self.log.get("1.0", "end-1c")
        if not txt.strip():
            return
        path = filedialog.asksaveasfilename(parent=self, defaultextension=".txt",
                                            filetypes=[("Text", "*.txt"), ("Log", "*.log")])
        if path:
            with open(path, "w", encoding="utf-8") as f:
                f.write(txt)
            self.app.toast("💾 تم حفظ السجل بنجاح", "ok")

    def _clear_log(self):
        self._log_entries.clear()
        self.log.configure(state="normal")
        self.log.delete("1.0", "end")
        self.log.configure(state="disabled")

    def _open_output_dir(self):
        f = self._get_output_folder()
        if f and os.path.isdir(f):
            try:
                os.startfile(f)
            except Exception:
                pass
        else:
            self.app.toast("لم يُحدّد مجلد مخرجات صالح", "warn")

    # ---- التشغيل والتحكم (مع التأجيل والتوازي) ----
    def _cancel_delay(self):
        if self._delay_after_id:
            try:
                self.after_cancel(self._delay_after_id)
            except Exception:
                pass
            self._delay_after_id = None

    def _start(self):
        self._cancel_delay()
        try:
            delay_min = max(0, int(float(self.delay_min_var.get().strip() or "0")))
        except Exception:
            delay_min = 0

        if delay_min > 0:
            self._delay_sec_left = delay_min * 60
            self.btn_start.configure(state="disabled")
            self.btn_stop.configure(state="normal")
            self._tick_delay()
            return
        self._launch_now(is_retry=False)

    def _tick_delay(self):
        if self._delay_sec_left <= 0:
            self._delay_after_id = None
            self._launch_now(is_retry=False)
            return
        m, s = divmod(self._delay_sec_left, 60)
        self.lbl_state.configure(text=f"⏳ يبدأ بعد {m:02d}:{s:02d}", fg=self.t["gold"])
        self._delay_sec_left -= 1
        self._delay_after_id = self.after(1000, self._tick_delay)

    def _build_worker_cmds(self):
        vals = self._collect()
        if self.app._cmd_override:
            return [self.app._cmd_override]

        # التحقق المسبق من وجود المسارات المطلوبة
        for spec in self.plugin.get("settings", []):
            if spec["type"] in ("folder", "openfile") and spec.get("required"):
                p = str(vals.get(spec["name"], "")).strip()
                if p and not os.path.exists(p):
                    raise ValueError(f"المسار غير موجود على القرص: {p}")

        n_workers = int(self.workers_var.get() or "1")
        if n_workers > 1 and self._supports_parallel():
            # البحث عن حقل nargs مرئي به أكثر من عنصر
            for spec in self.plugin.get("settings", []):
                if spec.get("nargs"):
                    raw = str(vals.get(spec["name"], "")).strip()
                    chunks = split_items_for_workers(raw, n_workers)
                    if len(chunks) > 1:
                        cmds = []
                        for ch in chunks:
                            v_copy = dict(vals)
                            v_copy[spec["name"]] = ch
                            cmds.append(build_command(self.plugin, v_copy, self.app.creds(), SCRIPTS))
                        return cmds
        return [build_command(self.plugin, vals, self.app.creds(), SCRIPTS)]

    def _launch_now(self, is_retry=False):
        self.app.state_data.setdefault("last", {})[self.plugin["id"]] = self._collect()
        self.app.state_data["username"] = self.app.creds()[0]
        state_mod.save(self.app.state_data)

        try:
            cmds = self._build_worker_cmds()
        except ValueError as exc:
            messagebox.showerror("إعداد ناقص", str(exc), parent=self)
            self.btn_start.configure(state="normal")
            self.btn_stop.configure(state="disabled")
            return

        if not is_retry:
            self._failures = []
            self._building_rows = []
            self._consec_net_errors = 0
            self._crash_retries = 0
            self._started_at = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            self.summary_bar.pack_forget()
            if self.plugin.get("settings"):
                self._toggle_settings(force=False)

        cwd = SCRIPTS if self.plugin.get("cwd_scripts") else HERE
        if len(cmds) == 1:
            self._workers = [self.runner]
            self._append_log("▶ بدء التشغيل…", "info")
            cmd0, env0 = cmds[0]
            self.runner.start(cmd0, cwd=cwd, env_extra=env0)
        else:
            # تشغيل متوازٍ لعدّة عمّال
            self._workers = [self.runner] + [AutomationRunner() for _ in range(len(cmds) - 1)]
            self._append_log(f"⚡ بدء التشغيل المتوازي عبر {len(cmds)} عمّال…", "info")
            for idx, (w, (cmd, env)) in enumerate(zip(self._workers, cmds), start=1):
                w.start(cmd, cwd=cwd, env_extra=env)
                self._append_log(f"  • العامل #{idx} انطلق", "info")

        set_keep_awake(True)
        self.btn_start.configure(state="disabled")
        self.btn_stop.configure(state="normal")
        if self.plugin.get("supports_control"):
            self.btn_pause.configure(state="normal")
        self._polling = True
        self._poll()

    def _pause(self):
        for w in self._workers:
            w.pause()
        self.btn_pause.configure(state="disabled")
        self.btn_resume.configure(state="normal")

    def _resume(self):
        for w in self._workers:
            w.resume()
        self.btn_resume.configure(state="disabled")
        self.btn_pause.configure(state="normal")

    def _stop(self):
        if self._delay_after_id:
            self._cancel_delay()
            self.btn_start.configure(state="normal")
            self.btn_stop.configure(state="disabled")
            self.lbl_state.configure(text="أُلغي التأجيل", fg=self.t["muted"])
            return
        if not self.plugin.get("supports_control"):
            if not messagebox.askyesno("إيقاف", "هذه الأتمتة لا تدعم الإيقاف الآمن — سيُغلق التشغيل. متابعة؟", parent=self):
                return
            for w in self._workers:
                w.kill()
        else:
            for w in self._workers:
                w.stop()
        self.btn_stop.configure(state="disabled")
        self.lbl_state.configure(text="⏹ جاري الإيقاف الآمن…")

    def _poll(self):
        if not self._polling:
            return
        last_exit = None
        for idx, w in enumerate(self._workers):
            prefix = f"[W{idx+1}] " if len(self._workers) > 1 else ""
            for ev in w.drain():
                if ev["type"] == "log":
                    self._append_log(prefix + ev["msg"], ev.get("level", "info"))
                elif ev["type"] == "exit":
                    last_exit = ev
        self._update_monitor()
        if any(w.running for w in self._workers):
            self.after(150, self._poll)
        else:
            self._polling = False
            self._on_finish(last_exit or {"state": "finished", "code": 0})

    def _agg_stats(self):
        if len(self._workers) == 1:
            return dict(self.runner.stats)
        tot = sum(w.stats["total"] for w in self._workers)
        dn = sum(w.stats["done"] for w in self._workers)
        fl = sum(w.stats["failed"] for w in self._workers)
        sk = sum(w.stats["skipped"] for w in self._workers)
        el = max((w.stats["elapsed"] for w in self._workers), default=0)
        avgs = [w.stats["avg"] for w in self._workers if w.stats["avg"] > 0]
        avg = (sum(avgs) / len(avgs)) if avgs else 0.0
        pct = ((dn + fl + sk) / tot * 100.0) if tot else 0.0
        cur = " | ".join(w.stats["current"] for w in self._workers if w.stats["current"])
        st = "running" if any(w.running for w in self._workers) else self.runner.stats["state"]
        return {"total": tot, "done": dn, "failed": fl, "skipped": sk,
                "current": cur, "percent": pct, "avg": avg, "elapsed": el, "state": st}

    def _agg_remaining(self):
        return sum(w.remaining() for w in self._workers)

    def _draw_ring(self, pct, spin_angle=None):
        try:
            c = self.ring
        except Exception:
            return
        t = self.t
        img = render_progress_ring(
            self.RING, pct, t["card"], t["ringtrack"], t["ring"], t["ring_end"],
            spin_angle=spin_angle, width=14,
        )
        c.delete("all")
        if img is not None:
            self._ring_img = img
            c.create_image(0, 0, anchor="nw", image=img)
            return
        W = 14
        m = W / 2 + 3
        R = self.RING
        box = (m, m, R - m, R - m)
        c.create_arc(*box, start=0, extent=359.9, style="arc", width=W, outline=t["ringtrack"])
        if spin_angle is not None:
            c.create_arc(*box, start=spin_angle, extent=-90, style="arc", width=W, outline=t["ring"])
        else:
            ext = -(max(0.0, min(100.0, pct)) / 100.0 * 360.0)
            if ext:
                c.create_arc(*box, start=90, extent=ext, style="arc", width=W, outline=t["ring"])

    def _draw_sparkline(self, site_times):
        try:
            c = self.spark_canvas
        except Exception:
            return
        t = self.t
        vals = list(site_times or [])[-25:]
        img = render_sparkline(self.SPARK_W, self.SPARK_H, vals, t["panel"], t["accent"], t["border"])
        c.delete("all")
        if img is not None:
            self._spark_img = img
            c.create_image(0, 0, anchor="nw", image=img)

    def _anim(self):
        if not self.winfo_exists():
            return
        self._ring_angle = (self._ring_angle + 11) % 360
        running = any(w.running for w in self._workers)
        s = self._agg_stats()
        collecting = running and s.get("total", 0) == 0
        try:
            self._pulse = getattr(self, "_pulse", 0) + 1
            base = getattr(self, "_state_color", self.t["muted"])
            if running:
                k = 0.75 + 0.25 * (0.5 + 0.5 * math.sin(self._pulse / 3.0))
                self.state_dot.itemconfigure(self._dot_id, fill=_shade(base, k))
            else:
                self.state_dot.itemconfigure(self._dot_id, fill=base)
        except Exception:
            pass
        if collecting:
            self._draw_ring(0, spin_angle=self._ring_angle)
        self.after(90, self._anim)

    def _update_monitor(self):
        t = self.t
        s = self._agg_stats()
        rem = self._agg_remaining()
        running = any(w.running for w in self._workers)
        collecting = running and s["total"] == 0 and s["state"] == "running"

        if collecting and not self._indeterminate:
            self.pbar.configure(mode="indeterminate"); self.pbar.start(16); self._indeterminate = True
        elif not collecting and self._indeterminate:
            self.pbar.stop(); self.pbar.configure(mode="determinate"); self._indeterminate = False

        if not collecting:
            self.pbar.configure(value=s["percent"])
            self.lbl_pct.configure(text=f"{s['percent']:.0f}%")
            self._draw_ring(s["percent"])
            self.lbl_ring_sub.configure(text=f"{s['done']+s['failed']+s['skipped']:,} / {s['total']:,}"
                                        if s["total"] else "—")
        else:
            self.lbl_pct.configure(text="…")
            self.lbl_ring_sub.configure(text="تحضير")

        vals = {"total": s["total"], "done": s["done"], "failed": s["failed"],
                "skipped": s["skipped"], "remaining": rem}
        for k, lbl in self.tiles.items():
            lbl.configure(text=f"{vals[k]:,}")

        def fmt(x):
            x = int(x)
            h, rem2 = divmod(x, 3600)
            m, sec = divmod(rem2, 60)
            return f"{h}:{m:02d}:{sec:02d}" if h else f"{m}:{sec:02d}"

        el = s["elapsed"]
        eta = int(s["avg"] * rem / max(1, len(self._workers))) if (s["avg"] and rem) else 0
        self._draw_sparkline(self.runner._site_times)
        self.lbl_spark_stats.configure(
            text=f"متوسط: {s['avg']:.1f}ث  |  متبقٍّ ≈ {fmt(eta)}" if s["avg"] else "متوسط: —  |  متبقٍّ: —"
        )

        if collecting:
            self.lbl_spotlight.configure(text="⏳ جاري تسجيل الدخول وجمع الروابط…")
            self.lbl_extra.configure(text="⏳ جاري جمع روابط المواقع… اللوحة تبدأ بالتحرّك بعد انتهاء الجمع")
            self._set_stage(1)
        else:
            cur = s["current"] or "—"
            self.lbl_spotlight.configure(text=f"📍 الحالي: {cur}")
            self.lbl_extra.configure(
                text=f"📍 {cur}      ⏱ متوسط: {s['avg']:.1f}ث      "
                     f"⏲ مضى: {fmt(el)}      ⏳ متبقٍّ ≈ {fmt(eta)}")
            if s["state"] == "finished":
                self._set_stage(3, done_all=True)
            elif running:
                self._set_stage(2)

        states = {"running": ("شغّال", t["ok"]), "paused": ("متوقّف مؤقتاً", t["warn"]),
                  "stopping": ("جاري الإيقاف", t["warn"]), "stopped": ("أُوقف", t["err"]),
                  "finished": ("انتهى ✅", t["ok"]), "idle": ("جاهز", t["muted"])}
        if collecting:
            txt, col = "جاري التحضير…", t["accent"]
        else:
            txt, col = states.get(s["state"], (s["state"], t["muted"]))
        self._state_color = col
        self.lbl_state.configure(text=txt, fg=col)
        self.lbl_ring_sub.configure(fg=col if collecting else t["muted"])

    def _on_finish(self, ev):
        set_keep_awake(False)
        self._update_monitor()

        # إعادة المحاولة التلقائية عند الانهيار غير المتوقّع
        rc = ev.get("code", 0)
        if (rc not in (0, None) and ev.get("state") != "stopped"
                and self.auto_retry_var.get() and self._crash_retries < 2
                and not self.app._cmd_override):
            self._crash_retries += 1
            self._append_log(f"🔄 انقطاع غير متوقّع (code={rc}) — إعادة التشغيل تلقائياً ({self._crash_retries}/2)…", "warn")
            for w in self._workers:
                w.cleanup()
            self.after(2500, lambda: self.winfo_exists() and self._launch_now(is_retry=True))
            return

        self.btn_start.configure(state="normal")
        for b in (self.btn_pause, self.btn_resume, self.btn_stop):
            b.configure(state="disabled")

        s = self._agg_stats()
        ok_end = ev["state"] == "finished"
        msg = "✅ انتهى التشغيل بنجاح" if ok_end else "⏹ تم الإيقاف — التقدّم محفوظ ويمكن الاستئناف"
        self._append_log(msg, "ok" if ok_end else "warn")

        # أرشفة تلقائية للسجل وحفظ الجلسة في SQLite
        self._archive_session_log()
        db_mod.record_session(
            self.plugin["id"], self.plugin["title"],
            self._started_at or datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            ev["state"], s, self._building_rows,
        )

        self.lbl_summary.configure(
            text=f"{'🎉 اكتمل' if ok_end else '⏹ أُوقف'}:  "
                 f"نجح {s['done']:,}  ·  فشل {s['failed']:,}  ·  المتبقّي {self._agg_remaining():,}"
        )
        self.summary_bar.pack(fill="x", padx=16, pady=(0, 10))
        self.app.toast(msg, "ok" if ok_end else "warn", duration_ms=3500)
        play_chime("ok" if ok_end else "warn", muted=self.app.muted)
        for w in self._workers:
            w.cleanup()

    def _archive_session_log(self):
        try:
            os.makedirs(LOGS_DIR, exist_ok=True)
            stamp = datetime.now().strftime("%Y-%m-%d_%H-%M-%S")
            path = os.path.join(LOGS_DIR, f"{stamp}_{self.plugin['id']}.log")
            with open(path, "w", encoding="utf-8") as f:
                f.write("\n".join(m for m, _ in self._log_entries))
        except Exception:
            pass

    def _back(self):
        if self.is_running():
            if not messagebox.askyesno("تشغيل جارٍ", "هناك تشغيل جارٍ. إيقافه والرجوع؟", parent=self):
                return
            self.force_stop_all()
        set_keep_awake(False)
        self._polling = False
        self.app.show_gallery()
