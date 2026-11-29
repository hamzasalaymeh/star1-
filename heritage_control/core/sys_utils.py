# -*- coding: utf-8 -*-
"""أدوات نظام ويندوز والتقارير: منع السكون، تنبيه صوتي، تصدير HTML، وتنظيف المؤقتات."""
import os
import sys
import html
import glob
import tempfile
from datetime import datetime


def set_keep_awake(active):
    """يمنع دخول ويندوز في وضع السكون أثناء تشغيل الأتمتة."""
    if sys.platform != "win32":
        return
    try:
        import ctypes
        ES_CONTINUOUS = 0x80000000
        ES_SYSTEM_REQUIRED = 0x00000001
        flags = (ES_CONTINUOUS | ES_SYSTEM_REQUIRED) if active else ES_CONTINUOUS
        ctypes.windll.kernel32.SetThreadExecutionState(flags)
    except Exception:
        pass


def play_chime(kind="ok", muted=False):
    """تنبيه صوتي خفيف على ويندوز عند الانتهاء أو الخطأ."""
    if muted or sys.platform != "win32":
        return
    try:
        import winsound
        if kind == "ok":
            winsound.MessageBeep(winsound.MB_OK)
        elif kind == "err":
            winsound.MessageBeep(winsound.MB_ICONHAND)
        else:
            winsound.MessageBeep(winsound.MB_ICONEXCLAMATION)
    except Exception:
        pass


def cleanup_temp_controls():
    """يحذف أي ملفات تحكم مؤقتة قديمة (hc_ctrl_*.json) من مجلد temp."""
    removed = 0
    try:
        pattern = os.path.join(tempfile.gettempdir(), "hc_ctrl_*.json*")
        for p in glob.glob(pattern):
            try:
                os.remove(p)
                removed += 1
            except Exception:
                pass
    except Exception:
        pass
    return removed


def export_html_report(path, plugin_title, stats, started_str, duration_str, failures, log_tail):
    """يولّد تقرير جلسة HTML أنيق (RTL عربي) جاهز للطباعة أو المشاركة."""
    fail_rows = ""
    for f in failures[:200]:
        fail_rows += (
            f"<tr><td>{html.escape(str(f.get('code', '—')))}</td>"
            f"<td>{html.escape(str(f.get('category', 'أخرى')))}</td>"
            f"<td>{html.escape(str(f.get('msg', '')))}</td></tr>"
        )
    if not fail_rows:
        fail_rows = "<tr><td colspan='3' style='text-align:center;color:#10b981;'>لا توجد أخطاء مسجلة 🎉</td></tr>"

    tail_txt = html.escape("\n".join(log_tail[-80:]))
    doc = f"""<!DOCTYPE html>
<html lang="ar" dir="rtl">
<head>
<meta charset="utf-8">
<title>تقرير جلسة — {html.escape(plugin_title)}</title>
<style>
  body {{ font-family: 'Segoe UI', Tahoma, sans-serif; background:#0f172a; color:#f1f5f9; margin:0; padding:24px; }}
  .wrap {{ max-width:960px; margin:auto; background:#111827; border:1px solid #1f2937; border-radius:14px; padding:24px; }}
  h1 {{ margin:0 0 6px; font-size:22px; color:#f8fafc; }}
  .meta {{ color:#94a3b8; font-size:13px; margin-bottom:20px; }}
  .grid {{ display:grid; grid-template-columns:repeat(4,1fr); gap:12px; margin-bottom:22px; }}
  .card {{ background:#1e293b; border-radius:10px; padding:14px; border:1px solid #334155; }}
  .card .lbl {{ color:#94a3b8; font-size:12px; }}
  .card .val {{ font-size:26px; font-weight:700; margin-top:4px; }}
  table {{ width:100%; border-collapse:collapse; margin-top:10px; font-size:13px; }}
  th, td {{ border:1px solid #1f2937; padding:8px 10px; text-align:right; }}
  th {{ background:#1e293b; color:#f59e0b; }}
  pre {{ background:#05080f; color:#cbd5e1; padding:14px; border-radius:8px; overflow-x:auto; font-size:12px; direction:ltr; text-align:left; }}
</style>
</head>
<body>
<div class="wrap">
  <h1>🏛️ تقرير جلسة: {html.escape(plugin_title)}</h1>
  <div class="meta">تاريخ التشغيل: {html.escape(started_str)} &nbsp;|&nbsp; المدة: {html.escape(duration_str)} &nbsp;|&nbsp; الحالة: {html.escape(str(stats.get('state', '')))}</div>
  <div class="grid">
    <div class="card"><div class="lbl">الإجمالي</div><div class="val" style="color:#818cf8">{stats.get('total',0):,}</div></div>
    <div class="card"><div class="lbl">نجح</div><div class="val" style="color:#10b981">{stats.get('done',0):,}</div></div>
    <div class="card"><div class="lbl">فشل</div><div class="val" style="color:#fb7185">{stats.get('failed',0):,}</div></div>
    <div class="card"><div class="lbl">تخطّي/تنبيه</div><div class="val" style="color:#fbbf24">{stats.get('skipped',0):,}</div></div>
  </div>
  <h3>تفاصيل الإخفاقات ({len(failures)})</h3>
  <table><thead><tr><th>الكود</th><th>التصنيف</th><th>الرسالة</th></tr></thead><tbody>{fail_rows}</tbody></table>
  <h3>آخر سطور السجل</h3>
  <pre>{tail_txt}</pre>
</div>
</body>
</html>"""
    with open(path, "w", encoding="utf-8") as f:
        f.write(doc)
