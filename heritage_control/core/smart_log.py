# -*- coding: utf-8 -*-
"""تصنيف ذكي لأسطر السجل، استخراج أكواد المباني، وتقسيم المهام للتشغيل المتوازي."""
import re

_CODE_RE = re.compile(r"\b(\d{4,7})\b")


def classify_log_level(msg, raw_level="info"):
    """يلوّن أسطر print() العادية تلقائياً بناءً على دلالاتها."""
    if raw_level and raw_level != "info":
        return raw_level
    low = msg.lower()
    if any(k in low for k in ("❌", "فشل", "خطأ", "error", "traceback", "exception", "failed")):
        return "error"
    if any(k in low for k in ("⚠", "تحذير", "تخطي", "تخطّي", "warn", "skip")):
        return "warn"
    if any(k in low for k in ("✅", "نجح", "تم الحفظ", "اكتمل", "انتهى", "success")):
        return "ok"
    return "info"


def classify_error_category(msg):
    """يصنّف سبب الفشل إلى فئة واضحة لتشخيص سريع."""
    low = msg.lower()
    if any(k in low for k in ("timeout", "timed out", "connection", "502", "503", "504", "network", "اتصال", "مهلة")):
        return "شبكة / سيرفر"
    if any(k in low for k in ("login", "session", "401", "403", "تسجيل الدخول", "جلسة", "كلمة المرور")):
        return "جلسة / دخول"
    if any(k in low for k in ("missing", "not found", "empty", "ناقص", "فارغ", "غير موجود", "لم يُعثر")):
        return "بيانات ناقصة"
    return "أخرى"


def extract_building_code(text):
    """يستخرج أول كود مبنى رقمي (4–7 أرقام) من النص إن وُجد."""
    m = _CODE_RE.search(str(text or ""))
    return m.group(1) if m else ""


def split_items_for_workers(raw_text, workers):
    """يقسّم قائمة أكواد/قرارات (مفصولة بمسافة أو سطر أو فاصلة) إلى N أجزاء متوازنة."""
    if workers <= 1:
        return [raw_text]
    parts = [p.strip() for p in re.split(r"[\s،,]+", str(raw_text or "").strip()) if p.strip()]
    if len(parts) <= 1:
        return [raw_text]
    buckets = [[] for _ in range(min(workers, len(parts)))]
    for i, item in enumerate(parts):
        buckets[i % len(buckets)].append(item)
    return [" ".join(b) for b in buckets if b]
