# -*- coding: utf-8 -*-
PLUGIN = {
    "id": "croqui", "order": 2,
    "title": "🗺️ الكروكي + الإحداثيات (X/Y) + المساحة",
    "desc": "يرفع صورة الكروكي ويكتب الإحداثيات والمساحة لمباني القرى داخل المجلد المختار. "
            "يبحث من «دليل المواقع» ويطابق برقم المبنى.",
    "help": "اختر المجلد الأب (جوّاه مجلد لكل قرية فيه Excel + صور باسم فيه رقم المبنى)، "
            "ورقم القرار اختياري. يعالج كل المباني، ويدعم الاستئناف (يتخطّى المكتمل ويعيد الفاشل). "
            "للتجربة: حُط نطاق في «الحد» مثل 2,3 أو 1:5. الداش بورد يتحرك وزر الإيقاف يعمل.",
    "script": "croqui.py", "cwd_scripts": True,
    "supports_control": True, "emits_progress": True,
    "settings": [
        {"name": "HERITAGE_FOLDER", "label": "مجلد القرى (الأب)", "type": "folder", "env": True, "required": True},
        {"name": "HERITAGE_DECISION", "label": "رقم قرار التسجيل (اختياري)", "type": "text", "env": True},
        {"name": "HERITAGE_RANGE", "label": "الحد/النطاق للتجربة (فاضي = الكل) — مثل 2,3 أو 1:5",
         "type": "text", "env": True},
    ],
}
