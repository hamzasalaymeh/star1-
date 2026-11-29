# -*- coding: utf-8 -*-
"""مدقّق البيانات الذكي قبل التشغيل + معاين المخرجات السريع."""
import os
import openpyxl


def audit_path(target_path):
    """يفحص مجلداً أو ملف Excel ويكشف المشاكل المحتملة قبل التشغيل.
    يرجّع dict: {files, rows, images, zero_images, errors:[...], warnings:[...]}.
    """
    res = {
        "files": 0, "rows": 0, "images": 0, "zero_images": 0,
        "errors": [], "warnings": [],
    }
    if not target_path or not os.path.exists(target_path):
        res["errors"].append(f"المسار غير موجود: {target_path}")
        return res

    excel_files = []
    if os.path.isfile(target_path):
        if target_path.lower().endswith((".xlsx", ".xlsm")):
            excel_files.append(target_path)
    else:
        for root, _, files in os.walk(target_path):
            for fn in files:
                fp = os.path.join(root, fn)
                low = fn.lower()
                if low.startswith("~$"):
                    continue
                if low.endswith((".xlsx", ".xlsm")):
                    excel_files.append(fp)
                elif low.endswith((".jpg", ".jpeg", ".png", ".webp", ".bmp")):
                    res["images"] += 1
                    try:
                        if os.path.getsize(fp) == 0:
                            res["zero_images"] += 1
                            res["errors"].append(f"صورة فارغة (0 بايت): {fp}")
                    except Exception:
                        pass

    res["files"] = len(excel_files)
    if not excel_files:
        res["warnings"].append("لم يُعثر على ملفات Excel (.xlsx) في هذا المسار.")
        return res

    for fp in excel_files:
        _audit_excel(fp, res)
    return res


def _audit_excel(fp, res):
    name = os.path.basename(fp)
    try:
        wb = openpyxl.load_workbook(fp, read_only=True, data_only=True)
        ws = wb.active
        rows = list(ws.iter_rows(values_only=True))
        wb.close()
    except Exception as exc:
        res["errors"].append(f"تعذّر فتح {name}: {exc}")
        return

    if len(rows) < 2:
        res["warnings"].append(f"ملف {name} فارغ أو بدون صفوف بيانات.")
        return

    headers = [str(h or "").strip() for h in rows[0]]
    data_rows = [r for r in rows[1:] if any(c is not None and str(c).strip() for c in r)]
    res["rows"] += len(data_rows)

    # البحث عن أعمدة الكود والإحداثيات
    code_idx = _find_col(headers, ("كود", "code", "id", "رقم المبنى"))
    lat_idx = _find_col(headers, ("lat", "y", "شمال", "عرض"))
    lon_idx = _find_col(headers, ("lon", "lng", "x", "شرق", "طول"))

    seen_codes = set()
    for r_num, row in enumerate(data_rows, start=2):
        if code_idx is not None and code_idx < len(row):
            code = str(row[code_idx] or "").strip()
            if not code:
                res["warnings"].append(f"{name} (صف {r_num}): كود مبنى فارغ")
            elif code in seen_codes:
                res["warnings"].append(f"{name} (صف {r_num}): كود مكرّر «{code}»")
            else:
                seen_codes.add(code)

        if lat_idx is not None and lat_idx < len(row):
            _check_coord(row[lat_idx], 15.0, 34.0, "خط العرض Y", name, r_num, res)
        if lon_idx is not None and lon_idx < len(row):
            _check_coord(row[lon_idx], 34.0, 56.5, "خط الطول X", name, r_num, res)


def _find_col(headers, keywords):
    for i, h in enumerate(headers):
        low = h.lower()
        if any(k in low for k in keywords):
            return i
    return None


def _check_coord(val, lo, hi, label, fname, row_num, res):
    if val is None or str(val).strip() == "":
        return
    try:
        num = float(str(val).strip())
        if not (lo <= num <= hi):
            res["warnings"].append(f"{fname} (صف {row_num}): {label} خارج النطاق المتوقع ({num})")
    except Exception:
        res["errors"].append(f"{fname} (صف {row_num}): {label} قيمة غير رقمية «{val}»")


def preview_output_folder(folder):
    """يعاين مجلد المخرجات: يعدّ ملفات PDF/الصور/Excel ويعرض أول 15 صفاً من أحدث Excel."""
    out = {"pdf": 0, "images": 0, "excel": 0, "latest_excel": None, "headers": [], "rows": []}
    if not folder or not os.path.isdir(folder):
        return out

    excels = []
    for root, _, files in os.walk(folder):
        for fn in files:
            low = fn.lower()
            fp = os.path.join(root, fn)
            if low.endswith(".pdf"):
                out["pdf"] += 1
            elif low.endswith((".jpg", ".jpeg", ".png", ".webp")):
                out["images"] += 1
            elif low.endswith((".xlsx", ".xlsm")) and not low.startswith("~$"):
                out["excel"] += 1
                try:
                    excels.append((os.path.getmtime(fp), fp))
                except Exception:
                    pass

    if excels:
        excels.sort(reverse=True)
        latest = excels[0][1]
        out["latest_excel"] = os.path.basename(latest)
        try:
            wb = openpyxl.load_workbook(latest, read_only=True, data_only=True)
            ws = wb.active
            for idx, r in enumerate(ws.iter_rows(values_only=True)):
                vals = [str(c if c is not None else "") for c in r[:8]]
                if idx == 0:
                    out["headers"] = vals
                elif idx <= 15:
                    out["rows"].append(vals)
                else:
                    break
            wb.close()
        except Exception:
            pass
    return out
