# -*- coding: utf-8 -*-
"""توليد أيقونة البرنامج (assets/icon.ico) بشكل برمجي عالي الدقة."""
import os

try:
    from PIL import Image, ImageDraw
    HAS_PIL = True
except Exception:
    HAS_PIL = False


def ensure_icon(assets_dir):
    """ينشئ assets/icon.ico إذا لم يكن موجوداً ويرجّع مساره أو None."""
    os.makedirs(assets_dir, exist_ok=True)
    ico_path = os.path.join(assets_dir, "icon.ico")
    if os.path.exists(ico_path):
        return ico_path
    if not HAS_PIL:
        return None

    size = 256
    img = Image.new("RGBA", (size, size), (0, 0, 0, 0))
    d = ImageDraw.Draw(img, "RGBA")

    # خلفية دائرية/مربعة بحواف ناعمة بلون كحلي داكن
    d.rounded_rectangle((10, 10, size - 10, size - 10), radius=54, fill=(15, 23, 42, 255),
                        outline=(245, 158, 11, 255), width=8)

    # معيّن تراثي ذهبي في المنتصف
    cx = cy = size // 2
    d.polygon([(cx, 44), (size - 44, cy), (cx, size - 44), (44, cy)],
              outline=(245, 158, 11, 230), width=10)

    # رمز معماري داخلي (أعمدة + قبة نيلية/زمردية)
    d.chord((cx - 44, cy - 52, cx + 44, cy + 20), start=180, end=360, fill=(99, 102, 241, 255))
    d.rectangle((cx - 44, cy - 16, cx + 44, cy + 38), fill=(16, 185, 129, 255))
    d.rectangle((cx - 14, cy + 4, cx + 14, cy + 38), fill=(15, 23, 42, 255))

    img.save(ico_path, format="ICO", sizes=[(16, 16), (32, 32), (48, 48), (64, 64), (128, 128), (256, 256)])
    return ico_path
