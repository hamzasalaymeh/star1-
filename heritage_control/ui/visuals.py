# -*- coding: utf-8 -*-
"""أدوات الإخراج البصري عالي الدقة (Pillow + Tkinter Canvas).

ترسم العناصر الرسومية بدقة مضاعفة (3x Supersampling) ثم تصغّرها بـ LANCZOS
للحصول على حواف ناعمة تماماً بدون تكسّر (Anti-aliasing)، مع fallback آمن
لـ Tkinter Canvas إذا لم تتوفّر Pillow.
"""
import math

try:
    from PIL import Image, ImageDraw, ImageTk
    HAS_PIL = True
except Exception:
    HAS_PIL = False


def _hex_to_rgba(hexc, alpha=255):
    hexc = (hexc or "#808080").lstrip("#")
    if len(hexc) == 3:
        hexc = "".join(c * 2 for c in hexc)
    if len(hexc) != 6:
        return (128, 128, 128, alpha)
    return (int(hexc[0:2], 16), int(hexc[2:4], 16), int(hexc[4:6], 16), alpha)


def _lerp_color(c1, c2, t):
    t = max(0.0, min(1.0, t))
    a = _hex_to_rgba(c1)
    b = _hex_to_rgba(c2)
    return (
        int(a[0] + (b[0] - a[0]) * t),
        int(a[1] + (b[1] - a[1]) * t),
        int(a[2] + (b[2] - a[2]) * t),
        255,
    )


def render_progress_ring(size, pct, bg_hex, track_hex, c_start, c_end,
                         spin_angle=None, width=14):
    """يرسم حلقة تقدّم دائرية متدرّجة ناعمة الحواف مع توهّج خفيف.
    يرجّع ImageTk.PhotoImage أو None إذا تعذّر."""
    if not HAS_PIL:
        return None
    scale = 3
    S = size * scale
    W = width * scale
    pad = int(W * 0.85)
    img = Image.new("RGBA", (S, S), _hex_to_rgba(bg_hex, 255))
    draw = ImageDraw.Draw(img, "RGBA")

    box = (pad, pad, S - pad, S - pad)
    # المسار الخلفي
    draw.arc(box, start=0, end=360, fill=_hex_to_rgba(track_hex, 255), width=W)

    if spin_angle is not None:
        # وضع التحضير: قوس يدور بتدرّج خفيف
        start_deg = -spin_angle
        seg = 95
        steps = 24
        for i in range(steps):
            t0 = i / steps
            t1 = (i + 1) / steps
            a0 = start_deg + t0 * seg
            a1 = start_deg + t1 * seg + 1.5
            col = _lerp_color(track_hex, c_start, 0.25 + 0.75 * t1)
            draw.arc(box, start=a0, end=a1, fill=col, width=W)
        # نقطة مضيئة في مقدمة القوس
        _draw_cap(draw, S, pad, W, start_deg + seg, c_start)
    else:
        pct = max(0.0, min(100.0, float(pct)))
        if pct > 0.3:
            total_deg = pct / 100.0 * 360.0
            # توهّج خارجي ناعم
            glow_col = _hex_to_rgba(c_end if pct > 75 else c_start, 36)
            glow_box = (pad - 3, pad - 3, S - pad + 3, S - pad + 3)
            draw.arc(glow_box, start=-90, end=-90 + total_deg, fill=glow_col, width=W + 10)

            # قوس متدرّج على مقاطع صغيرة
            steps = max(8, int(total_deg / 4))
            for i in range(steps):
                t0 = i / steps
                t1 = (i + 1) / steps
                a0 = -90.0 + t0 * total_deg
                a1 = -90.0 + t1 * total_deg + 1.2
                col = _lerp_color(c_start, c_end, t1)
                draw.arc(box, start=a0, end=a1, fill=col, width=W)

            # نهايات دائرية ناعمة
            _draw_cap(draw, S, pad, W, -90.0, _lerp_color(c_start, c_end, 0.0))
            _draw_cap(draw, S, pad, W, -90.0 + total_deg, _lerp_color(c_start, c_end, 1.0))

    img = img.resize((size, size), Image.LANCZOS)
    return ImageTk.PhotoImage(img)


def _draw_cap(draw, S, pad, W, angle_deg, color):
    if isinstance(color, str):
        color = _hex_to_rgba(color, 255)
    cx = cy = S / 2.0
    radius = (S - 2 * pad) / 2.0
    rad = math.radians(angle_deg)
    px = cx + radius * math.cos(rad)
    py = cy + radius * math.sin(rad)
    r = W / 2.0 - 0.5
    draw.ellipse((px - r, py - r, px + r, py + r), fill=color)


def render_sparkline(width, height, values, bg_hex, line_hex, grid_hex):
    """يرسم منحنى حيّ ناعم لسرعة المعالجة مع تعبئة شفافة تحت المنحنى."""
    if not HAS_PIL or width < 20 or height < 16:
        return None
    scale = 2
    W, H = width * scale, height * scale
    img = Image.new("RGBA", (W, H), _hex_to_rgba(bg_hex, 255))
    draw = ImageDraw.Draw(img, "RGBA")

    # خطوط شبكة أفقية خفيفة
    for frac in (0.25, 0.5, 0.75):
        y = int(H * frac)
        draw.line([(0, y), (W, y)], fill=_hex_to_rgba(grid_hex, 90), width=1)

    pts = list(values or [])
    if len(pts) < 2:
        # خط متقطع في المنتصف عند عدم وجود بيانات كافية
        y = H // 2
        draw.line([(8, y), (W - 8, y)], fill=_hex_to_rgba(grid_hex, 160), width=2)
        img = img.resize((width, height), Image.LANCZOS)
        return ImageTk.PhotoImage(img)

    mn = min(pts)
    mx = max(pts)
    span = (mx - mn) if (mx - mn) > 0.05 else 1.0
    pad_x = 8 * scale
    pad_y = 6 * scale
    usable_w = max(1, W - 2 * pad_x)
    usable_h = max(1, H - 2 * pad_y)

    coords = []
    n = len(pts)
    for i, v in enumerate(pts):
        x = pad_x + (i / (n - 1)) * usable_w
        norm = (v - mn) / span
        y = (H - pad_y) - norm * usable_h
        coords.append((x, y))

    # تعبئة شفافة تحت المنحنى
    poly = [(coords[0][0], H - 2)] + coords + [(coords[-1][0], H - 2)]
    draw.polygon(poly, fill=_hex_to_rgba(line_hex, 38))

    # الخط الرئيسي
    draw.line(coords, fill=_hex_to_rgba(line_hex, 235), width=2 * scale, joint="curve")

    # نقطة متوهّجة عند آخر قيمة
    lx, ly = coords[-1]
    r_outer = 4.5 * scale
    r_inner = 2.5 * scale
    draw.ellipse((lx - r_outer, ly - r_outer, lx + r_outer, ly + r_outer),
                 fill=_hex_to_rgba(line_hex, 70))
    draw.ellipse((lx - r_inner, ly - r_inner, lx + r_inner, ly + r_inner),
                 fill=_hex_to_rgba(line_hex, 255))

    img = img.resize((width, height), Image.LANCZOS)
    return ImageTk.PhotoImage(img)


def render_heritage_strip(width, height, bg_hex, c1, c2):
    """يرسم شريط زخرفة هندسية تراثية (مثلثات ومعيّنات متكررة) بدقة ناعمة."""
    if not HAS_PIL or width < 20 or height < 4:
        return None
    img = Image.new("RGBA", (width, height), _hex_to_rgba(bg_hex, 255))
    draw = ImageDraw.Draw(img, "RGBA")
    step = max(14, height * 2)
    mid_y = height / 2.0
    col1 = _hex_to_rgba(c1, 210)
    col2 = _hex_to_rgba(c2, 170)
    x = 0
    idx = 0
    while x < width + step:
        half = step / 2.0
        diamond = [(x, mid_y), (x + half, 1), (x + step, mid_y), (x + half, height - 1)]
        draw.polygon(diamond, fill=col1 if idx % 2 == 0 else col2)
        x += step + 2
        idx += 1
    return ImageTk.PhotoImage(img)
