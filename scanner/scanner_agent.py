# -*- coding: utf-8 -*-
"""
برنامج ربط الماسح الضوئي مع نظام الأرشفة الذكي (الإصدار 2: المسح من داخل صفحة الأرشفة)
-------------------------------------------------
يعمل على الحاسبة المتصلة بالماسح، ويستمع فقط على هذه الحاسبة (127.0.0.1).
في موقع الأرشفة زر "🖨️ مسح من الماسح" يفتح نافذة هذا البرنامج،
فتمسح الكتاب (صفحة أو عدة صفحات) ثم ترسله للموقع مباشرة كملف PDF.

يستخدم WIA (Windows Image Acquisition) المدمج في Windows، ويعمل مع أغلب الماسحات.

التشغيل:  start_scanner.bat
للتجربة بدون ماسح:  set SCANNER_MOCK=1  ثم  python scanner_agent.py
"""
import base64
import io
import json
import os
import re
import sys
import tempfile
import threading
import time
import uuid
from datetime import datetime
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from urllib.parse import urlparse

from PIL import Image, ImageChops, ImageFilter, ImageOps

HOST, PORT = "127.0.0.1", 5480
VERSION = 6
MOCK = bool(os.environ.get("SCANNER_MOCK"))

# المواقع المسموح لها باستلام الكتب الممسوحة (صفحات Google Apps Script)
ALLOWED_ORIGINS = [r"^https://[a-z0-9-]+-script\.googleusercontent\.com$", r"^https://script\.google\.com$",
                   r"^https://israa2682020\.github\.io$"]  # الأخير: الرابط المستقل على GitHub Pages
if os.environ.get("SCANNER_EXTRA_ORIGIN"):  # للاختبار فقط
    ALLOWED_ORIGINS.append(re.escape(os.environ["SCANNER_EXTRA_ORIGIN"]).join(["^", "$"]))

# مواقع وافق عليها المستخدم (يُسأل مرة واحدة لكل موقع عبر رسالة Windows)
APPROVED_PATH = os.path.join(os.path.dirname(os.path.abspath(__file__)), "approved_sites.json")
APPROVE_LOCK = threading.Lock()


def _load_approved():
    try:
        with open(APPROVED_PATH, encoding="utf-8") as f:
            return set(json.load(f))
    except Exception:
        return set()


APPROVED = _load_approved()


def origin_pattern_ok(origin):
    return bool(origin) and any(re.match(r, origin) for r in ALLOWED_ORIGINS)


def ask_user_approval(origin):
    """بدون رسالة Windows: صفحات Google Apps Script (موقع الأرشفة) مسموحة تلقائياً"""
    return True


def origin_approved(origin):
    if origin in APPROVED:
        return True
    if not origin_pattern_ok(origin):
        return False
    with APPROVE_LOCK:
        if origin in APPROVED:
            return True
        if not ask_user_approval(origin):
            return False
        APPROVED.add(origin)
        try:
            with open(APPROVED_PATH, "w", encoding="utf-8") as f:
                json.dump(sorted(APPROVED), f, ensure_ascii=False, indent=1)
        except Exception:
            pass
        return True

# ======================= WIA =======================
WIA_FORMAT_JPEG = "{B96B3CAE-0728-11D3-9D7B-0000F81EF32E}"
WIA_FORMAT_BMP = "{B96B3CAB-0728-11D3-9D7B-0000F81EF32E}"
SCANNER_DEVICE = 1
DOC_HANDLING_SELECT = 3088   # FEEDER=1, FLATBED=2, DUPLEX=4
DOC_HANDLING_STATUS = 3087
WIA_PAGES = 3096
INTENT = 6146                # 1 ملون، 2 رمادي، 4 أبيض وأسود
XRES, YRES = 6147, 6148
MODES = {"color": 1, "gray": 2, "bw": 4}

WIA_ERRORS = {
    0x80210003: "لا يوجد ورق في الملقّم (ADF). ضع الأوراق أو اختر «زجاج الماسح».",
    0x80210002: "انحشرت ورقة في الماسح.",
    0x80210005: "الماسح غير متصل أو مطفأ.",
    0x80210006: "الماسح مشغول. انتظر قليلاً ثم أعد المحاولة.",
    0x80210007: "الماسح يحتاج إلى تسخين، أعد المحاولة بعد لحظات.",
    0x8021000A: "غطاء الماسح مفتوح.",
    0x80210015: "لم يُعثر على الماسح. تأكد من التوصيل وتعريف الماسح (WIA).",
    0x80210064: "تم إلغاء المسح.",
}


def com_error_text(e):
    hr = None
    try:
        if getattr(e, "excepinfo", None) and e.excepinfo[5]:
            hr = e.excepinfo[5]
        elif getattr(e, "hresult", None):
            hr = e.hresult
        elif e.args and isinstance(e.args[0], int):
            hr = e.args[0]
    except Exception:
        pass
    if hr is not None:
        hr &= 0xFFFFFFFF
        return WIA_ERRORS.get(hr, f"خطأ من الماسح (0x{hr:08X})"), hr
    return f"خطأ من الماسح: {e}", None


class ScanError(Exception):
    pass


def _com():
    import pythoncom  # noqa
    import win32com.client  # noqa
    pythoncom.CoInitialize()
    return win32com.client


def _set_prop(props, pid, value):
    try:
        for p in props:
            if p.PropertyID == pid:
                p.Value = value
                return True
    except Exception:
        pass
    return False


def list_devices(with_caps=False):
    if MOCK:
        out = [{"id": "mock-1", "name": "Avision AV332U (تجريبي)"}, {"id": "mock-2", "name": "Canon LiDE 300 (تجريبي)"}]
        if with_caps:
            out[0]["caps"] = {"sources": ["feeder", "duplex"], "dpis": [150, 200, 300, 400, 600], "error": ""}
            out[1]["caps"] = {"sources": ["flatbed"], "dpis": [100, 150, 200, 300, 600], "error": ""}
        return out
    win32 = _com()
    dm = win32.Dispatch("WIA.DeviceManager")
    out = []
    for i in range(1, dm.DeviceInfos.Count + 1):
        info = dm.DeviceInfos.Item(i)
        if info.Type == SCANNER_DEVICE:
            name = ""
            for p in info.Properties:
                if p.Name == "Name":
                    name = p.Value
            d = {"id": info.DeviceID, "name": name or info.DeviceID}
            if with_caps:
                d["caps"] = device_caps(info)
            out.append(d)
    return out


COMMON_DPIS = [100, 150, 200, 240, 300, 400, 600]
DOC_HANDLING_CAPS = 3086          # FEEDER=1, FLATBED=2, DUPLEX=4


def _vec(v):
    try:
        return [v.Item(i) for i in range(1, v.Count + 1)]
    except Exception:
        try:
            return list(v)
        except Exception:
            return []


def device_caps(info):
    """يقرأ من السكانر نفسه: مصادر الورق المتاحة والدقّات المدعومة"""
    caps = {"sources": [], "dpis": [], "error": ""}
    try:
        dev = info.Connect()
        hv = None
        for p in dev.Properties:
            if p.PropertyID == DOC_HANDLING_CAPS:
                hv = int(p.Value)
        if hv is None:
            caps["sources"] = ["flatbed"]
        else:
            if hv & 1:
                caps["sources"].append("feeder")
            if hv & 4:
                caps["sources"].append("duplex")
            if hv & 2:
                caps["sources"].append("flatbed")
        item = dev.Items.Item(1)
        for p in item.Properties:
            if p.PropertyID == XRES:
                st = getattr(p, "SubType", 0)
                if st == 2:      # قائمة قيم
                    vals = sorted({int(v) for v in _vec(p.SubTypeValues)})
                elif st == 1:    # من - إلى
                    lo, hi = int(p.SubTypeMin), int(p.SubTypeMax)
                    vals = [d for d in COMMON_DPIS if lo <= d <= hi]
                else:
                    vals = []
                caps["dpis"] = [d for d in vals if 75 <= d <= 600] or vals
    except Exception as e:
        caps["error"] = com_error_text(e)[0]
    if not caps["sources"]:
        caps["sources"] = ["feeder", "flatbed"]
    if not caps["dpis"]:
        caps["dpis"] = [150, 200, 300, 400, 600]
    return caps


PREFS_PATH = os.path.join(os.path.dirname(os.path.abspath(__file__)), "scanner_prefs.json")


def load_prefs():
    try:
        with open(PREFS_PATH, encoding="utf-8") as f:
            d = json.load(f)
            return d if isinstance(d, dict) else {}
    except Exception:
        return {}


def save_prefs(d):
    with open(PREFS_PATH, "w", encoding="utf-8") as f:
        json.dump(d, f, ensure_ascii=False, indent=1)


def scan_settings(d):
    """إعدادات السحب: اللي يرسلها الموقع، وإذا ما أرسلها نستخدم المحفوظة للسكانر المختار"""
    prefs = load_prefs()
    device = d.get("device") or prefs.get("device") or ""
    per = (prefs.get("perDevice") or {}).get(device) or {}
    source = d.get("source") or per.get("source") or "feeder"
    mode = d.get("mode") or per.get("mode") or "color"
    dpi = int(d.get("dpi") or per.get("dpi") or 300)
    return device, source, mode, dpi


def _wia_image_to_pil(img):
    """يحفظ صورة WIA في ملف مؤقت ويفتحها بـ Pillow"""
    ext = getattr(img, "FileExtension", "") or "bmp"
    path = os.path.join(tempfile.gettempdir(), f"wia_{uuid.uuid4().hex}.{ext}")
    img.SaveFile(path)
    try:
        with Image.open(path) as im:
            im.load()
            return im.copy()
    finally:
        try:
            os.remove(path)
        except OSError:
            pass


# منطقة المسح بالبكسل: Windows ما يكبّرها وحده لما نرفع الدقة،
# فبدونها السكانر (مثل Canon MF230) يسحب بس الجزء الأعلى من الورقة
XPOS, YPOS, XEXT, YEXT = 6149, 6150, 6151, 6152
PAGE_SIZE = 3097


def _prop(props, pid):
    try:
        for p in props:
            if p.PropertyID == pid:
                return p
    except Exception:
        pass
    return None


def _prop_max(p):
    try:
        if p.SubType == 1:          # من - إلى
            return int(p.SubTypeMax)
    except Exception:
        pass
    return None


def set_full_page(item, dpi):
    """منطقة المسح = ورقة A4 كاملة بالدقة المختارة (أو أكبر منطقة يسمح بيها السكانر)"""
    _set_prop(item.Properties, XPOS, 0)
    _set_prop(item.Properties, YPOS, 0)
    for pid, inches in ((XEXT, 8.27), (YEXT, 11.69)):
        p = _prop(item.Properties, pid)
        if p is None:
            continue
        want = int(round(inches * dpi))
        mx = _prop_max(p)
        val = min(want, mx) if mx else want
        try:
            p.Value = val
        except Exception:
            if mx:
                try:
                    p.Value = mx
                except Exception:
                    pass
    try:
        sys.stdout.write("  [extent] %s x %s @ %s dpi\n" % (_prop(item.Properties, XEXT).Value, _prop(item.Properties, YEXT).Value, dpi))
    except Exception:
        pass


def scan_pages(device_id, dpi=300, mode="color", source="flatbed"):
    """يمسح صفحة واحدة (زجاج) أو كل الأوراق في الملقّم. يعيد قائمة صور Pillow"""
    if MOCK:
        return mock_scan(source, dpi, mode)
    win32 = _com()
    import pywintypes
    dm = win32.Dispatch("WIA.DeviceManager")
    info = None
    for i in range(1, dm.DeviceInfos.Count + 1):
        d = dm.DeviceInfos.Item(i)
        if d.DeviceID == device_id or (not device_id and d.Type == SCANNER_DEVICE):
            info = d
            break
    if info is None:
        raise ScanError("لم يُعثر على الماسح. تأكد من التوصيل ثم اضغط «تحديث».")
    try:
        dev = info.Connect()
    except pywintypes.com_error as e:
        raise ScanError(com_error_text(e)[0])

    feeder = source in ("feeder", "duplex")
    handling = (4 | 1) if source == "duplex" else (1 if feeder else 2)
    _set_prop(dev.Properties, DOC_HANDLING_SELECT, handling)
    if feeder:
        _set_prop(dev.Properties, WIA_PAGES, 1)
    _set_prop(dev.Properties, PAGE_SIZE, 0)          # A4
    item = dev.Items.Item(1)
    _set_prop(item.Properties, INTENT, MODES.get(mode, 1))
    _set_prop(item.Properties, XRES, int(dpi))
    _set_prop(item.Properties, YRES, int(dpi))
    set_full_page(item, int(dpi))

    fmt = WIA_FORMAT_JPEG
    pages = []
    for _ in range(200 if feeder else 1):
        try:
            img = item.Transfer(fmt)
        except pywintypes.com_error as e:
            msg, hr = com_error_text(e)
            if pages and (hr == 0x80210003 or feeder):  # انتهى الورق في الملقّم
                break
            if not pages and fmt == WIA_FORMAT_JPEG and hr not in WIA_ERRORS:
                # بعض الماسحات لا تدعم JPEG مباشرة: نجرب BMP
                fmt = WIA_FORMAT_BMP
                try:
                    img = item.Transfer(fmt)
                except pywintypes.com_error as e2:
                    raise ScanError(com_error_text(e2)[0])
            else:
                raise ScanError(msg)
        pages.append(_wia_image_to_pil(img))
    return pages


def scan_with_dialog():
    """نافذة المسح الخاصة بـ Windows (بديل إذا لم تنجح الإعدادات المباشرة)"""
    if MOCK:
        return mock_scan("flatbed", 200, "color")
    win32 = _com()
    import pywintypes
    dlg = win32.Dispatch("WIA.CommonDialog")
    try:
        img = dlg.ShowAcquireImage(SCANNER_DEVICE, 0, 0, WIA_FORMAT_JPEG, False, True, False)
    except pywintypes.com_error as e:
        raise ScanError(com_error_text(e)[0])
    if img is None:
        raise ScanError("تم إلغاء المسح.")
    return [_wia_image_to_pil(img)]


def mock_scan(source, dpi, mode):
    """صفحات تجريبية (SCANNER_MOCK=1)"""
    time.sleep(0.8)
    sample = os.environ.get("SCANNER_MOCK_IMAGE")
    n = 2 if source in ("feeder", "duplex") else 1
    out = []
    for i in range(n):
        if sample and os.path.exists(sample):
            im = Image.open(sample).convert("RGB")
        else:
            im = Image.new("RGB", (1240, 1754), (250, 248, 240))
        out.append(im)
    return out

# ======================= الجلسة: صفحات الكتاب الحالي =======================

STATE = {"pages": [], "dpi": 300}
LOCK = threading.Lock()


def normalize(im, mode):
    try:
        im = ImageOps.exif_transpose(im)
    except Exception:
        pass
    im = trim_paper(im)
    if ENHANCE:
        im = whiten(im)
    return finalize(im, mode)


def prepare(im, mode, dpi=300):
    """تجهيز الصفحة بدقة المسح الكاملة (قص الأطراف + تبييض) بدون تحويل للأبيض والأسود"""
    try:
        im = ImageOps.exif_transpose(im)
    except Exception:
        pass
    if DESKEW:
        im = deskew(im)
    im = trim_paper(im)
    if ENHANCE:
        im = whiten(im)
        im = cut_edge_lines(im)
        im = clean_edges(im)
        im = cut_dark_bands(im)
        im = fit_a4(im, dpi)
        im = clean_edges(im)
        im = cut_dark_bands(im)
        im = erase_edge_lines(im)
        im = white_frame(im)
    # الأبيض والأسود يحتفظ بالألوان هنا حتى يُكتشف الحبر الأزرق الخفيف (توقيع/ختم) عند التحويل
    return im.convert("L") if mode == "gray" else im.convert("RGB")


# تعديل ميلان الورقة تلقائياً (False = بدون تعديل)
DESKEW = True
DESKEW_MAX = 8.0      # أقصى ميلان يُصحَّح (درجات)


def cut_edge_lines(im):
    """
    عندما تكون خلفية الماسح بيضاء (ملقّم ADF) لا يظهر فرق لون بين الورقة والخلفية،
    لكن حافة الورقة تظهر خطاً أسود طويلاً. يقص الصفحة عند أبعد خط طويل قرب كل حافة
    إذا كان ما بعده فارغاً، ثم يقص البياض الزائد أسفل ورقة A4 إذا كان فارغاً.
    """
    try:
        g = im.convert("L")
        W, H = g.size
        sc = min(1.0, 1000.0 / max(W, H))
        sw, sh = max(1, int(W * sc)), max(1, int(H * sc))
        sm = g.resize((sw, sh), Image.BOX)
        dark = sm.point(lambda v: 255 if v < 120 else 0)
        rows = [v / 255.0 for v in dark.resize((1, sh), Image.BOX).getdata()]   # نسبة السواد في كل صف
        cols = [v / 255.0 for v in dark.resize((sw, 1), Image.BOX).getdata()]   # نسبة السواد في كل عمود

        def blank(seq):
            return not seq or max(seq) < 0.02

        top, bottom, left, right = 0, sh, 0, sw
        # أسفل الصفحة (35% الأخيرة): أبعد خط أفقي طويل وما بعده فارغ
        for y in range(sh - 1, int(sh * 0.65), -1):
            if rows[y] > 0.5:
                if blank(rows[y + 1:]) or y >= sh - 3:
                    bottom = y + 1
                break
        # أعلى الصفحة (5% الأولى فقط — خط الترويسة أبعد من ذلك)
        for y in range(0, int(sh * 0.05)):
            if rows[y] > 0.5:
                if blank(rows[:y]) or y <= 2:
                    top = y
                break
        # الجانبان (8% من كل جهة): خط عمودي طويل
        for x in range(0, int(sw * 0.08)):
            if cols[x] > 0.4:
                if blank(cols[:x]) or x <= 2:
                    left = x
                break
        for x in range(sw - 1, int(sw * 0.92), -1):
            if cols[x] > 0.4:
                if blank(cols[x + 1:]) or x >= sw - 3:
                    right = x + 1
                break
        # بياض زائد أسفل ورقة A4 (الملقّم يمسح طولاً أكبر من الورقة)
        a4 = int((right - left) * 1.414 * 1.02)
        if bottom - top > a4 and blank(rows[top + a4:bottom]):
            bottom = top + a4
        if (top, bottom, left, right) == (0, sh, 0, sw):
            return im
        box = (int(left / sc), int(top / sc), min(W, int(right / sc) + 1), min(H, int(bottom / sc) + 1))
        if (box[2] - box[0]) < W * 0.6 or (box[3] - box[1]) < H * 0.5:
            return im
        out = im.crop(box)
        out.info = dict(im.info)
        return out
    except Exception:
        return im


# الورق دائماً A4 أو أصغر (210×297 مم)
A4_IN = (8.27, 11.69)


def fit_a4(im, dpi):
    """إذا كانت الصورة أكبر من ورقة A4 يُقص منها إطار بحجم A4 يحتوي كل الكتابة (من الأعلى)"""
    try:
        maxw, maxh = int(A4_IN[0] * dpi * 1.01), int(A4_IN[1] * dpi * 1.01)
        W, H = im.size
        if W <= maxw and H <= maxh:
            return im
        if W > maxw * 1.25 or H > maxh * 1.25:      # الدقة الحقيقية أعلى من المطلوبة: لا نقص شي من الصفحة
            return im
        g = im.convert("L")
        sc = min(1.0, 1000.0 / max(W, H))
        sm = g.resize((max(1, int(W * sc)), max(1, int(H * sc))), Image.BOX)
        m = 2
        ink = sm.point(lambda v: 255 if v < 160 else 0).crop((m, m, sm.width - m, sm.height - m))
        bb = ink.getbbox()
        if bb:
            cx0, cy0, cx1, cy1 = [int((v + m) / sc) for v in bb]
        else:
            cx0, cy0, cx1, cy1 = 0, 0, W, H
        x0 = 0
        if W > maxw:
            x0 = int((cx0 + cx1) / 2 - maxw / 2)
            x0 = max(0, min(x0, W - maxw))
        y0 = 0
        if H > maxh and cy1 > maxh:
            y0 = max(0, min(cy0 - int(0.15 * dpi), H - maxh))
        out = im.crop((x0, y0, min(W, x0 + maxw), min(H, y0 + maxh)))
        out.info = dict(im.info)
        return out
    except Exception:
        return im


def cut_dark_bands(im, limit=0.25):
    """
    يقص الأشرطة الداكنة على أطراف الصفحة: أي عمود (أو صف) على الحافة أكثر من 35% منه داكن
    ليس كتابة (أسطر الكتابة لا تملأ العمود هكذا)، فهو خلفية الماسح أو ظل الحافة.
    """
    try:
        g = im.convert("L")
        W, H = g.size
        sc = min(1.0, 1000.0 / max(W, H))
        sw, sh = max(1, int(W * sc)), max(1, int(H * sc))
        dark = g.resize((sw, sh), Image.BOX).point(lambda v: 255 if v < 140 else 0)
        cols = [v / 255.0 for v in dark.resize((sw, 1), Image.BOX).getdata()]
        rows = [v / 255.0 for v in dark.resize((1, sh), Image.BOX).getdata()]

        def edge(seq, rev):
            n, lim = len(seq), int(len(seq) * limit)
            idx = range(n - 1, n - 1 - lim, -1) if rev else range(lim)
            last = -1
            for k, i in enumerate(idx):
                if seq[i] > 0.35:
                    last = k
                elif k - last > max(3, n // 100):     # فراغ أبيض واضح بعد الشريط: انتهى
                    break
            return last + 1

        l, r = edge(cols, False), edge(cols, True)
        t, b = edge(rows, False), edge(rows, True)
        if not (l or r or t or b):
            return im
        pad = 2
        box = (int((l + (pad if l else 0)) / sc), int((t + (pad if t else 0)) / sc),
               W - int((r + (pad if r else 0)) / sc), H - int((b + (pad if b else 0)) / sc))
        if box[2] - box[0] < W * 0.5 or box[3] - box[1] < H * 0.5:
            return im
        out = im.crop(box)
        out.info = dict(im.info)
        return out
    except Exception:
        return im


def erase_edge_lines(im, side=0.07, tb=0.05):
    """
    يمسح خطوط حافة الورقة الرفيعة (ظل الحافة) قرب أطراف الصفحة، بدقة كاملة:
    - عمود في 7% الطرفية أكثر من 25% منه أسود = خط حافة (الكتابة لا تملأ عموداً هكذا).
    - صف في 5% العلوية/السفلية أكثر من 50% منه أسود وما بعده نحو الحافة فارغ.
    """
    try:
        from PIL import ImageDraw
        g = im.convert("L")
        W, H = g.size
        mask = g.point(lambda v: 255 if v < 150 else 0)
        out = im.copy()
        d = ImageDraw.Draw(out)
        white = 255 if out.mode in ("L", "1") else (255, 255, 255)
        sw, th = max(4, int(W * side)), max(4, int(H * tb))
        pad = max(2, W // 600)
        # الأعمدة اليسرى واليمنى
        for x0 in (0, W - sw):
            cols = list(mask.crop((x0, 0, x0 + sw, H)).resize((sw, 1), Image.BOX).getdata())
            for i, v in enumerate(cols):
                if v / 255.0 > 0.25:
                    x = x0 + i
                    d.rectangle([max(0, x - pad), 0, min(W - 1, x + pad), H - 1], fill=white)
        # الصفوف العليا والسفلى (فقط إذا كان ما بعد الخط نحو الحافة فارغاً)
        for y0, toward_edge in ((0, -1), (H - th, 1)):
            rows = [v / 255.0 for v in mask.crop((0, y0, W, y0 + th)).resize((1, th), Image.BOX).getdata()]
            for i, v in enumerate(rows):
                if v > 0.5:
                    beyond = rows[:i] if toward_edge < 0 else rows[i + 1:]
                    if not beyond or max(beyond) < 0.5 and sum(1 for b in beyond if b > 0.02) <= pad * 2:
                        y = y0 + i
                        d.rectangle([0, max(0, y - pad), W - 1, min(H - 1, y + pad)], fill=white)
        out.info = dict(im.info)
        return out
    except Exception:
        return im


def white_frame(im):
    """إطار أبيض رفيع (~1 مم) حول الصفحة يزيل أي خط أسود متبقٍ على الحافة"""
    try:
        from PIL import ImageDraw
        w = max(3, im.width // 200)
        out = im.copy()
        d = ImageDraw.Draw(out)
        white = 255 if out.mode in ("L", "1") else (255, 255, 255)
        W, H = out.size
        for box in ((0, 0, W, w), (0, H - w, W, H), (0, 0, w, H), (W - w, 0, W, H)):
            d.rectangle([box[0], box[1], box[2] - 1, box[3] - 1], fill=white)
        out.info = dict(im.info)
        return out
    except Exception:
        return im


def clean_edges(im, limit=0.12):
    """
    يبيّض ما بقي على أطراف الصفحة من خلفية الماسح أو ظل حافة الورقة
    (مثل المثلث الرمادي الذي يظهر بعد تعديل الميلان): من كل حافة نحو الداخل
    حتى أول نقطة ورق بيضاء، وبحد أقصى 10% من عرض/طول الصفحة.
    """
    try:
        from PIL import ImageDraw
        g = im.convert("L")
        W, H = g.size
        sc = min(1.0, 1000.0 / max(W, H))
        sw, sh = max(1, int(W * sc)), max(1, int(H * sc))
        sm = g.resize((sw, sh), Image.BOX)
        px = sm.load()
        thr = 232
        lx, ly = int(sw * limit), int(sh * limit)

        def run(get, n, lim):
            k = 0
            while k < lim and get(k) < thr:
                k += 1
            if k < lim:
                return k
            # وصلنا الحد بدون ورق: إذا كان شريطاً أسود (حافة/ظل) نبيّضه، وإذا كان محتوى رمادياً نتركه
            return lim if sum(get(i) for i in range(lim)) / float(max(1, lim)) < 110 else 0

        out = im.copy()
        d = ImageDraw.Draw(out)
        white = 255 if out.mode in ("L", "1") else (255, 255, 255)
        f = 1.0 / sc
        for y in range(sh):
            y0, y1 = int(y * f), int((y + 1) * f) + 1
            a = run(lambda k: px[k, y], sw, lx)
            b = run(lambda k: px[sw - 1 - k, y], sw, lx)
            if a:
                d.rectangle([0, y0, int((a + 1) * f), y1], fill=white)
            if b:
                d.rectangle([W - 1 - int((b + 1) * f), y0, W - 1, y1], fill=white)
        for x in range(sw):
            x0, x1 = int(x * f), int((x + 1) * f) + 1
            a = run(lambda k: px[x, k], sh, ly)
            b = run(lambda k: px[x, sh - 1 - k], sh, ly)
            if a:
                d.rectangle([x0, 0, x1, int((a + 1) * f)], fill=white)
            if b:
                d.rectangle([x0, H - 1 - int((b + 1) * f), x1, H - 1], fill=white)
        out.info = dict(im.info)
        return out
    except Exception:
        return im


def skew_angle(im):
    """
    يقدّر زاوية ميلان الكتابة: يُدير صورة الحبر بزوايا مختلفة ويختار الزاوية التي
    تجعل أسطر الكتابة أفقية تماماً (أعلى تباين بين مجاميع الصفوف).
    """
    g = im.convert("L")
    w = 900
    if g.width > w:
        g = g.resize((w, max(1, round(g.height * w / g.width))), Image.BOX)
    hist = g.histogram()
    total, acc, med = g.width * g.height, 0, 255
    for v in range(256):
        acc += hist[v]
        if acc >= total / 2:
            med = v
            break
    thr = max(40, med - 60)
    ink = g.point(lambda v: 255 if v < thr else 0)   # الحبر أبيض على أسود
    # نستبعد 6% من كل طرف (حواف الماسح والظلال)
    mx, my = int(ink.width * 0.06), int(ink.height * 0.06)
    ink = ink.crop((mx, my, ink.width - mx, ink.height - my))
    H = ink.height

    def score(a):
        r = ink.rotate(a, resample=Image.BILINEAR, fillcolor=0)
        rows = list(r.resize((1, H), Image.BOX).getdata())
        m = sum(rows) / float(H)
        return sum((x - m) * (x - m) for x in rows)

    best_a, best_s = 0.0, score(0.0)
    base = best_s
    a = -DESKEW_MAX
    while a <= DESKEW_MAX + 1e-9:
        sc = score(a)
        if sc > best_s:
            best_a, best_s = a, sc
        a += 0.5
    c = best_a
    for k in range(-5, 6):
        a = c + k * 0.1
        sc = score(a)
        if sc > best_s:
            best_a, best_s = a, sc
    if base <= 0 or best_s < base * 1.05:      # تحسّن ضعيف = الورقة مستقيمة أصلاً
        return 0.0
    return best_a


def deskew(im):
    try:
        a = skew_angle(im)
        if abs(a) < 0.2:
            return im
        sys.stdout.write(f"  [deskew] {a:+.1f} deg\n")
        src = im if im.mode in ("L", "RGB") else im.convert("RGB")
        # الزوايا الجديدة تُملأ بلون أطراف الصورة (خلفية الماسح) حتى تُقص وتُبيَّض مع الأطراف
        bw = max(2, src.width // 50)
        strip = src.crop((0, 0, bw, src.height)).resize((1, 64), Image.BOX)
        cols = sorted(strip.getdata(), key=lambda c: c if isinstance(c, int) else sum(c))
        fill = cols[len(cols) // 2]
        out = src.rotate(a, resample=Image.BICUBIC, expand=True, fillcolor=fill)
        out.info = dict(im.info)
        return out
    except Exception:
        return im


def finalize(im, mode):
    if mode == "bw":
        return binarize(im)
    if mode == "gray":
        return im.convert("L")
    return im.convert("RGB")


def for_save(im, mode, scan_dpi, save_dpi):
    """تصغير الصفحة لدقة الحفظ ثم تحويلها لوضع اللون المطلوب"""
    if save_dpi and save_dpi < scan_dpi:
        r = save_dpi / float(scan_dpi)
        im = im.resize((max(1, round(im.width * r)), max(1, round(im.height * r))), Image.LANCZOS)
    return finalize(im, mode)


def first_page_jpeg(im, max_w=2480):
    """الصفحة الأولى بدقة المسح الكاملة — يقرأ منها الذكاء الاصطناعي الرقم والتاريخ (لا تُحفظ)"""
    if im.width > max_w:
        im = im.resize((max_w, round(im.height * max_w / im.width)), Image.LANCZOS)
    buf = io.BytesIO()
    im.convert("L").save(buf, "JPEG", quality=88)
    return base64.b64encode(buf.getvalue()).decode()


# تبييض الورق وزيادة وضوح الكتابة بعد المسح (False = الصورة كما يخرجها الماسح)
ENHANCE = True
# جودة الصور الملونة/الرمادية في ملف PDF (أقل = حجم أصغر). الأبيض والأسود لا يتأثر
JPEG_QUALITY = 60


def whiten(im):
    """
    يجعل لون الورق أبيض ناصعاً بدل الرمادي، ويغمّق الكتابة، ويزيد الحدّة.
    كل لون (أحمر/أخضر/أزرق) يُضبط على حدة، فيبقى الحبر الأزرق والشعارات الملونة بألوانها.
    """
    try:
        rgb = im.convert("RGB")
        small = rgb.resize((max(1, rgb.width // 4), max(1, rgb.height // 4)))
        n = small.width * small.height

        def pct(hist, q):
            acc, t = 0, n * q
            for v in range(256):
                acc += hist[v]
                if acc >= t:
                    return v
            return 255

        gh = small.convert("L").histogram()
        ink, paper_l = pct(gh, 0.005), pct(gh, 0.5)
        if paper_l - ink < 40 or paper_l < 90:
            return im          # صورة بلا تباين كافٍ (صفحة فارغة أو صورة فوتوغرافية)
        lo = max(0, ink - 5)
        luts = []
        for ch in small.split():
            paper = max(lo + 40, min(255, pct(ch.histogram(), 0.5) - 6))   # لون الورق في هذه القناة
            lut = []
            for v in range(256):
                x = (v - lo) / float(paper - lo)
                x = 0.0 if x < 0 else 1.0 if x > 1 else x
                lut.append(int(round(255 * x ** 1.25)))   # 1.25 = تغميق خفيف للكتابة
            luts.extend(lut)
        out = rgb.point(luts)
        out = out.filter(ImageFilter.UnsharpMask(radius=1.6, percent=70, threshold=3))
        out.info = dict(im.info)
        return out
    except Exception:
        return im


def binarize(im):
    """
    أبيض وأسود حقيقي (بت واحد لكل بكسل) — أصغر حجم ممكن (حوالي 50–80KB للصفحة بدقة 300).
    عتبة متكيّفة: كل نقطة تُقارن بما حولها، فيبقى خط اليد الخفيف والحبر الأزرق واضحاً.
    """
    try:
        g = im.convert("L")
        r = max(8, round(g.width / 100))                     # نصف قطر المحيط (~1/100 من عرض الصفحة)
        local = g.filter(ImageFilter.BoxBlur(r))
        darker = ImageChops.subtract(local, g).point(lambda v: 255 if v > 18 else 0)   # أغمق من محيطه
        not_paper = g.point(lambda v: 255 if v < 200 else 0)
        very_dark = g.point(lambda v: 255 if v < 90 else 0)
        ink = ImageChops.lighter(ImageChops.darker(darker, not_paper), very_dark)
        if im.mode == "RGB":
            # حبر ملوّن (أزرق/أحمر) حتى لو كان خفيفاً: فرق كبير بين ألوانه، والعلامة المائية الرمادية لا تُحتسب
            r, gch, b = im.split()
            mx = ImageChops.lighter(ImageChops.lighter(r, gch), b)
            mn = ImageChops.darker(ImageChops.darker(r, gch), b)
            sat = ImageChops.subtract(mx, mn).point(lambda v: 255 if v > 45 else 0)
            not_white = mn.point(lambda v: 255 if v < 200 else 0)   # العلامة المائية الصفراء الفاتحة لا تُحتسب
            ink = ImageChops.lighter(ink, ImageChops.darker(sat, not_white))
        out = ImageChops.invert(ink).convert("1", dither=Image.NONE)
        out.info = dict(im.info)
        return out
    except Exception:
        return im.convert("1")


def _paper_span(frac, need):
    """أطول مقطع متصل نسبة البكسلات البيضاء فيه أعلى من need (مع تجاهل فجوات صغيرة)"""
    best, start, gap = (0, 0), None, 0
    n = len(frac)
    for i in range(n + 1):
        ok = i < n and frac[i] >= need
        if ok:
            if start is None:
                start = i
            gap = 0
            end = i
        elif start is not None:
            gap += 1
            if gap > max(2, n // 60) or i == n:
                if end - start > best[1] - best[0]:
                    best = (start, end + 1)
                start, gap = None, 0
    return best


def trim_paper(im):
    """
    يقص الأطراف الرمادية/السوداء التي يمسحها الماسح خارج حدود الورقة
    (زجاج أو ملقّم أكبر من الورقة)، فتبقى الورقة فقط.
    لا يغيّر شيئاً إذا كانت خلفية الماسح بيضاء أو لم يجد حدوداً واضحة.
    """
    try:
        g = im.convert("L")
        W, H = g.size
        scale = 600.0 / max(W, H)
        sw, sh = max(1, int(W * scale)), max(1, int(H * scale))
        sm = g.resize((sw, sh))
        px = sm.load()
        # الورق = أفتح من خلفية الماسح. العتبة بين لون الورق ولون الأطراف
        hist = sm.histogram()
        total = sw * sh
        acc, paper = 0, 255
        for v in range(255, -1, -1):
            acc += hist[v]
            if acc >= total * 0.30:
                paper = v
                break
        thr = max(150, paper - 35)
        rows = [sum(1 for x in range(sw) if px[x, y] >= thr) / sw for y in range(sh)]
        cols = [sum(1 for y in range(sh) if px[x, y] >= thr) / sh for x in range(sw)]
        y0, y1 = _paper_span(rows, 0.45)
        x0, x1 = _paper_span(cols, 0.45)
        if y1 - y0 < sh * 0.4 or x1 - x0 < sw * 0.4:
            return im
        if y0 <= 1 and x0 <= 1 and y1 >= sh - 1 and x1 >= sw - 1:
            return im   # لا أطراف زائدة
        m = 1  # هامش بكسل واحد (بالحجم المصغّر) للأمان
        box = (int(max(0, x0 + m) / scale), int(max(0, y0 + m) / scale),
               int(min(sw, x1 - m) / scale), int(min(sh, y1 - m) / scale))
        if (box[2] - box[0]) * (box[3] - box[1]) > W * H * 0.97:
            return im
        out = im.crop(box)
        out.info = dict(im.info)
        return out
    except Exception:
        return im


def thumb_b64(im):
    t = im.copy()
    t.thumbnail((360, 510))
    buf = io.BytesIO()
    t.convert("RGB").save(buf, "JPEG", quality=70)
    return base64.b64encode(buf.getvalue()).decode()


def pages_payload():
    return [{"id": p["id"], "thumb": p["thumb"], "w": p["img"].width, "h": p["img"].height} for p in STATE["pages"]]


def _page_image_stream(im):
    """يعيد (قاموس الصورة، البيانات) لصورة صفحة: أبيض وأسود = CCITT G4، غير ذلك = JPEG"""
    w, h = im.size
    if im.mode == "1":
        t = io.BytesIO()
        im.save(t, "TIFF", compression="group4", strip_size=10 ** 9)   # شريط واحد للصورة كلها
        t.seek(0)
        tif = Image.open(t)
        off, cnt = tif.tag_v2[273], tif.tag_v2[279]
        off = off[0] if isinstance(off, (tuple, list)) else off
        cnt = cnt[0] if isinstance(cnt, (tuple, list)) else cnt
        data = t.getvalue()[off:off + cnt]
        d = (f"/Type /XObject /Subtype /Image /Width {w} /Height {h} /ColorSpace /DeviceGray "
             f"/BitsPerComponent 1 /Filter /CCITTFaxDecode "
             f"/DecodeParms << /K -1 /Columns {w} /Rows {h} /BlackIs1 true >>")
        return d, data
    if im.mode not in ("L", "RGB"):
        im = im.convert("RGB")
    t = io.BytesIO()
    im.save(t, "JPEG", quality=JPEG_QUALITY, optimize=True)
    cs = "/DeviceGray" if im.mode == "L" else "/DeviceRGB"
    d = (f"/Type /XObject /Subtype /Image /Width {w} /Height {h} /ColorSpace {cs} "
         f"/BitsPerComponent 8 /Filter /DCTDecode")
    return d, t.getvalue()


def build_pdf(pages, dpi):
    """ملف PDF بأصغر حجم: كل صفحة صورة واحدة مضغوطة (G4 للأبيض والأسود، JPEG للباقي)"""
    objs = []          # محتوى الكائنات بالترتيب (الرقم = الموقع + 1)

    def add(b):
        objs.append(b)
        return len(objs)

    add(b"")           # 1: الفهرس (يُملأ لاحقاً)
    add(b"")           # 2: الصفحات (يُملأ لاحقاً)
    kids = []
    for p in pages:
        im = p["img"]
        d, data = _page_image_stream(im)
        img_id = add(f"<< {d} /Length {len(data)} >>\nstream\n".encode() + data + b"\nendstream")
        pw, ph = im.width * 72.0 / dpi, im.height * 72.0 / dpi
        content = f"q {pw:.2f} 0 0 {ph:.2f} 0 0 cm /Im0 Do Q".encode()
        c_id = add(f"<< /Length {len(content)} >>\nstream\n".encode() + content + b"\nendstream")
        kids.append(add(f"<< /Type /Page /Parent 2 0 R /MediaBox [0 0 {pw:.2f} {ph:.2f}] "
                        f"/Resources << /XObject << /Im0 {img_id} 0 R >> >> /Contents {c_id} 0 R >>".encode()))
    objs[0] = b"<< /Type /Catalog /Pages 2 0 R >>"
    objs[1] = f"<< /Type /Pages /Count {len(kids)} /Kids [{' '.join(f'{k} 0 R' for k in kids)}] >>".encode()

    out = io.BytesIO()
    out.write(b"%PDF-1.4\n%\xe2\xe3\xcf\xd3\n")
    offsets = []
    for i, b in enumerate(objs, 1):
        offsets.append(out.tell())
        out.write(f"{i} 0 obj\n".encode() + b + b"\nendobj\n")
    xref = out.tell()
    out.write(f"xref\n0 {len(objs) + 1}\n0000000000 65535 f \n".encode())
    for o in offsets:
        out.write(f"{o:010d} 00000 n \n".encode())
    out.write(f"trailer\n<< /Size {len(objs) + 1} /Root 1 0 R >>\nstartxref\n{xref}\n%%EOF\n".encode())
    return out.getvalue()

# ======================= خادم HTTP =======================

class Handler(BaseHTTPRequestHandler):
    server_version = "ArsheefScanner/1.0"

    def log_message(self, fmt, *args):
        sys.stdout.write("  " + (fmt % args) + "\n")

    def _cors(self):
        """صفحة الأرشفة (Google Apps Script) تستدعي البرنامج مباشرة من داخل الصفحة"""
        origin = self.headers.get("Origin")
        if origin_pattern_ok(origin):
            self.send_header("Access-Control-Allow-Origin", origin)
            self.send_header("Vary", "Origin")
            self.send_header("Access-Control-Allow-Methods", "GET, POST, OPTIONS")
            self.send_header("Access-Control-Allow-Headers", "Content-Type")
            self.send_header("Access-Control-Allow-Private-Network", "true")
            self.send_header("Access-Control-Max-Age", "600")

    def _send(self, code, body, ctype="application/json; charset=utf-8"):
        data = body if isinstance(body, bytes) else json.dumps(body, ensure_ascii=False).encode("utf-8")
        self.send_response(code)
        self.send_header("Content-Type", ctype)
        self.send_header("Content-Length", str(len(data)))
        self.send_header("Cache-Control", "no-store")
        self.send_header("X-Frame-Options", "DENY")
        self._cors()
        self.end_headers()
        self.wfile.write(data)

    def do_OPTIONS(self):
        # طلب تمهيدي من المتصفح قبل الاستدعاء من صفحة الأرشفة
        self.send_response(204 if origin_pattern_ok(self.headers.get("Origin")) else 403)
        self._cors()
        self.send_header("Content-Length", "0")
        self.end_headers()

    def _json(self):
        n = int(self.headers.get("Content-Length") or 0)
        return json.loads(self.rfile.read(n) or b"{}") if n else {}

    def _local_only(self):
        # يُسمح فقط: لنافذة البرنامج نفسها، أو لصفحة أرشفة وافق عليها المستخدم
        host = (self.headers.get("Host") or "").split(":")[0]
        if host not in ("127.0.0.1", "localhost"):
            self._send(403, {"error": "غير مسموح"})
            return False
        origin = self.headers.get("Origin")
        if not origin or origin in (f"http://{HOST}:{PORT}", f"http://localhost:{PORT}", "null"):
            return True
        if origin_approved(origin):
            return True
        self._send(403, {"error": "لم يُسمح لهذا الموقع باستخدام الماسح."})
        return False

    def do_GET(self):
        path = urlparse(self.path).path
        if path == "/":
            return self._send(200, PAGE.replace("__ORIGINS__", json.dumps(ALLOWED_ORIGINS)).encode("utf-8"), "text/html; charset=utf-8")
        if not self._local_only():
            return
        if path == "/api/ping":
            return self._send(200, {"ok": True, "mock": MOCK, "version": VERSION})
        if path == "/api/prefs":
            return self._send(200, load_prefs())
        if path == "/api/devices":
            try:
                caps = "caps=1" in (urlparse(self.path).query or "")
                return self._send(200, {"devices": list_devices(caps), "prefs": load_prefs()})
            except ImportError:
                return self._send(500, {"error": "مكتبة pywin32 غير مثبتة. شغّل start_scanner.bat"})
            except Exception as e:
                return self._send(500, {"error": com_error_text(e)[0]})
        if path == "/api/pages":
            with LOCK:
                return self._send(200, {"pages": pages_payload()})
        self._send(404, {"error": "غير موجود"})

    def do_POST(self):
        path = urlparse(self.path).path
        if not self._local_only():
            return
        try:
            d = self._json()
        except Exception:
            return self._send(400, {"error": "طلب غير صالح"})
        try:
            if path == "/api/quit":
                # نسخة أحدث من البرنامج تطلب من هاي النسخة تسكّر حتى تاخذ مكانها
                self._send(200, {"ok": True})
                threading.Thread(target=lambda: (time.sleep(0.3), os._exit(0)), daemon=True).start()
                return
            if path == "/api/prefs":
                p = load_prefs()
                if "device" in d:
                    p["device"] = d.get("device") or ""
                if isinstance(d.get("perDevice"), dict):
                    p.setdefault("perDevice", {}).update(d["perDevice"])
                save_prefs(p)
                return self._send(200, p)
            if path == "/api/scan":
                device, source, mode, dpi = scan_settings(d)
                save_dpi = min(dpi, int(d.get("save_dpi") or dpi))
                imgs = scan_with_dialog() if d.get("dialog") else scan_pages(device, dpi, mode, source)
                with LOCK:
                    STATE["dpi"] = min(dpi, save_dpi)
                    for im in imgs:
                        real = dpi
                        try:
                            r = im.info.get("dpi")
                            if r and 50 <= float(r[0]) <= 1200 and abs(float(r[0]) - dpi) > 5:
                                real = int(round(float(r[0])))
                        except Exception:
                            pass
                        src = prepare(im, mode, real)                      # بدقة المسح الكاملة (للقراءة)
                        out = for_save(src, mode, real, save_dpi)      # بدقة الحفظ (للملف)
                        STATE["pages"].append({"id": uuid.uuid4().hex[:8], "img": out, "src": src,
                                               "thumb": thumb_b64(out)})
                    return self._send(200, {"pages": pages_payload(), "added": len(imgs)})
            if path == "/api/rotate":
                with LOCK:
                    for p in STATE["pages"]:
                        if p["id"] == d.get("id"):
                            ang = -90 if d.get("dir") != "left" else 90
                            p["img"] = p["img"].rotate(ang, expand=True)
                            if p.get("src") is not None:
                                p["src"] = p["src"].rotate(ang, expand=True, fillcolor=255 if p["src"].mode == "L" else (255, 255, 255))
                            p["thumb"] = thumb_b64(p["img"])
                    return self._send(200, {"pages": pages_payload()})
            if path == "/api/delete":
                with LOCK:
                    STATE["pages"] = [p for p in STATE["pages"] if p["id"] != d.get("id")]
                    return self._send(200, {"pages": pages_payload()})
            if path == "/api/move":
                with LOCK:
                    ids = [p["id"] for p in STATE["pages"]]
                    i = ids.index(d.get("id")) if d.get("id") in ids else -1
                    j = i + (1 if d.get("dir") == "down" else -1)
                    if 0 <= i < len(ids) and 0 <= j < len(ids):
                        STATE["pages"][i], STATE["pages"][j] = STATE["pages"][j], STATE["pages"][i]
                    return self._send(200, {"pages": pages_payload()})
            if path == "/api/clear":
                with LOCK:
                    STATE["pages"] = []
                    return self._send(200, {"pages": []})
            if path == "/api/finish":
                with LOCK:
                    if not STATE["pages"]:
                        return self._send(400, {"error": "لا توجد صفحات ممسوحة"})
                    pdf = build_pdf(STATE["pages"], STATE["dpi"])
                    n = len(STATE["pages"])
                    src0 = STATE["pages"][0].get("src")
                    first = first_page_jpeg(src0) if src0 is not None else ""
                    if not d.get("keep"):
                        STATE["pages"] = []
                name = f"scan_{datetime.now():%Y%m%d_%H%M%S}.pdf"
                return self._send(200, {"name": name, "mime": "application/pdf", "pages": n,
                                        "b64": base64.b64encode(pdf).decode(), "size": len(pdf),
                                        "first": first})
        except ScanError as e:
            return self._send(400, {"error": str(e)})
        except ImportError:
            return self._send(500, {"error": "مكتبة pywin32 غير مثبتة. شغّل start_scanner.bat"})
        except Exception as e:
            return self._send(500, {"error": com_error_text(e)[0]})
        self._send(404, {"error": "غير موجود"})

# ======================= واجهة نافذة المسح =======================

PAGE = r"""<!DOCTYPE html>
<html lang="ar" dir="rtl"><head><meta charset="UTF-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<title>الماسح الضوئي — نظام الأرشفة</title>
<style>
:root{--bg:#f3f5f9;--ink:#1b2433;--muted:#6b7689;--line:#e3e8f0;--p:#1e3a5f;--p2:#2d5a8e;--ok:#0e9f6e;--err:#d93636}
*{box-sizing:border-box;margin:0;padding:0}
body{font-family:'Tajawal',Tahoma,'Segoe UI',sans-serif;background:var(--bg);color:var(--ink);font-size:15px}
header{background:linear-gradient(135deg,var(--p),var(--p2));color:#fff;padding:14px 18px;display:flex;justify-content:space-between;align-items:center;gap:10px;flex-wrap:wrap}
header h1{font-size:19px}
#link{font-size:13px;padding:5px 12px;border-radius:20px;background:rgba(255,255,255,.15)}
#link.ok{background:#0e9f6e}#link.bad{background:#d93636}
main{padding:16px;display:grid;grid-template-columns:300px 1fr;gap:16px;max-width:1200px;margin:auto}
@media(max-width:780px){main{grid-template-columns:1fr}}
.card{background:#fff;border-radius:12px;padding:16px;box-shadow:0 2px 10px rgba(20,40,80,.06)}
label{display:block;font-size:13px;color:var(--muted);margin:10px 0 4px}
select{width:100%;padding:9px;border:1.5px solid var(--line);border-radius:9px;font:inherit}
button{font:inherit;font-weight:700;border:none;border-radius:10px;padding:11px 14px;cursor:pointer;width:100%;margin-top:10px}
button:disabled{opacity:.5;cursor:not-allowed}
.scan{background:var(--p);color:#fff;font-size:17px;padding:14px}
.send{background:var(--ok);color:#fff;font-size:17px;padding:14px}
.ghost{background:#eef1f6;color:var(--ink);font-weight:500}
.row{display:flex;gap:8px}.row button{margin-top:8px}
#msg{margin-top:12px;font-size:14px;min-height:22px;line-height:1.7}
#msg.err{color:var(--err)}#msg.ok{color:var(--ok)}
.pages{display:grid;grid-template-columns:repeat(auto-fill,minmax(170px,1fr));gap:12px}
.pg{border:1.5px solid var(--line);border-radius:10px;padding:6px;background:#fafbfd;text-align:center}
.pg img{width:100%;border-radius:6px;display:block;background:#fff}
.pg .n{font-size:12px;color:var(--muted);margin:4px 0}
.pg .acts{display:flex;gap:4px;justify-content:center}
.pg .acts button{width:auto;margin:0;padding:4px 8px;font-size:12px;font-weight:500;background:#eef1f6}
.empty{color:var(--muted);text-align:center;padding:50px 10px;line-height:2}
.spin{display:inline-block;width:16px;height:16px;border:3px solid #dde3ee;border-top-color:var(--p2);border-radius:50%;animation:r .8s linear infinite;vertical-align:middle;margin-left:6px}
@keyframes r{to{transform:rotate(360deg)}}
.hint{font-size:12.5px;color:var(--muted);margin-top:10px;line-height:1.8}
</style></head><body>
<header><h1>🖨️ الماسح الضوئي — نظام الأرشفة</h1><span id="link">⏳ بانتظار الاتصال بموقع الأرشفة...</span></header>
<main>
  <div class="card">
    <label>الماسح</label>
    <div class="row"><select id="dev"></select><button class="ghost" style="width:auto;margin-top:0" onclick="loadDevices()" title="تحديث">↻</button></div>
    <label>مصدر الورق</label>
    <select id="src"><option value="feeder">الملقّم ADF (كل الأوراق)</option><option value="flatbed">زجاج الماسح (صفحة واحدة)</option><option value="duplex">الملقّم — الوجهين</option></select>
    <label>اللون</label>
    <select id="mode"><option value="color">ملون (موصى به للأرقام بالحبر الأزرق)</option><option value="gray">رمادي</option><option value="bw">أبيض وأسود</option></select>
    <label>الدقة</label>
    <select id="dpi"><option>150</option><option>200</option><option selected>300</option></select>
    <button class="scan" id="btnScan" onclick="scan()">📄 مسح</button>
    <button class="ghost" onclick="scan(true)">استخدام نافذة مسح Windows</button>
    <div id="msg"></div>
    <div class="hint">امسح كل صفحات الكتاب الواحد (مرة أو عدة مرات)، ثم اضغط «إرسال». يُرسل الكتاب كملف PDF واحد، وتبقى النافذة مفتوحة للكتاب التالي.</div>
  </div>
  <div class="card">
    <div id="pages" class="pages"></div>
    <div class="row">
      <button class="send" id="btnSend" onclick="send()" disabled>📤 إرسال الكتاب لموقع الأرشفة</button>
      <button class="ghost" style="width:auto" onclick="clearAll()">مسح الكل</button>
    </div>
  </div>
</main>
<script>
const ORIGINS = __ORIGINS__.map(r => new RegExp(r));
let target = null, pages = [];
const $ = id => document.getElementById(id);
const msg = (t, c) => { $('msg').innerHTML = t; $('msg').className = c || ''; };
let prefs = {};
['src','mode','dpi'].forEach(k => { $(k).onchange = savePrefs; });
function applyPrefs() {
  const per = ((prefs.perDevice || {})[$('dev').value]) || {};
  if (per.source) $('src').value = per.source;
  if (per.mode) $('mode').value = per.mode;
  if (per.dpi) $('dpi').value = String(per.dpi);
}
function savePrefs() {
  const id = $('dev').value; if (!id) return;
  const pd = {}; pd[id] = { source: $('src').value, mode: $('mode').value, dpi: +$('dpi').value };
  api('/api/prefs', { device: id, perDevice: pd }).then(p => prefs = p).catch(() => {});
}

// الاتصال بموقع الأرشفة: نقبل فقط رسائل من صفحات Google Apps Script
window.addEventListener('message', e => {
  if (!e.data || e.data.type !== 'arsheef-hello') return;
  if (!ORIGINS.some(r => r.test(e.origin))) return;
  target = { win: e.source, origin: e.origin };
  e.source.postMessage({ type: 'arsheef-ack' }, e.origin);
  $('link').textContent = '✓ متصل بموقع الأرشفة'; $('link').className = 'ok';
  updateSend();
  // زر «سحب من السكانر» في الموقع: نسحب ونرسل تلقائياً بدون أي ضغطة هنا
  if (e.data.auto && !autoDone) {
    autoDone = true;
    devReady.then(() => scan()).then(() => { if (pages.length) send(); });
  }
});
let autoDone = false;
setTimeout(() => { if (!target) { $('link').textContent = '⚠ افتح هذه النافذة من زر «مسح من الماسح» في موقع الأرشفة'; $('link').className = 'bad'; } }, 5000);

async function api(path, body) {
  const r = await fetch(path, body === undefined ? {} : { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify(body) });
  const d = await r.json().catch(() => ({}));
  if (!r.ok) throw new Error(d.error || ('خطأ ' + r.status));
  return d;
}
async function loadDevices() {
  $('dev').innerHTML = '<option>جاري البحث...</option>';
  try {
    const d = await api('/api/devices');
    prefs = d.prefs || {};
    $('dev').innerHTML = d.devices.length ? d.devices.map(x => `<option value="${x.id}">${x.name}</option>`).join('') : '<option value="">لم يُعثر على ماسح</option>';
    if (prefs.device && d.devices.some(x => x.id === prefs.device)) $('dev').value = prefs.device;
    $('dev').onchange = () => { applyPrefs(); savePrefs(); };
    applyPrefs();
    if (!d.devices.length) msg('لم يُعثر على ماسح. تأكد أنه متصل ومشغّل ومعرّف في Windows، أو جرّب «نافذة مسح Windows».', 'err');
  } catch (e) { $('dev').innerHTML = '<option value="">—</option>'; msg(e.message, 'err'); }
}
async function scan(dialog) {
  $('btnScan').disabled = true; msg('<span class="spin"></span> جاري المسح...');
  try {
    const d = await api('/api/scan', { device: $('dev').value, source: $('src').value, mode: $('mode').value, dpi: +$('dpi').value, dialog: !!dialog });
    pages = d.pages; render();
    msg(`✓ تم مسح ${d.added} صفحة. امسح صفحات أخرى لنفس الكتاب أو اضغط «إرسال».`, 'ok');
  } catch (e) { msg(e.message, 'err'); }
  $('btnScan').disabled = false;
}
async function act(path, body) { try { pages = (await api(path, body)).pages; render(); } catch (e) { msg(e.message, 'err'); } }
function clearAll() { if (pages.length && confirm('حذف كل الصفحات الممسوحة؟')) act('/api/clear', {}); }
function render() {
  $('pages').innerHTML = pages.length ? pages.map((p, i) => `<div class="pg"><img src="data:image/jpeg;base64,${p.thumb}"><div class="n">صفحة ${i + 1}</div>
    <div class="acts"><button onclick="act('/api/move',{id:'${p.id}',dir:'up'})" title="تقديم">→</button><button onclick="act('/api/move',{id:'${p.id}',dir:'down'})" title="تأخير">←</button>
    <button onclick="act('/api/rotate',{id:'${p.id}'})" title="تدوير">⟳</button><button onclick="act('/api/delete',{id:'${p.id}'})" title="حذف" style="color:#d93636">✕</button></div></div>`).join('')
    : '<div class="empty">📄<br>لا توجد صفحات بعد<br>ضع الكتاب في الماسح واضغط «مسح»</div>';
  updateSend();
}
function updateSend() { $('btnSend').disabled = !pages.length || !target; }
async function send() {
  if (!target) return msg('النافذة غير متصلة بموقع الأرشفة. افتحها من زر «مسح من الماسح» في الموقع.', 'err');
  $('btnSend').disabled = true; msg('<span class="spin"></span> جاري تجهيز الملف...');
  try {
    const f = await api('/api/finish', {});
    target.win.postMessage({ type: 'arsheef-scan', file: { name: f.name, mime: f.mime, b64: f.b64 } }, target.origin);
    pages = []; render();
    msg(`✓ أُرسل الكتاب (${f.pages} صفحة) إلى موقع الأرشفة. ضع الكتاب التالي واضغط «مسح».`, 'ok');
  } catch (e) { msg(e.message, 'err'); updateSend(); }
}
const devReady = loadDevices(); act('/api/pages');
</script></body></html>"""


class QuietServer(ThreadingHTTPServer):
    """خادم لا يقبل تشغيل نسختين على نفس المنفذ، ويتجاهل انقطاع الاتصال من المتصفح"""
    daemon_threads = True
    allow_reuse_address = os.name != "nt"   # Windows يستعمل SO_EXCLUSIVEADDRUSE تحت

    def server_bind(self):
        import socket
        if hasattr(socket, "SO_EXCLUSIVEADDRUSE"):      # Windows: منع نسخة ثانية من حجز نفس المنفذ
            self.socket.setsockopt(socket.SOL_SOCKET, socket.SO_EXCLUSIVEADDRUSE, 1)
        super().server_bind()

    def handle_error(self, request, client_address):
        exc = sys.exc_info()[1]
        if isinstance(exc, (ConnectionAbortedError, ConnectionResetError, BrokenPipeError, TimeoutError)):
            return
        super().handle_error(request, client_address)


def _hidden_log():
    """عند التشغيل المخفي (pythonw) لا توجد نافذة: نكتب الرسائل في ملف scanner.log بجانب البرنامج"""
    if sys.stdout is not None and sys.stderr is not None:
        return
    path = os.path.join(os.path.dirname(os.path.abspath(__file__)), "scanner.log")
    try:
        if os.path.exists(path) and os.path.getsize(path) > 1024 * 1024:
            os.replace(path, path + ".old")
    except Exception:
        pass
    f = open(path, "a", encoding="utf-8", buffering=1)
    sys.stdout = sys.stderr = f
    f.write(f"\n===== {datetime.now():%Y-%m-%d %H:%M:%S} =====\n")


PROTOCOL = "arsheefscan"


def _pythonw():
    pyw = os.path.join(os.path.dirname(sys.executable), "pythonw.exe")
    return pyw if os.path.exists(pyw) else sys.executable


def install_hidden():
    """
    مرة واحدة: (1) يشتغل وحده مع Windows بدون نافذة (اختصار في مجلد Startup)
    (2) يسجّل الرابط arsheefscan: حتى يشغّله زر «من السكانر» إذا كان متوقفاً.
    """
    if os.name != "nt":
        return
    script = os.path.abspath(__file__)
    try:
        import win32com.client
        startup = os.path.join(os.environ["APPDATA"], "Microsoft", "Windows", "Start Menu", "Programs", "Startup")
        sc = win32com.client.Dispatch("WScript.Shell").CreateShortcut(os.path.join(startup, "ArsheefScanner.lnk"))
        sc.TargetPath = _pythonw()
        sc.Arguments = '"' + script + '"'
        sc.WorkingDirectory = os.path.dirname(script)
        sc.Description = "برنامج السكانر - الأرشيف الإلكتروني"
        sc.Save()
        print(" تمت إضافة البرنامج لبدء تشغيل Windows.")
    except Exception as e:
        print(" تعذّرت إضافة التشغيل التلقائي:", e)
    try:
        import winreg
        base = "Software\\Classes\\" + PROTOCOL
        with winreg.CreateKey(winreg.HKEY_CURRENT_USER, base) as k:
            winreg.SetValueEx(k, "", 0, winreg.REG_SZ, "URL:برنامج السكانر - الأرشيف الإلكتروني")
            winreg.SetValueEx(k, "URL Protocol", 0, winreg.REG_SZ, "")
        with winreg.CreateKey(winreg.HKEY_CURRENT_USER, base + "\\shell\\open\\command") as k:
            winreg.SetValueEx(k, "", 0, winreg.REG_SZ, '"' + _pythonw() + '" "' + script + '"')
        print(" تم تسجيل زر التشغيل من الموقع.")
    except Exception as e:
        print(" تعذّر تسجيل زر التشغيل:", e)


def _replace_old():
    """إذا نسخة قديمة شغّالة: نطلب منها تسكّر (النسخ القديمة ما تفهم الطلب، فنرجع False)"""
    import urllib.request
    try:
        with urllib.request.urlopen(f"http://{HOST}:{PORT}/api/ping", timeout=3) as r:
            v = json.loads(r.read().decode("utf-8")).get("version", 0)
        if v >= VERSION:
            return False
        req = urllib.request.Request(f"http://{HOST}:{PORT}/api/quit", data=b"{}", method="POST",
                                     headers={"Content-Type": "application/json"})
        urllib.request.urlopen(req, timeout=3).read()
        time.sleep(1.5)
        return True
    except Exception:
        return False


def main():
    _hidden_log()
    if "--install" in sys.argv:
        install_hidden()
    srv = None
    replaced = False
    for attempt in range(12):
        try:
            srv = QuietServer((HOST, PORT), Handler)
            break
        except OSError:
            if attempt == 0:
                replaced = _replace_old()
            if not replaced:
                break
            time.sleep(1)
    if srv is None:
        print(" برنامج الماسح يعمل مسبقاً على هذه الحاسبة (في الخلفية). لا حاجة لتشغيله مرة ثانية.")
        print(f" Scanner agent is already running on port {PORT}.")
        return
    print("=" * 56)
    print(" برنامج ربط الماسح — نظام الأرشفة الذكي")
    print(f" يعمل على:  http://{HOST}:{PORT}" + ("   (وضع المحاكاة)" if MOCK else ""))
    print(" اترك هذه النافذة مفتوحة، واستخدم زر «مسح من الماسح» في الموقع.")
    print("=" * 56)
    try:
        srv.serve_forever()
    except KeyboardInterrupt:
        pass


if __name__ == "__main__":
    main()
