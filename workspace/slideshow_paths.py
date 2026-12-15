# -*- coding: utf-8 -*-
"""
Slide-show QA of the two custom motion paths (windowed PowerPoint Slide Show).

Runs the final deck, advances to the S04_SIGNAL / S05_SIGNAL motion paths and captures
the slide-show window as fast as possible while the dot is travelling. For every frame
the red dot is located by colour segmentation and its centroid is converted to slide
inches using a known red reference object on the same slide (prodi chip on slide 4,
CTA button on slide 5).

Frames -> workspace/qa_show/   (path4_*.png, path5_*.png)
"""

import ctypes
import os
import time
from ctypes import wintypes

import numpy as np
import win32com.client as win32
from PIL import ImageGrab
from scipy import ndimage

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
FINAL = os.path.abspath(os.path.join(
    ROOT, "output", "telkom_university_computer_engineering.pptx"))
OUT = os.path.join(ROOT, "workspace", "qa_show")
os.makedirs(OUT, exist_ok=True)

user32 = ctypes.windll.user32
EnumWindowsProc = ctypes.WINFUNCTYPE(ctypes.c_bool, ctypes.c_void_p, ctypes.c_void_p)
S = ImageGrab.grab().size[0] / float(user32.GetSystemMetrics(0))


def find_show_window():
    res = []
    buf = ctypes.create_unicode_buffer(512)

    def cb(hwnd, lparam):
        user32.GetWindowTextW(hwnd, buf, 512)
        if buf.value.startswith("PowerPoint Slide Show"):
            res.append(hwnd)
        return True

    user32.EnumWindows(EnumWindowsProc(cb), 0)
    return res


def client_crop(hwnd):
    rc = wintypes.RECT()
    user32.GetClientRect(hwnd, ctypes.byref(rc))
    pt = wintypes.POINT(0, 0)
    user32.ClientToScreen(hwnd, ctypes.byref(pt))
    return (int(pt.x * S), int(pt.y * S),
            int((pt.x + rc.right) * S), int((pt.y + rc.bottom) * S))


def red_blobs(img):
    a = np.asarray(img.convert("RGB")).astype(int)
    r, g, b = a[:, :, 0], a[:, :, 1], a[:, :, 2]
    m = (abs(r - 237) < 30) & (abs(g - 49) < 40) & (abs(b - 54) < 40)
    lab, n = ndimage.label(m)
    out = []
    for i in range(1, n + 1):
        ys, xs = np.nonzero(lab == i)
        if len(xs) < 15:
            continue
        out.append({
            "area": int(len(xs)),
            "cx": float(xs.mean()), "cy": float(ys.mean()),
            "x0": int(xs.min()), "x1": int(xs.max()),
            "y0": int(ys.min()), "y1": int(ys.max()),
        })
    out.sort(key=lambda d: -d["area"])
    return out


def grab(hwnd):
    img = ImageGrab.grab(include_layered_windows=True)
    x0, y0, x1, y1 = client_crop(hwnd)
    x0 = max(0, x0); y0 = max(0, y0)
    x1 = min(img.size[0], x1); y1 = min(img.size[1], y1)
    return img.crop((x0, y0, x1, y1))


def dot_in(blobs):
    d = [b for b in blobs if 250 < b["area"] < 1500]
    return d[0] if d else None


app = win32.DispatchEx("PowerPoint.Application")
app.Visible = True
pres = show = None
try:
    pres = app.Presentations.Open(FINAL, False, False, True)
    ss = pres.SlideShowSettings
    ss.ShowType = 2
    show = ss.Run()
    time.sleep(2.5)
    hwnd = find_show_window()[0]
    user32.SetWindowPos(hwnd, -1, 100, 60, 1650, 880, 0x0040)
    user32.SetForegroundWindow(hwnd)
    user32.BringWindowToTop(hwnd)
    time.sleep(2.0)
    view = show.View

    # ================= slide 4 =================
    view.GotoSlide(4, True)
    time.sleep(2.5)                              # let any transition settle
    # click until the build chain (badges appear) has played
    for attempt in range(4):
        view.Next()
        time.sleep(3.4)
        base = grab(hwnd)
        bl = red_blobs(base)
        badge_dots = [b for b in bl if 60 < b["area"] < 160]
        print("slide 4: click %d -> badge dots visible=%d" % (attempt + 1, len(badge_dots)))
        if len(badge_dots) >= 2:
            break
    base.save(os.path.join(OUT, "path4_00_built.png"))
    chip = bl[0]                                  # !!MORPH_PRODI 8.45,3.50,2.50,1.05
    sx = (chip["x1"] - chip["x0"] + 1) / 2.50
    sy = (chip["y1"] - chip["y0"] + 1) / 1.05
    ox = chip["x0"] - 8.45 * sx
    oy = chip["y0"] - 3.50 * sy
    print("slide 4: mapping %.2f / %.2f px per inch, origin (%.1f, %.1f)"
          % (sx, sy, ox, oy))
    print("slide 4: dot visible before the click: %s" % (dot_in(bl) is not None))

    view.Next()                                   # S04_SIGNAL motion path (2.8 s)
    t0 = time.time()
    print("slide 4: dot after the click (path = 2.8 s)")

    def report4(t, img, tag):
        d = dot_in(red_blobs(img))
        if d:
            ix = (d["cx"] - ox) / sx
            iy = (d["cy"] - oy) / sy
            print("   t=%.2fs  px=(%6.1f,%6.1f)  slide=(%5.2f, %5.2f) in  area=%d"
                  % (t, d["cx"], d["cy"], ix, iy, d["area"]))
            img.save(os.path.join(OUT, tag + ".png"))
        else:
            print("   t=%.2fs  no dot" % t)

    for i in range(16):
        t = time.time() - t0
        report4(t, grab(hwnd), "path4_%02d_t%.2f" % (i + 1, t))
    time.sleep(0.7)

    # ================= slide 5 =================
    view.GotoSlide(5, True)
    time.sleep(2.5)
    for attempt in range(4):
        view.Next()
        time.sleep(3.8)
        base = grab(hwnd)
        bl = red_blobs(base)
        cta = [b for b in bl if b["area"] > 5000]
        career_dots = [b for b in bl if 60 < b["area"] < 160]
        print("slide 5: click %d -> CTA visible=%s, career dots=%d"
              % (attempt + 1, bool(cta), len(career_dots)))
        if cta and len(career_dots) >= 3:
            break
    base.save(os.path.join(OUT, "path5_00_built.png"))
    cta = cta[0]                                  # S05_CTA_BUTTON 8.80,5.60,3.70,0.52
    sx5 = (cta["x1"] - cta["x0"] + 1) / 3.70
    sy5 = (cta["y1"] - cta["y0"] + 1) / 0.52
    ox5 = cta["x0"] - 8.80 * sx5
    oy5 = cta["y0"] - 5.60 * sy5
    print("slide 5: mapping %.2f / %.2f px per inch, origin (%.1f, %.1f)"
          % (sx5, sy5, ox5, oy5))
    print("slide 5: dot visible before the click: %s" % (dot_in(bl) is not None))

    view.Next()                                   # S05_SIGNAL motion path (1.8 s)
    t0 = time.time()
    print("slide 5: dot after the click (path = 1.8 s):")
    for i in range(14):
        t = time.time() - t0
        img = grab(hwnd)
        d = dot_in(red_blobs(img))
        if d:
            ix = (d["cx"] - ox5) / sx5
            iy = (d["cy"] - oy5) / sy5
            print("   t=%.2fs  px=(%6.1f,%6.1f)  slide=(%5.2f, %5.2f) in  area=%d"
                  % (t, d["cx"], d["cy"], ix, iy, d["area"]))
            img.save(os.path.join(OUT, "path5_%02d_t%.2f.png" % (i + 1, t)))
        else:
            print("   t=%.2fs  no dot" % t)
finally:
    try:
        if show is not None:
            show.View.Exit()
    except Exception:
        pass
    try:
        if pres is not None:
            pres.Close()
    except Exception:
        pass
    app.Quit()
print("done")
