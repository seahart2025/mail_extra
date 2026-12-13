# -*- coding: utf-8 -*-
"""tools/shot_gui.py —— 启动界面并逐页截图（仅供开发自检，交付时可删）。"""
from __future__ import annotations

import sys
from pathlib import Path

BASE = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(BASE))

from ctypes import windll  # noqa: E402

try:
    windll.shcore.SetProcessDpiAwareness(1)
except Exception:
    pass

from PIL import ImageGrab  # noqa: E402
from gui import MainWindow  # noqa: E402

SHOTS = BASE / "tools" / "_shots"
SHOTS.mkdir(parents=True, exist_ok=True)

app = MainWindow()
try:
    dpi = windll.user32.GetDpiForSystem()
    app.tk.call("tk", "scaling", dpi / 72.0)
except Exception:
    pass
app.attributes("-topmost", True)
app.update()

PAGES = [("tab1_mail", app.page_mail), ("tab2_parse", app.page_parse),
         ("tab3_reply", app.page_reply), ("tab4_output", app.page_output),
         ("tab5_run", app.page_run), ("tab6_schedule", app.page_schedule),
         ("tab7_help", app.page_help)]


def grab(name: str) -> None:
    app.update_idletasks()
    app.update()
    x, y = app.winfo_rootx(), app.winfo_rooty()
    w, h = app.winfo_width(), app.winfo_height()
    img = ImageGrab.grab(bbox=(x, y, x + w, y + h))
    path = SHOTS / f"{name}.png"
    img.save(path)
    print(f"{path}  {img.size}")


def step(index: int) -> None:
    if index >= len(PAGES):
        app.destroy()
        return
    name, page = PAGES[index]
    app.notebook.select(page)
    app.update()
    app.after(450, lambda: (grab(name), app.after(120, lambda: step(index + 1))))


app.after(700, lambda: step(0))
app.mainloop()
