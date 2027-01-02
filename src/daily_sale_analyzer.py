"""Daily Sale Analyzer: cleans with the Brand-Model Cleaner's rules, then writes the sellout highlights."""
import base64
import contextlib
import ctypes
import datetime
import html
import http.cookiejar
import io
import json
import multiprocessing
import tkinter as tk
import tkinter.font as tkfont
from concurrent.futures import ProcessPoolExecutor, ThreadPoolExecutor
from concurrent.futures.process import BrokenProcessPool
import os
import subprocess
import sys
import tempfile
import threading
import urllib.error
import urllib.parse
import urllib.request
from tkinter import filedialog


SYNC_TOLERANCE = 10     # a difference from -10 to 10 pesos counts as synced
MINIMAL_SHARE = 0.10    # a gap up to 10% of the actual sellout is called "Minimal"
BULK_UNITS = 5      # same category / product on one receipt
BASKET_UNITS = 5    # units across different categories on one receipt
TOP_BRANDS = 4


STORE_ORDER = [f"{brand} {branch}" for brand, branches in (
    ("ALTITUDE", "ALABANG TOWN CENTER,CLARK,FESTIVAL MALL,GATEWAY MALL,GLORIETTA,GREENBELT 5,MEGAMALL,SM NUVALI,PARK TRIANGLE,PIONEER,RPM,TRINOMA"),
    ("ECOFLOW", "SM CITY BAGUIO,SM CITY CALAMBA,SM CITY CLARK,SM CITY FAIRVIEW,SM CITY TAYTAY,SM DASMA,SM GRAND CENTRAL,SM MALL OF ASIA,SM MARILAO,SM MEGAMALL,SM NORTH EDSA,SM NUVALI,SM PAMPANGA"),
    ("INSTA360", "FESTIVAL MALL,ROBINSON MANILA,SM MALL OF ASIA,SM MEGAMALL,SM NORTH EDSA"),
    ("OURA", "GLORIETTA,SM AURA,SM MOA,SM NUVALI,SMNE"),
    ("RAPTOR", "SM DASMA,FESTIVAL MALL,GATEWAY,GLORIETTA,GRAND CENTRAL,SM NORTH EDSA,UPTOWN MALL"),
    ("RINGCONN", "SM CITY BAGUIO"),
    ("URBAN GADGETS", "ALABANG,BGC,GREENHILLS,MALL OF ASIA,UPTOWN MALL,VERTIS NORTH"),
    ("ZENITH", "EASTWOOD,GLORIETTA,PIONEER,SHANGRI-LA"),
) for branch in branches.split(",")]


def store_name(name):
    """One spelling per store: UG = URBAN GADGETS, OURA SM NORTH EDSA = OURA SMNE."""
    name = " ".join(str(name).split()).upper()
    if name.startswith("UG "):
        name = "URBAN GADGETS " + name[3:]
    return "OURA SMNE" if name == "OURA SM NORTH EDSA" else name


def ordered_stores(found):
    """Every listed store in the fixed order, then any store in the file that is not on the list."""
    return STORE_ORDER + sorted(set(found) - set(STORE_ORDER))


def load_data(path):
    """Runs in a worker process. The Brand-Model workbook goes to a temp folder that is deleted afterwards."""
    import pandas as pd
    import brand_model_cleaner as bm
    df = bm.process_brand_model(path, return_frame=True)
    df["DAY"] = pd.to_datetime(df["RCPT_DATE"], errors="coerce").dt.normalize()
    df = df.dropna(subset=["DAY", "STORE_NAME"])
    df["STORE_NAME"] = df["STORE_NAME"].map(store_name)
    if df.empty:
        raise ValueError("The file has no dated sales rows.")
    return df


def latest_days(df):
    days = sorted(df["DAY"].unique())
    last = days[-1]
    prev = days[-2] if len(days) > 1 else None
    if prev is not None and (prev.year, prev.month) != (last.year, last.month):
        prev = None        # the first day of a month is reported on its own
    return last, prev


def _day(d):
    return f"{d:%B} {d.day}"


def _num(v):
    return f"{v:,.2f}".removesuffix(".00")


def sync_rows(df, actual):
    last, _ = latest_days(df)
    totals = df[df["DAY"] == last].groupby("STORE_NAME")["EXT_PRICE_W_TAX"].sum()
    rows = []
    for store, value in actual.items():
        prism = round(float(totals.get(store, 0)), 2)
        diff = round(prism - value, 2)
        status = ("SYNCED" if abs(diff) <= SYNC_TOLERANCE
                  else "Unsynchronized" if diff < 0 else "For Adjustment")
        rows.append((store, value, prism, diff, status))
    return rows


BULLET, SUB_BULLET = "    •  ", "          ◦  "


def sync_bullets(rows):
    out = []
    for store, actual, prism, diff, status in rows:
        gap = abs(diff)
        if status != "Unsynchronized":
            continue
        if abs(prism) <= SYNC_TOLERANCE:
            text = (f"Their overall sellout from yesterday totaling to {gap:,.2f} did not synchronize "
                    "with the Prism backend.")
        else:
            size = "Minimal unsynchronized" if gap <= actual * MINIMAL_SHARE else "Unsynchronized"
            text = f"{size} sellout totaling to {gap:,.2f}"
        out.append(f"* {store} - {text}")
    if out:
        return out
    return ["No unsynchronized stores." if rows else "No actual sellout was entered."]


def _store_block(store, rows):
    total = rows["EXT_PRICE_W_TAX"].sum()
    out = [f"* {store}", f"   * Total Sellout: {_num(total)}"]
    main = rows[rows["UNIT_TYPE"] == "Main Unit"]
    if main.empty or total <= 0:
        return out
    raptor = store.startswith("RAPTOR")
    tag = main["PRODUCT_TAG"].fillna(main["BRAND"]).fillna("Others")
    main = main.assign(GROUP=tag if raptor else main["LONG_DESCRIPTION"],
                       CATEGORY=tag)

    def with_model(name, lines=main):
        """Raptor categories carry their best-selling model (by sales value) in parentheses."""
        if not raptor:
            return name
        group = lines[lines["GROUP"] == name]
        model = group["LONG_DESCRIPTION"]
        if "MODEL" in group:
            model = group["MODEL"].fillna(model)
        sales = group.groupby(model)["EXT_PRICE_W_TAX"].sum().sort_values(ascending=False)
        if sales.empty:
            return name
        return f"{name} ({'mostly ' if len(sales) > 1 else ''}{sales.index[0]})"

    top = (main.groupby("GROUP")[["EXT_PRICE_W_TAX", "SOLD_QTY"]].sum()
           .sort_values("EXT_PRICE_W_TAX", ascending=False).head(2))
    for i, (name, r) in enumerate(top.iterrows()):
        qty = int(r["SOLD_QTY"])
        units = f"{qty} unit{'s' if qty != 1 else ''}"
        label = f"the {with_model(name)} category" if raptor else f"the {name}"
        if i == 0:
            out.append(f"   * {r['EXT_PRICE_W_TAX'] / total:.2%} of their total sellout was from {label} "
                       f"which sold a total of {units}")
        else:
            out.append(f"   * They also sold {units} of {with_model(name)}")
    for _, receipt in main.dropna(subset=["RECEIPT_NO"]).groupby("RECEIPT_NO"):
        bulk = receipt.groupby("GROUP")["SOLD_QTY"].sum()
        for name, qty in bulk[bulk >= BULK_UNITS].items():
            out.append(f"   * A customer bought a bulk order of {with_model(name, receipt)} totaling to {int(qty)} units")
        mix = receipt.groupby("CATEGORY")["SOLD_QTY"].sum()
        if len(mix) > 1 and mix.sum() >= BASKET_UNITS:
            parts = ", ".join(f"{int(q)} {c}" for c, q in mix.items())
            out.append(f"   * A single customer has purchased a total of {int(mix.sum())} various category units "
                       f"in a single transaction ({parts})")
    return out


def build_report(df, actual, ticked):
    last, prev = latest_days(df)
    cur, old = df[df["DAY"] == last], df[df["DAY"] == prev]
    out = [f"{_day(last)}, {last.year} - Sellout Highlights and Analysis", "", "PRISM Synchronization Issue:", ""]
    out += sync_bullets(sync_rows(df, actual))

    now, before = cur["EXT_PRICE_W_TAX"].sum(), old["EXT_PRICE_W_TAX"].sum()
    out += ["", "SELLOUT HIGHLIGHTS SUMMARY:", ""]
    if prev is None:
        text = f"Yesterday's sellout ({_day(last)}) totaled {_num(now)}."
        best = cur.groupby("BRAND")["EXT_PRICE_W_TAX"].sum().sort_values(ascending=False).head(TOP_BRANDS)
        best = ", ".join(f"{x} ({_num(v)})" for x, v in best.items() if v > 0)
        if best:
            text += f" Top brands were {best}."
    else:
        if before > 0:
            change = now / before - 1
            word = "increased" if change > 0 else "declined" if change < 0 else "not changed"
            text = (f"Yesterday's sellout ({_day(last)}) has {word} by {abs(change):.0%} compared to "
                    f"the sellout of {_day(prev)}.")
        else:
            text = f"Yesterday's sellout totaled {_num(now)}; there is no positive total on {_day(prev)} to compare."
        a = cur.groupby("BRAND")["EXT_PRICE_W_TAX"].sum()
        b = old.groupby("BRAND")["EXT_PRICE_W_TAX"].sum()
        diff = a.sub(b, fill_value=0).sort_values()

        def names(brands):
            return ", ".join(f"{x} ({a.get(x, 0) / b[x] - 1:+.2%})" if b.get(x, 0) > 0 else f"{x} (no prior sales)"
                             for x in brands)

        down = names(diff[diff < 0].head(TOP_BRANDS).index)
        up = names(diff[diff > 0].iloc[::-1].head(TOP_BRANDS).index)
        if down:
            text += f" Brands that contributed to the decline were {down}."
        if up:
            text += f" Brands with the biggest increases were {up}."
    out += [text, "", "Stores that reached their daily targets:", ""]
    for store in ticked:
        out += _store_block(store, cur[cur["STORE_NAME"] == store])
    if not ticked:
        out.append("None selected.")
    return "\n".join(tidy(line) for line in out)


def tidy(line):
    """Turns the draft markers into real bullets, indented by level."""
    if line.startswith("   * "):
        return SUB_BULLET + line[5:]
    if line.startswith("* "):
        return BULLET + line[2:]
    return line


def bold_span(line, number):
    """(start, end) of the part of a report line shown in bold, or None: title, headings and store names."""
    text = line.strip()
    start = len(line) - len(line.lstrip())
    if text and (number == 1 or text.endswith(":")):
        return start, len(line.rstrip())
    if text.startswith("•"):
        start = line.index("•") + 1
        start += len(line[start:]) - len(line[start:].lstrip())
        end = line.find(" - ", start)
        return start, end if end >= 0 else len(line.rstrip())
    return None


def to_html(report):
    """Real nested lists and bold text, so email keeps the layout."""
    out, depth = [], 0
    for number, line in enumerate(report.split("\n"), 1):
        text = line.strip()
        level = 1 if text.startswith("•") else 2 if text.startswith("◦") else 0
        span = bold_span(line, number)
        if span:
            body = (html.escape(line[span[0]:span[1]]).join(("<b>", "</b>"))
                    + html.escape(line[span[1]:].rstrip()))
        else:
            body = html.escape(text[1:].strip() if level else text)
        while depth < level:
            out.append("<ul>")
            depth += 1
        while depth > level:
            out.append("</ul>")
            depth -= 1
        if level:
            out.append(f"<li>{body}</li>")
        elif body:
            out.append(f"<p>{body}</p>")
    return "".join(out) + "</ul>" * depth


def cf_html(fragment):
    """Windows 'HTML Format' clipboard payload: a header of byte offsets, then the page."""
    header = "Version:0.9\r\nStartHTML:{:010}\r\nEndHTML:{:010}\r\nStartFragment:{:010}\r\nEndFragment:{:010}\r\n"
    before = b'<html><body style="font-family:Calibri,Arial,sans-serif"><!--StartFragment-->'
    body = fragment.encode("utf-8")
    after = b"<!--EndFragment--></body></html>"
    start = len(header.format(0, 0, 0, 0))
    first = start + len(before)
    return header.format(start, first + len(body) + len(after), first, first + len(body)).encode() + before + body + after


def copy_rich(window, text, picture=None):
    """Puts both formatted and plain text on the clipboard. False when only plain text could be copied."""
    fragment = to_html(text)
    if picture is not None:        # the graph goes after the summary, above the target achievers
        buf = io.BytesIO()
        picture.save(buf, "PNG")
        tag = f'<p><img width="800" src="data:image/png;base64,{base64.b64encode(buf.getvalue()).decode()}"></p>'
        at = fragment.find("<p><b>Stores that reached")
        fragment = fragment[:at] + tag + fragment[at:] if at >= 0 else fragment + tag
    if sys.platform == "win32":
        user32, kernel32 = ctypes.WinDLL("user32"), ctypes.WinDLL("kernel32")
        for func, res, args in (
                (kernel32.GlobalAlloc, ctypes.c_void_p, (ctypes.c_uint, ctypes.c_size_t)),
                (kernel32.GlobalLock, ctypes.c_void_p, (ctypes.c_void_p,)),
                (kernel32.GlobalUnlock, ctypes.c_int, (ctypes.c_void_p,)),
                (user32.GetParent, ctypes.c_void_p, (ctypes.c_void_p,)),
                (user32.OpenClipboard, ctypes.c_int, (ctypes.c_void_p,)),
                (user32.RegisterClipboardFormatW, ctypes.c_uint, (ctypes.c_wchar_p,)),
                (user32.SetClipboardData, ctypes.c_void_p, (ctypes.c_uint, ctypes.c_void_p))):
            func.restype, func.argtypes = res, args
        formats = ((13, text.replace("\n", "\r\n").encode("utf-16-le") + b"\0\0"),        # CF_UNICODETEXT
                   (user32.RegisterClipboardFormatW("HTML Format"), cf_html(fragment) + b"\0"))
        if user32.OpenClipboard(user32.GetParent(window.winfo_id())):
            try:
                user32.EmptyClipboard()
                done = True
                for kind, data in formats:
                    handle = kernel32.GlobalAlloc(0x0002, len(data))                      # GMEM_MOVEABLE
                    ctypes.memmove(kernel32.GlobalLock(handle), data, len(data))
                    kernel32.GlobalUnlock(handle)
                    done = bool(user32.SetClipboardData(kind, handle)) and done
                if done:
                    return True
            finally:
                user32.CloseClipboard()
    window.clipboard_clear()
    window.clipboard_append(text)
    return False


_cache = {}    # (path, modified time) -> cleaned data, so reopening the same file is instant


_books = {}    # (path, modified time) -> saved cleaned workbook


def save_cleaned(path):
    """Runs in a worker process: the same workbook the Brand-Model Cleaner writes, ready to pivot."""
    import brand_model_cleaner as bm
    return bm.process_brand_model(path)[1]


def parse_amount(text):
    """'₱25,650.00' -> 25650.0; Excel's accounting dash is zero; blank -> None."""
    raw = text.replace("₱", "").replace("PHP", "").replace(",", "").strip()
    if not raw:
        return None
    return 0.0 if raw == "-" else float(raw)


def paste_values(clip, stores, start):
    """{row: text}. A 'store <tab> amount' line goes to that store; a bare amount goes to the next row down."""
    index = {store_name(s): i for i, s in enumerate(stores)}
    out = {}
    for offset, line in enumerate(clip.replace("\r", "").rstrip("\n").split("\n")):
        cells = line.split("\t")
        name = store_name(cells[0])
        row = index.get(name) if len(cells) > 1 else None
        if row is None:
            if len(cells) > 1 and any(c.isalpha() for c in name):
                continue                      # a header or a store that is not in the file
            row = start + offset
        if row < len(stores):
            out[row] = cells[-1].strip()
    return out


def _window(ui, parent, title, width, height, subtitle=""):
    win = ui.ctk.CTkToplevel(parent)
    win.withdraw()
    win.title(title)
    win.configure(fg_color=ui.NAVY_BLUE)
    win.transient(parent)
    try:
        win.iconbitmap(ui.resource_path(os.path.join("assets", "strat_data_cleaner.ico")))
    except Exception:
        pass
    ui.ctk.CTkLabel(win, text=title, font=("Segoe UI", 16, "bold"), text_color=ui.WHITE,
                    anchor="w").pack(fill="x", padx=20, pady=(14, 0))
    if subtitle:
        ui.ctk.CTkLabel(win, text=subtitle, font=("Segoe UI", 11), text_color=ui.MUTED_TEXT, height=18,
                        anchor="w").pack(fill="x", padx=20)
    ui.ctk.CTkFrame(win, height=8, fg_color="transparent").pack()
    ui._show_dialog_settled(win, width, height)
    _dark_titlebar(win)     # no fade: a see-through window on Windows can come back blank after Alt+Tab
    _keep_painted(win)
    return win


_popups = []


def _keep_painted(win):
    """Windows only: redraws every analyzer popup when one gets focus back, so none is left white."""
    if os.name != "nt":
        return
    _popups.append(win)
    pending = []

    def redraw():
        pending.clear()
        _popups[:] = [w for w in _popups if w.winfo_exists()]
        for popup in _popups:
            try:
                user32 = ctypes.windll.user32
                hwnd = user32.GetParent(popup.winfo_id())
                # invalidate + erase + all child widgets + title bar
                user32.RedrawWindow(ctypes.c_void_p(hwnd), None, None, 0x0001 | 0x0004 | 0x0080 | 0x0400)
            except Exception:
                pass

    def schedule(_event=None):
        if not pending:                 # one redraw, however many widgets report the focus
            pending.append(win.after(60, redraw))

    win.bind("<FocusIn>", schedule, add="+")
    win.bind("<Map>", schedule, add="+")


def _alpha(win, value):
    try:
        win.attributes("-alpha", value)
    except Exception:
        pass


def _dark_titlebar(win):
    """Windows only: a dark title bar, like the main window."""
    if os.name != "nt":
        return
    try:
        import ctypes
        win.update_idletasks()
        hwnd = ctypes.windll.user32.GetParent(win.winfo_id())
        on = ctypes.c_int(1)
        for attr in (20, 19):       # 19 is the older Windows 10 number
            if not ctypes.windll.dwmapi.DwmSetWindowAttribute(ctypes.c_void_p(hwnd), attr, ctypes.byref(on), 4):
                break
    except Exception:
        pass


def _dark(ui, widget):
    """Gives widgets still on the default theme the main window's navy colours; explicit colours are kept."""
    ctk = ui.ctk
    theme = ctk.ThemeManager.theme
    field = dict(fg_color=ui.LOG_BG, border_color=ui.BORDER_COLOR)
    for child in widget.winfo_children():
        kind = type(child).__name__
        if kind == "CTkButton" and child.cget("fg_color") == theme[kind]["fg_color"]:
            child.configure(fg_color=ui.SURFACE_BG, hover_color=ui.BORDER_COLOR, text_color=ui.WHITE)
        elif kind == "CTkEntry":
            child.configure(text_color=ui.WHITE, **field)
        elif kind == "CTkTextbox":
            child.configure(text_color=ui.LOG_TEXT, border_width=1, **field)
        elif kind == "CTkOptionMenu":
            child.configure(fg_color=ui.SURFACE_BG, button_color=ui.BORDER_COLOR, button_hover_color=ui.ACCENT_ORANGE,
                            dropdown_fg_color=ui.CARD_BG, dropdown_hover_color=ui.SURFACE_BG,
                            dropdown_text_color=ui.WHITE, text_color=ui.WHITE)
        elif kind == "CTkCheckBox":
            child.configure(fg_color=ui.ACCENT_ORANGE, hover_color=ui.HOVER_ORANGE, border_color=ui.BORDER_COLOR,
                            text_color=ui.WHITE)
        elif kind == "CTkScrollableFrame":
            if child.cget("fg_color") in (theme["CTkFrame"]["fg_color"], theme["CTkFrame"]["top_fg_color"]):
                child.configure(fg_color=ui.NAVY_BLUE)
            child.configure(scrollbar_button_color=ui.SURFACE_BG, scrollbar_button_hover_color=ui.BORDER_COLOR)
        _dark(ui, child)


def _warning(ui, parent, title, message, detail):
    """A pop-up in the app's own theme. It blocks the window behind it until closed (OK, Enter or Esc)."""
    ctk = ui.ctk
    win = _window(ui, parent, title, 480, 230)

    def close(_event=None):
        win.grab_release()
        go_back(win, parent)

    ctk.CTkButton(win, text="OK", width=110, height=34, fg_color=ui.ACCENT_ORANGE, hover_color=ui.HOVER_ORANGE,
                  text_color=ui.WHITE, command=close).pack(side="bottom", anchor="e", padx=20, pady=14)
    card = ctk.CTkFrame(win, fg_color=ui.CARD_BG, border_width=1, border_color=ui.BORDER_COLOR, corner_radius=10)
    card.pack(fill="both", expand=True, padx=20, pady=(10, 0))
    for text, color in ((message, ui.WHITE), (detail, ui.MUTED_TEXT)):
        ctk.CTkLabel(card, text=text, font=("Segoe UI", 12), text_color=color, wraplength=400, justify="left",
                     anchor="w").pack(fill="x", padx=14, pady=(10, 0))
    win.protocol("WM_DELETE_WINDOW", close)
    win.bind("<Escape>", close)
    win.bind("<Return>", close)
    win.grab_set()


def _button(ui, parent, text, command):
    return ui.GradientButton(parent, text=text, fg_color=ui.ACCENT_ORANGE, hover_color=ui.HOVER_ORANGE,
                             gradient_to=ui.ACCENT_GRADIENT_END, corner_radius=8, height=38, width=200,
                             command=command, bg=ui.NAVY_BLUE)


def _secondary(ui, parent, text, command, width=120, height=38):
    return ui.ctk.CTkButton(parent, text=text, command=command, width=width, height=height, corner_radius=8,
                            font=("Segoe UI", 12, "bold"), fg_color=ui.SURFACE_BG,
                            hover_color=ui.BORDER_COLOR, text_color=ui.WHITE)


def _picture_card(ui, body, title, img, copy, indent=0, limit=830):
    """A report picture with its title and Copy button on one row."""
    card = ui.ctk.CTkFrame(body, fg_color=ui.CARD_BG, border_width=1, border_color=ui.BORDER_COLOR,
                           corner_radius=10)
    card.pack(fill="x", padx=(indent, 0), pady=6)
    head = ui.ctk.CTkFrame(card, fg_color="transparent")
    head.pack(fill="x", padx=12, pady=(10, 6))
    ui.ctk.CTkLabel(head, text=title, font=("Segoe UI", 13, "bold"), text_color=ui.WHITE,
                    anchor="w").pack(side="left")
    _secondary(ui, head, "Copy image", copy, width=100, height=28).pack(side="right")
    width = min(limit - indent, img.width)
    ui.ctk.CTkLabel(card, text="", image=ui.ctk.CTkImage(light_image=img, size=(width, img.height * width // img.width))
                    ).pack(anchor="w", padx=12, pady=(0, 12))


def _upload_card(ui, parent, title, hint, command):
    """The main window's upload card: gradient Browse File button, muted text, the whole card clickable."""
    ctk = ui.ctk
    zone = ctk.CTkFrame(parent, fg_color=ui.CARD_BG, corner_radius=12, border_width=1, border_color=ui.BORDER_COLOR)
    zone.grid_columnconfigure(1, weight=1)
    ui.GradientButton(zone, text="Browse File", font=("Segoe UI", 12, "bold"), fg_color=ui.ACCENT_ORANGE,
                      hover_color=ui.HOVER_ORANGE, gradient_to=ui.ACCENT_GRADIENT_END, text_color=ui.WHITE,
                      corner_radius=8, width=132, height=42, command=command, bg=ui.CARD_BG
                      ).grid(row=0, column=0, padx=ui.px(12), pady=ui.px(12))
    label = ctk.CTkLabel(zone, text=f"{title}\n{hint}", font=("Segoe UI", 11), text_color=ui.MUTED_TEXT,
                         anchor="w", justify="left", cursor="hand2")
    label.grid(row=0, column=1, sticky="ew", padx=10)
    text = {"title": title, "hint": hint}

    def change(hot=None, **new):
        text.update(new)
        label.configure(text=f"{text['title']}\n{text['hint']}")
        if hot is not None:
            zone.configure(border_color=ui.HOVER_ORANGE if hot else ui.BORDER_COLOR, border_width=2 if hot else 1)

    zone.change = change
    for widget in (zone, label):
        widget.bind("<Button-1>", lambda _e: command())
        widget.bind("<Enter>", lambda _e: change(hot=True))
        widget.bind("<Leave>", lambda _e: change(hot=False))
    return zone


def _step(ui, parent, number, title):
    """The main window's numbered section header."""
    ctk = ui.ctk
    row = ctk.CTkFrame(parent, fg_color="transparent")
    row.pack(fill="x", padx=20, pady=(4, 4))
    row.grid_columnconfigure(2, weight=1)
    ctk.CTkLabel(row, text=str(number), width=22, height=22, corner_radius=11, fg_color=ui.STEP_TODO_BG,
                 text_color=ui.STEP_TODO_TEXT, font=("Segoe UI", 11, "bold")).grid(row=0, column=0)
    ctk.CTkLabel(row, text=title, font=("Segoe UI", 12, "bold"), text_color=ui.MUTED_TEXT).grid(
        row=0, column=1, padx=(8, 0))
    return row


def _font(size, bold=False):
    from PIL import ImageFont
    for name in (("segoeuib.ttf", "arialbd.ttf", "Arial Bold.ttf", "DejaVuSans-Bold.ttf") if bold
                 else ("segoeui.ttf", "arial.ttf", "Arial.ttf", "DejaVuSans.ttf")):
        try:
            return ImageFont.truetype(name, size)
        except OSError:
            pass
    return ImageFont.load_default()


def _short(v):
    if abs(v) >= 1e6:
        return f"{v / 1e6:.2f}M"
    return f"{v / 1e3:.1f}K" if abs(v) >= 1e3 else f"{v:,.0f}"


def render_trend(df):
    """Line graph of the total sellout of every sales date in the file, as a picture ready to paste."""
    from PIL import Image, ImageDraw
    totals = df.groupby("DAY")["EXT_PRICE_W_TAX"].sum().sort_index()
    days, values = list(totals.index), [float(v) for v in totals]
    w, h, left, right, top, bottom = 1600, 800, 130, 60, 130, 90
    img = Image.new("RGB", (w, h), "white")
    d = ImageDraw.Draw(img)
    d.text((left, 30), "Daily Sellout Trend (PHP)", font=_font(36, True), fill="#0F172A")
    d.text((left, 80), f"{_day(days[0])}, {days[0].year} to {_day(days[-1])}, {days[-1].year}",
           font=_font(22), fill="#64748B")
    low = min(0.0, min(values))
    high = max(0.0, max(values))
    span = (high - low) * 1.12 or 1.0

    def x(i):
        return left + 30 + (w - left - right - 60) * i / max(len(values) - 1, 1)

    def y(v):
        return h - bottom - (h - top - bottom) * (v - low) / span

    for k in range(6):
        v = low + span * k / 5
        d.line([(left, y(v)), (w - right, y(v))], fill="#E2E8F0", width=1)
        d.text((left - 12, y(v)), _short(v), font=_font(20), fill="#64748B", anchor="rm")
    points = [(x(i), y(v)) for i, v in enumerate(values)]
    d.line(points, fill="#2563EB", width=5, joint="curve")

    last = len(values) - 1
    every = max(1, -(-len(values) // 12))      # at most about 12 date labels
    key_points = {0, last, values.index(max(values)), values.index(min(values))}
    for i, (px_, py_) in enumerate(points):
        d.ellipse([px_ - 6, py_ - 6, px_ + 6, py_ + 6], fill="#2563EB", outline="white", width=2)
        if len(values) <= 14 or i in key_points:
            d.text((px_, py_ - 14), _short(values[i]), font=_font(20, True), fill="#0F172A", anchor="ms")
        if (last - i) % every == 0:            # counted from the end so the latest date is always labelled
            d.text((px_, h - bottom + 16), f"{days[i]:%b} {days[i].day}", font=_font(20), fill="#475569",
                   anchor="ma")
    return img


def copy_image(window, img):
    """Puts the picture on the clipboard (Windows and macOS). False when it could not be copied."""
    if sys.platform == "darwin":
        with tempfile.TemporaryDirectory() as folder:
            path = os.path.join(folder, "trend.png")
            img.save(path)
            script = f'set the clipboard to (read (POSIX file "{path}") as «class PNGf»)'
            return subprocess.run(["osascript", "-e", script], capture_output=True).returncode == 0
    if sys.platform != "win32":
        return False
    buf = io.BytesIO()
    img.save(buf, "BMP")
    data = buf.getvalue()[14:]      # CF_DIB is a BMP without its 14-byte file header
    user32, kernel32 = ctypes.WinDLL("user32"), ctypes.WinDLL("kernel32")
    for func, res, args in (
            (kernel32.GlobalAlloc, ctypes.c_void_p, (ctypes.c_uint, ctypes.c_size_t)),
            (kernel32.GlobalLock, ctypes.c_void_p, (ctypes.c_void_p,)),
            (kernel32.GlobalUnlock, ctypes.c_int, (ctypes.c_void_p,)),
            (user32.GetParent, ctypes.c_void_p, (ctypes.c_void_p,)),
            (user32.OpenClipboard, ctypes.c_int, (ctypes.c_void_p,)),
            (user32.SetClipboardData, ctypes.c_void_p, (ctypes.c_uint, ctypes.c_void_p))):
        func.restype, func.argtypes = res, args
    if not user32.OpenClipboard(user32.GetParent(window.winfo_id())):
        return False
    try:
        user32.EmptyClipboard()
        handle = kernel32.GlobalAlloc(0x0002, len(data))
        ctypes.memmove(kernel32.GlobalLock(handle), data, len(data))
        kernel32.GlobalUnlock(handle)
        return bool(user32.SetClipboardData(8, handle))     # 8 = CF_DIB
    finally:
        user32.CloseClipboard()


def open_analyzer(ui, path, preset=None, parent=None):
    """preset = (amounts by store, stores that hit target, note) read from the tracker."""
    ctk = ui.ctk
    win = _window(ui, parent or ui.app, "Daily Insight" if preset else "Daily Sale Analyzer", 620, 620)
    status = ctk.CTkLabel(win, text="Cleaning the file…", font=("Segoe UI", 11), text_color=ui.MUTED_TEXT,
                          anchor="w", justify="left", wraplength=570)
    status.pack(fill="x", padx=20, pady=(2, 8))
    bar = ctk.CTkProgressBar(win, mode="indeterminate", height=4, progress_color=ui.INFO_COLOR)
    bar.pack(fill="x", padx=20)
    bar.start()

    if not preset:
        ctk.CTkButton(win, text="Tracker report…", fg_color=ui.SURFACE_BG,
                      command=lambda: open_tracker(ui, win)).pack(anchor="e", padx=20, pady=6)
        _dark(ui, win)

    def form(df):
        bar.destroy()
        last, _ = latest_days(df)
        stores = ordered_stores(set(df["STORE_NAME"].unique()) | set(preset[0] if preset else ()))
        help_text = (f"Latest date: {_day(last)}. Click the first amount and press Ctrl+V to paste a column "
                     "from Excel. Tick the stores that hit their target.")
        status.configure(text=help_text)
        font = ("Segoe UI", -ui.px(12))
        foot = ctk.CTkFrame(win, fg_color="transparent")
        foot.pack(side="bottom", fill="x", padx=20, pady=14)
        grid = ctk.CTkScrollableFrame(win, fg_color=ui.BORDER_COLOR, corner_radius=8)
        grid.pack(fill="both", expand=True, padx=20)
        grid.grid_columnconfigure(0, weight=1)

        def cell(widget, row, col):
            widget.grid(row=row, column=col, sticky="nsew", padx=(0, 1), pady=(0, 1), ipady=ui.px(4))
            return widget

        for col, name in enumerate(("Store Name", "Actual Sellout")):
            cell(tk.Label(grid, text=name, bg=ui.SURFACE_BG, fg=ui.SECTION_TEXT, anchor="w", padx=ui.px(8),
                          font=font + ("bold",)), 0, col)
        entries, ticks, boxes = [], [], []

        def reveal(widget):
            grid.update_idletasks()
            top = widget.winfo_y() / max(grid.winfo_height(), 1)
            view = grid._parent_canvas.yview()
            if not view[0] <= top < view[1] - 0.05:
                grid._parent_canvas.yview_moveto(max(top - 0.1, 0))

        def focus(i):
            if 0 <= i < len(entries):
                entries[i].focus_set()
                entries[i].select_range(0, "end")
                reveal(entries[i])
            return "break"

        def focus_box(i):
            if 0 <= i < len(boxes):
                boxes[i].focus_set()    # the <FocusIn> binding scrolls it into view
            return "break"

        # header box: ticks every store, or unticks them all when every one is already ticked
        every = tk.IntVar(master=win)       # 0 = none, 1 = all, 2 = some (drawn as mixed)

        def sync(*_):
            on = sum(t.get() for t in ticks)
            every.set(0 if not on else 1 if on == len(ticks) else 2)

        def toggle_all():
            value = not all(t.get() for t in ticks)
            for t in ticks:
                t.set(value)

        def check(row, col, bg, **options):
            return cell(tk.Checkbutton(grid, bg=bg, activebackground=bg, selectcolor=ui.SURFACE_BG,
                                       fg=ui.WHITE, activeforeground=ui.WHITE, bd=0, takefocus=1,
                                       highlightthickness=1, highlightbackground=bg,
                                       highlightcolor=ui.ACCENT_ORANGE, **options), row, col)

        master = check(0, 2, ui.SURFACE_BG, text="Hit target", variable=every, tristatevalue=2,
                       command=toggle_all, font=font + ("bold",))
        master.bind("<FocusIn>", lambda _e: reveal(master))
        master.bind("<Down>", lambda _e: focus_box(0))

        def paste(_event, start):
            try:
                values = paste_values(win.clipboard_get(), stores, start)
            except tk.TclError:
                return "break"
            for i, value in values.items():
                entries[i].delete(0, "end")
                entries[i].insert(0, value)
            status.configure(text=f"Pasted {len(values)} amount(s).")
            return "break"

        for i, store in enumerate(stores):
            bg = ui.CARD_BG if i % 2 else ui.LOG_BG
            cell(tk.Label(grid, text=store, bg=bg, fg=ui.WHITE, anchor="w", padx=ui.px(8), font=font), i + 1, 0)
            entry = cell(tk.Entry(grid, width=16, bg=bg, fg=ui.WHITE, insertbackground=ui.WHITE, relief="flat",
                                  justify="right", font=font, highlightthickness=1,
                                  highlightbackground=bg, highlightcolor=ui.ACCENT_ORANGE), i + 1, 1)
            hit = tk.BooleanVar(master=win)
            box = check(i + 1, 2, bg, variable=hit)
            hit.trace_add("write", sync)
            box.bind("<FocusIn>", lambda e: reveal(e.widget))
            for key, step in (("<Return>", 1), ("<Down>", 1), ("<Up>", -1)):
                box.bind(key, lambda e, j=i + step: focus_box(j))
            entry.bind("<FocusIn>", lambda e: reveal(e.widget))
            entry.bind("<<Paste>>", lambda e, i=i: paste(e, i))
            for key, step in (("<Return>", 1), ("<Down>", 1), ("<Up>", -1)):
                entry.bind(key, lambda e, j=i + step: focus(j))
            entries.append(entry)
            ticks.append(hit)
            boxes.append(box)

        def clear():
            for entry in entries:
                entry.delete(0, "end")
            status.configure(text=help_text)

        def generate():
            actual = {}
            for i, (store, entry) in enumerate(zip(stores, entries)):
                try:
                    value = parse_amount(entry.get())
                except ValueError:
                    status.configure(text=f"{store}: “{entry.get()}” is not a number.")
                    focus(i)
                    return
                if value is not None:
                    actual[store] = value
            reached = [s for s, t in zip(stores, ticks) if t.get()]
            ui.log_message(f"Running sellout report: {len(actual)} store amount(s), "
                           f"{len(reached)} ticked as hit target.")
            show(build_report(df, actual, reached))

        _button(ui, foot, "Generate report", generate).pack(side="right")
        _secondary(ui, foot, "Clear amounts", clear).pack(side="left")
        if preset:
            amounts, hit_stores, note = preset
            for store, entry, hit in zip(stores, entries, ticks):
                if store in amounts:
                    entry.insert(0, f"{amounts[store]:,.2f}")
                hit.set(store in hit_stores)
            status.configure(text=f"{note} PRISM latest date: {_day(last)}. Check both are the same day, "
                                  "then review the amounts and ticks.")
        _dark(ui, win)
        focus(0)

    def show(report):
        out = _window(ui, win, "Sellout Highlights", 920, 620, "Edit the text here before you copy it.")
        foot = ctk.CTkFrame(out, fg_color="transparent")
        foot.pack(side="bottom", fill="x", padx=20, pady=14)
        text = ctk.CTkTextbox(out, font=("Segoe UI", 13), wrap="word", fg_color=ui.LOG_BG,
                              text_color=ui.LOG_TEXT, border_width=1, border_color=ui.BORDER_COLOR)
        text.pack(fill="both", expand=True, padx=20, pady=(8, 0))
        text.insert("1.0", report)
        box = text._textbox
        font = tkfont.Font(family="Segoe UI", size=-ui.px(13))
        box.configure(font=font, spacing1=ui.px(2), spacing3=ui.px(2))
        for tag, mark in (("bullet", BULLET), ("sub", SUB_BULLET)):
            box.tag_configure(tag, lmargin2=font.measure(mark))     # wrapped lines align under the text
        box.tag_configure("head", font=(font.actual("family"), -ui.px(13), "bold"))
        for n, line in enumerate(report.split("\n"), 1):
            tag = "bullet" if line.startswith(BULLET) else "sub" if line.startswith(SUB_BULLET) else None
            if tag:
                box.tag_add(tag, f"{n}.0", f"{n}.end")
            span = bold_span(line, n)
            if span:
                box.tag_add("head", f"{n}.{span[0]}", f"{n}.{span[1]}")

        from PIL import Image, ImageTk
        one_day = latest_days(_cache[key])[1] is None and _cache[key]["DAY"].nunique() < 2
        graph = None if one_day else render_trend(_cache[key])
        if graph:
            width = ui.px(780)
            out.graph_photo = ImageTk.PhotoImage(graph.resize((width, graph.height * width // graph.width),
                                                              Image.LANCZOS), master=out)   # kept so Tk keeps it
            at = box.search("Stores that reached their daily targets:", "1.0") or "end"
            box.insert(at, "\n")
            box.image_create(at, image=out.graph_photo)

        def copy_graph():
            ok = copy_image(out, graph)
            ui.show_toast("Graph copied" if ok else "Could not copy the graph", "success" if ok else "warning")

        def copy():
            rich = copy_rich(out, text.get("1.0", "end-1c"), graph)
            ui.show_toast("Report copied with formatting" if rich else "Report copied as plain text", "success")

        def done():
            # From the tracker, also close the amounts form so Done lands on Tracker Report, like the other reports
            go_back(win, parent) if preset and parent else go_back(out, win)

        _button(ui, foot, "Copy report", copy).pack(side="right")
        _secondary(ui, foot, "Done", done).pack(side="right", padx=10)
        if graph:
            _secondary(ui, foot, "Copy graph", copy_graph).pack(side="right")

        def open_data():
            if os.path.exists(_books.get(key, "")):
                ui._open_path(_books[key])
                return
            data_btn.configure(state="disabled", text="Preparing…")
            pool = ProcessPoolExecutor(1, mp_context=multiprocessing.get_context("spawn"))
            job = pool.submit(save_cleaned, path)
            pool.shutdown(wait=False)

            def wait():
                if not out.winfo_exists():
                    return
                if not job.done():
                    out.after(150, wait)
                    return
                data_btn.configure(state="normal", text="Open cleaned data")
                try:
                    _books[key] = ui.apply_output_settings(job.result(), "Daily Sale Analyzer", path)
                    ui.log_message(f"Saved to: {_books[key]}")
                    ui._open_path(_books[key])
                except Exception as e:
                    ui.log_message(f"Error: could not open the cleaned data: {e}")
                    ui.show_toast("Could not open the cleaned data", "error")

            wait()

        data_btn = _secondary(ui, foot, "Open cleaned data", open_data, width=150)
        data_btn.pack(side="left")
        _dark(ui, out)
        ui.log_message("Success: sellout report generated.")

    key = (path, os.path.getmtime(path))
    if key in _cache:
        form(_cache[key])
        return
    import time
    started = time.time()
    ui.log_message(f"Processing file on '{os.path.basename(path)}' using Daily Sale Analyzer...")
    pool = ProcessPoolExecutor(1, mp_context=multiprocessing.get_context("spawn"))
    job = pool.submit(load_data, path)
    pool.shutdown(wait=False)

    def poll():
        if not win.winfo_exists():
            return
        if not job.done():
            win.after(100, poll)
        elif job.exception():
            bar.destroy()
            status.configure(text=f"Could not analyze the file: {job.exception()}")
            ui.log_message(f"Error: Daily Sale Analyzer: {job.exception()}")
        else:
            _cache[key] = job.result()
            ui.log_message(f"Success: PRISM file loaded, {len(_cache[key]):,} rows "
                           f"({time.time() - started:.1f}s).")
            form(_cache[key])

    poll()


# ---- Tracker report ----
SECTIONS = (  # key, heading in column C, title in the report
    ("channel", "PERFORMANCE BY SALES CHANNEL", "PERFORMANCE BY SALES CHANNEL:"),
    ("sd1", "SALES DIVISION 1", "SD1:"),
    ("sd2", "SALES DIVISION 2", "SD2:"),
    ("sd3", "SALES DIVISION 3", "SD3:"),
    ("rank", "STORE RANKING BY MONTHLY ACHIEVEMENT", "STORE RANKING BY MONTHLY ACHIEVEMENT%:"),
    ("team", "CONSOLIDATED RETAIL PERFORMANCE", "CONSOLIDATED RETAIL PERFORMANCE (By Sales Officer - Specialist)"),
)
INCLUDED = (  # section keys, label, description
    (("channel",), "Channel Performance:", "Breakdown by sales channel"),
    (("sd1", "sd2", "sd3"), "Division Summary:", "Results per Sales Division"),
    (("rank",), "Store Rankings:", "Overall store standings"),
    (("team",), "Team Performance:", "Officer & Specialist metrics"),
)


def build_message(date, keys):
    """The morning message, listing only the ticked sections."""
    lines = ["Good morning, everyone!", "",
             f"Sharing the consolidated store performance report as of {date}, organized for quick reference "
             "and seamless forwarding to executive GCs.", "", "What’s inside:"]
    lines += [f"{BULLET}{label} {about}" for group, label, about in INCLUDED if set(group) & set(keys)]
    return "\n".join(lines)


def bold_part(line):
    """(start, end) of the bold part of a message line, or None."""
    if line.startswith(BULLET):
        end = line.find(":")
        return (len(BULLET), end + 1) if end >= 0 else None
    return (0, len(line)) if line == "What’s inside:" else None


def message_html(message):
    out, listing = [], False
    for line in message.split("\n"):
        bullet = line.strip().startswith("•")
        if bullet != listing:
            out.append("<ul>" if bullet else "</ul>")
            listing = bullet
        span = bold_part(line)
        start, end = span or (0, 0)
        body = html.escape(line[:start]) + (f"<b>{html.escape(line[start:end])}</b>" if span else "") \
            + html.escape(line[end:])
        if bullet:
            out.append(f"<li>{body.replace('•', '', 1).strip()}</li>")
        else:
            out.append(f"<p>{body or '&nbsp;'}</p>")
    return "".join(out) + ("</ul>" if listing else "")


def go_back(window, parent):
    """Done: closes this preview only and returns to the window it came from."""
    window.destroy()
    if parent.winfo_exists():
        parent.lift()
        parent.focus_force()


def _fetch(url):
    """The bytes behind url. Python on a Mac often has no root certificates, so certifi's bundle is used when present,
    and the system curl (which uses the macOS certificates) is the last resort. Certificates are always checked."""
    import ssl
    context = ssl.create_default_context()
    if sys.platform == "darwin":
        try:
            import certifi
            context.load_verify_locations(certifi.where())
        except ImportError:
            pass
    opener = urllib.request.build_opener(urllib.request.HTTPSHandler(context=context),
                                         urllib.request.HTTPCookieProcessor(http.cookiejar.CookieJar()))
    try:
        with opener.open(urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0"}), timeout=90) as resp:
            return resp.read()
    except urllib.error.URLError as e:
        if sys.platform != "darwin" or "CERTIFICATE_VERIFY_FAILED" not in str(e):
            raise
    with tempfile.TemporaryDirectory() as folder:      # the empty cookie file keeps SharePoint's sign-in cookies
        done = subprocess.run(["curl", "-fsSL", "--max-time", "90", "-A", "Mozilla/5.0", "-b", "",
                               "-c", os.path.join(folder, "cookies"), url], capture_output=True, timeout=100)
    if done.returncode:
        raise IOError("Could not download the file: " + done.stderr.decode(errors="replace").strip()[:200])
    return done.stdout


# Used when Excel cannot open the address itself: open it like "Open in Desktop App", then wait for the workbook
DESKTOP_PS = r"""
    if ($xl) {
      try { if ($xl.Workbooks.Count -eq 0) { $xl.Quit() } } catch {}
      try { $null = [Runtime.InteropServices.Marshal]::ReleaseComObject($xl) } catch {}
    }
    $xl = $null; $own = $false   # the workbook opened below stays open for the next check or post
    Add-Type -TypeDefinition @'
using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using System.Text;
public static class ExcelWindows {
  delegate bool Callback(IntPtr h, IntPtr l);
  [DllImport("user32.dll")] static extern bool EnumWindows(Callback c, IntPtr l);
  [DllImport("user32.dll")] static extern bool EnumChildWindows(IntPtr p, Callback c, IntPtr l);
  [DllImport("user32.dll", CharSet = CharSet.Unicode)] static extern int GetClassName(IntPtr h, StringBuilder s, int n);
  [DllImport("oleacc.dll")] static extern int AccessibleObjectFromWindow(IntPtr h, uint id, ref Guid iid,
    [MarshalAs(UnmanagedType.IDispatch)] out object o);
  [DllImport("user32.dll")] static extern bool SetWindowPos(IntPtr h, IntPtr after, int x, int y, int cx, int cy, uint flags);
  public static void SendBack(long h) { SetWindowPos(new IntPtr(h), new IntPtr(1), 0, 0, 0, 0, 0x13); }
  public static object[] All() {
    var found = new List<object>();
    EnumWindows((top, x) => {
      EnumChildWindows(top, (h, y) => {
        var name = new StringBuilder(64);
        GetClassName(h, name, 64);
        if (name.ToString() == "EXCEL7") {
          var iid = new Guid("00020400-0000-0000-C000-000000000046");
          object o;
          if (AccessibleObjectFromWindow(h, 0xFFFFFFF0, ref iid, out o) == 0) found.Add(o);
        }
        return true;
      }, IntPtr.Zero);
      return true;
    }, IntPtr.Zero);
    return found.ToArray();
  }
}
'@
    function Find-Book {
      foreach ($window in [ExcelWindows]::All()) {
        try { $book = $window.Parent; if ([Uri]::UnescapeDataString($book.Name) -eq $file) { return $book } } catch {}
      }
    }
    $wb = Find-Book
    if (-not $wb) {
      $opened = $true
      Start-Process ('ms-excel:ofe|u|' + $job.path.Replace(' ', '%20'))
      foreach ($try in 1..90) {
        Start-Sleep -Seconds 1
        $wb = Find-Book
        if ($wb) { Start-Sleep -Seconds 3; break }
      }
    }
    if (-not $wb) { throw "$file did not open. Check Excel for a sign-in or Enable Editing prompt, then try again." }
    $xl = $wb.Application
    function Count-Shown { @($xl.Workbooks | Where-Object { $_.Windows.Count -and $_.Windows.Item(1).Visible }).Count }
    foreach ($try in 1..60) {   # a workbook that has only just opened refuses commands until it has loaded
      try { if ($xl.Ready -and $wb.Worksheets.Count -gt 0) { break } } catch {}
      Start-Sleep -Seconds 1
    }
    if ($opened) { try { [ExcelWindows]::SendBack($wb.Windows.Item(1).Hwnd) } catch {} }   # behind the app
"""

# Saves a copy of a signed-in SharePoint file through Excel; a plain download only reaches "anyone with the link" shares
COPY_PS = r"""
$ErrorActionPreference = 'Stop'
$job = $env:TRACKER_JOB | ConvertFrom-Json
$file = [Uri]::UnescapeDataString(($job.path -split '/')[-1])
$xl = $null; $wb = $null; $own = $false; $opened = $false; $ok = $false
try {
  $xl = [Runtime.InteropServices.Marshal]::GetActiveObject('Excel.Application')
  $wb = @($xl.Workbooks | Where-Object { [Uri]::UnescapeDataString($_.Name) -eq $file })[0]
} catch {}
try {
  if (-not $wb) {
    $own = $true
    $xl = New-Object -ComObject Excel.Application
    $xl.Visible = $true; $xl.DisplayAlerts = $false; $xl.AutomationSecurity = 3
    try { if ([Uri]::UnescapeDataString($job.path).Length -gt 218) { throw 'too long' }; $wb = $xl.Workbooks.Open($job.path, 0, $true) }
    catch {__OPEN_DESKTOP__    }
  }
  foreach ($try in 1..30) {
    try { $wb.SaveCopyAs($job.copy); $ok = $true; break } catch { if ($try -eq 30) { throw }; Start-Sleep -Seconds 1 }
  }
} finally {
  if ($wb -and ($own -or ($opened -and $ok -and -not $job.keep))) {
    foreach ($try in 1..10) { try { $wb.Close($false); break } catch { Start-Sleep -Seconds 1 } }
    try {   # quit unless another workbook is on screen (hidden ones such as PERSONAL.XLSB do not count)
      if (@($xl.Workbooks | Where-Object { $_.Windows.Count -and $_.Windows.Item(1).Visible }).Count -eq 0) { $xl.Quit() }
    } catch {}
  } elseif ($opened) { try { $xl.WindowState = -4143 } catch {} }   # failed: show it
}
"""


COPY_PS = COPY_PS.replace("__OPEN_DESKTOP__", DESKTOP_PS)


# macOS: open like "Open in Desktop App", save a temporary copy, then close that copy (the online file is untouched)
MAC_COPY_SCRIPT = """
on run argv
    set {link, bookName, copyPath} to {item 1 of argv, item 2 of argv, item 3 of argv}
    tell application "Microsoft Excel"
        if my isOpen(bookName) then
            -- already open (often left over from an earlier try): reopen it, unless closing would lose edits
            if not (saved of workbook bookName) then error bookName & " has unsaved changes in Excel. Save or close it, then try again."
            close workbook bookName saving no
            delay 2
        end if
    end tell
    do shell script "open " & quoted form of ("ms-excel:ofe|u|" & link)
    set found to false
    repeat 90 times
        delay 1
        tell application "Microsoft Excel"
            if my isOpen(bookName) then set found to true
        end tell
        if found then exit repeat
    end repeat
    if not found then error bookName & " did not open. Answer any Excel prompt, then check again."
    delay 3
    tell application "Microsoft Excel"
        if copyPath ends with ".xlsm" then
            save workbook as (workbook bookName) filename copyPath file format macro enabled XML file format
        else
            save workbook as (workbook bookName) filename copyPath file format Excel XML file format
        end if
        set copyName to do shell script "basename " & quoted form of copyPath
        close workbook copyName saving no
    end tell
end run

-- Excel for Mac can reject "exists workbook", so look through the names of the open workbooks instead
on isOpen(bookName)
    try
        tell application "Microsoft Excel" to set openNames to name of every workbook
        return openNames contains bookName
    end try
    return false
end isOpen
"""
_excel_lock = threading.Lock()


def direct_address(link):
    """The file's own address (no ?web=1) for a path link to a SharePoint workbook; None for a share link."""
    parts = urllib.parse.urlsplit(link.strip())
    if (parts.scheme != "https" or not parts.netloc.lower().endswith(".sharepoint.com")
            or "/:" in parts.path or not parts.path.lower().endswith((".xlsx", ".xlsm"))):
        return None
    return urllib.parse.urlunsplit(parts._replace(query="", fragment=""))


# Presses OK on Excel's circular reference warning, and on no other box. Runs beside an Excel job.
CIRCULAR_PS = r"""
Add-Type -AssemblyName UIAutomationClient, UIAutomationTypes
$auto = [System.Windows.Automation.AutomationElement]
$all = [System.Windows.Automation.Condition]::TrueCondition
$until = (Get-Date).AddMinutes(9)
while ((Get-Date) -lt $until) {
  Start-Sleep -Milliseconds 500
  foreach ($excel in @(Get-Process EXCEL -ErrorAction SilentlyContinue)) {
    try {
      $mine = New-Object System.Windows.Automation.PropertyCondition($auto::ProcessIdProperty, $excel.Id)
      foreach ($top in $auto::RootElement.FindAll('Children', $mine)) {
        foreach ($box in @($top) + @($top.FindAll('Children', $all))) {
          if ($box.Current.ClassName -notin 'NUIDialog', '#32770') { continue }
          $parts = @($box.FindAll('Descendants', $all))
          if ((($parts | ForEach-Object { $_.Current.Name }) -join ' ') -notmatch 'circular reference') { continue }
          $ok = $parts | Where-Object { $_.Current.Name -eq 'OK' } | Select-Object -First 1
          if ($ok) { $ok.GetCurrentPattern([System.Windows.Automation.InvokePattern]::Pattern).Invoke() }
        }
      }
    } catch {}
  }
}
"""


@contextlib.contextmanager
def ok_circular():
    watcher = None
    if sys.platform == "win32":
        watcher = subprocess.Popen(["powershell", "-NoProfile", "-STA", "-Command", CIRCULAR_PS],
                                   stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL,
                                   creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
    try:
        yield
    finally:
        if watcher:
            watcher.kill()


@ok_circular()
def copy_with_excel(address, keep=False):
    if sys.platform not in ("win32", "darwin"):
        raise ValueError("This link needs desktop Excel. Use Browse instead.")
    folder = tempfile.mkdtemp()        # the copy's name is unique, as Excel cannot hold two books of one name
    path = os.path.join(folder, "copy-" + os.path.basename(folder) + os.path.splitext(address)[1].lower())
    if sys.platform == "darwin":
        link = address.replace(" ", "%20")
        name = urllib.parse.unquote(link.rsplit("/", 1)[-1])
        done = subprocess.run(["osascript", "-", link, name, path], input=MAC_COPY_SCRIPT, capture_output=True,
                              text=True, timeout=240)
        if done.returncode or not os.path.exists(path):
            error = done.stderr.strip()
            if "-1743" in error:
                error = "Allow this app to control Microsoft Excel in System Settings > Privacy & Security > Automation."
            raise ValueError("Excel for Mac could not copy the file. " + error[:300])
        return path
    done = subprocess.run(["powershell", "-NoProfile", "-STA", "-Command", COPY_PS], capture_output=True, text=True,
                          env=dict(os.environ, TRACKER_JOB=json.dumps({"path": address, "copy": path, "keep": keep})),
                          timeout=240, creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
    if done.returncode or not os.path.exists(path):
        raise ValueError("Excel could not open the link. Check that Excel is signed in to your work account. "
                         + done.stderr.strip()[:200])
    return path


def download(link, keep=False):
    """A path link is copied through Excel; an 'anyone with the link' share is downloaded."""
    address = direct_address(link)
    if address:
        with _excel_lock:              # Excel opens one link at a time, or the second request gets lost
            try:
                return copy_with_excel(address, keep)
            except (ValueError, subprocess.TimeoutExpired):
                if sys.platform != "win32":
                    raise      # on a Mac the file is now open, so the first message is the useful one
                return copy_with_excel(address, keep)      # the first try often only gets the file open
    parts = urllib.parse.urlsplit(link.strip())
    query = urllib.parse.parse_qsl(parts.query) + [("download", "1")]
    url = urllib.parse.urlunsplit(parts._replace(query=urllib.parse.urlencode(query)))
    data = _fetch(url)
    if data[:2] != b"PK":
        raise ValueError("The link did not return a workbook. Download it and use Browse instead.")
    path = os.path.join(tempfile.mkdtemp(), "tracker.xlsx")
    with open(path, "wb") as f:
        f.write(data)
    return path


def sheet_list(path):
    import openpyxl
    wb = openpyxl.load_workbook(path, read_only=True)
    try:
        return {ws.title + ("" if ws.sheet_state == "visible" else "  (hidden)"): ws.title for ws in wb.worksheets}
    finally:
        wb.close()


def find_ranges(path, sheet):
    """{key: 'C10:Q87'} for every section heading found on the sheet."""
    import openpyxl
    from openpyxl.utils import get_column_letter
    ws = openpyxl.load_workbook(path, data_only=True)[sheet]
    text = {r: " ".join(str(ws.cell(r, 3).value or "").split()).upper() for r in range(1, ws.max_row + 1)}
    starts = {}
    for key, head, _ in SECTIONS:
        for r, t in text.items():
            if t.startswith(head) and not t.endswith("TOTAL"):
                starts[key] = r
                break
    stops = set(starts.values()) | {r for r, t in text.items() if t in ("CHANNEL", "PERFORMANCE BY SALES DIVISION")}
    out = {}
    for key, first in starts.items():
        # the channel table has its own "Channel" header two rows under the title
        limit = min([r for r in stops if r > first + 3] + [ws.max_row + 1, first + 120])
        last, right = first, 3
        for r in range(first, limit):
            used = [c for c in range(3, 21) if ws.cell(r, c).value not in (None, "")]
            if used:
                if key == "team" and r - last > 3:
                    break
                last, right = r, max(right, used[-1])
        for m in ws.merged_cells.ranges:
            if m.min_row <= last and m.max_row >= first and m.min_col <= right < m.max_col <= 20:
                right = m.max_col
        out[key] = f"C{first}:{get_column_letter(right)}{last}"
    return out


PS = """
$ErrorActionPreference = 'Stop'
$job = $env:TRACKER_JOB | ConvertFrom-Json
$xl = New-Object -ComObject Excel.Application
try {
  $xl.Visible = $true; $xl.DisplayAlerts = $false; $xl.AutomationSecurity = 3
  $wb = $xl.Workbooks.Open($job.path, 0, $true)
  $ws = $wb.Worksheets.Item($job.sheet)
  $ws.Visible = -1
  if ($job.hide -or $job.blank) { if ($ws.ProtectContents) { $ws.Unprotect('') } }
  foreach ($c in $job.hide) { $ws.Columns.Item([int]$c).Hidden = $true }
  foreach ($a in $job.blank) { $null = $ws.Range($a).MergeArea.ClearContents() }
  $tmp = $xl.Workbooks.Add()
  foreach ($s in $job.sections) {
    $r = $ws.Range($s.range)
    $r.CopyPicture(1, 2)
    $co = $tmp.Worksheets.Item(1).ChartObjects().Add(0, 0, $r.Width, $r.Height)
    $co.Activate()
    Start-Sleep -Milliseconds 400
    $co.Chart.Paste()
    $null = $co.Chart.Export($s.file, 'PNG')
    $co.Delete()
  }
  $tmp.Close($false); $wb.Close($false)
} finally { $xl.Quit() }
"""


MONEY_HEADERS = {"DAILY SALES", "DAILY TARGET", "MTD SALES", "MTD TARGET", "MONTHLY TARGET",
                 "PROJECTED MONTH-END SALES"}


class NotUpdated(ValueError):
    """The executive file has no daily total for yesterday yet."""


def check_updated(path, day):
    """Raises NotUpdated unless the month sheet for `day` has a Daily Total above zero in that date's row.
    The sheet and both columns are found by name and header, because the columns move from month to month."""
    import openpyxl
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    try:
        month = f"{day:%b}".upper()
        sheet = next((n for n in wb.sheetnames
                      if (w := n.upper().split()) and len(w) == 2 and w[0].startswith(month) and w[1] == str(day.year)), None)
        if sheet is None:
            raise NotUpdated(f"There is no sheet for {day:%B %Y} yet.")
        date_col = total_col = None
        total = None
        for row in wb[sheet].iter_rows(max_row=45, values_only=True):
            for i, value in enumerate(row):
                word = value.strip().upper() if isinstance(value, str) else None
                if word == "DATE" and date_col is None:
                    date_col = i
                elif word == "DAILY TOTAL" and total_col is None:
                    total_col = i
            if None not in (date_col, total_col) and len(row) > max(date_col, total_col):
                found = row[date_col]
                if isinstance(found, datetime.datetime) and found.date() == day:
                    total = row[total_col]
                    break
    finally:
        wb.close()
    if date_col is None or total_col is None:
        raise ValueError(f"The “Date” or “Daily Total” column was not found on “{sheet.strip()}”.")
    if not isinstance(total, (int, float)) or total <= 0:
        raise NotUpdated(f"“{sheet.strip()}” has no daily total for {day:%B} {day.day}, {day.year}.")


def tracker_sellout(path, sheet):
    """({store: daily sales}, {stores at 100% or more}) from the tracker's channel table."""
    import openpyxl
    ws = openpyxl.load_workbook(path, data_only=True)[sheet]

    def text(r, c):
        return " ".join(str(ws.cell(r, c).value or "").split()).upper()

    def column(rows, title):
        return next(((r, c) for r in rows for c in range(1, 21) if text(r, c) == title), (None, None))

    head, sales = column(range(2, 20), "DAILY SALES")
    if head is None:
        raise ValueError("No “Daily Sales” column on this sheet.")
    name_col = column((head, head - 1), "STORE NAME")[1]
    rate = column((head,), "DAILY ACHIEVEMENT %")[1]
    if name_col is None or rate is None:
        raise ValueError("The “Store Name” or “Daily Achievement %” column was not found.")
    amounts, hit = {}, set()
    for r in range(head + 1, ws.max_row + 1):
        if text(r, 3).startswith("PERFORMANCE BY SALES DIVISION"):
            break
        name = text(r, name_col)
        value, share = ws.cell(r, sales).value, ws.cell(r, rate).value
        if not name or "TOTAL" in name + text(r, 2) or not isinstance(value, (int, float)):
            continue
        name = store_name(name)
        amounts[name] = float(value)
        if isinstance(share, (int, float)) and share >= 1:
            hit.add(name)
    if not amounts:
        raise ValueError("No daily sales were found on this sheet. Save the tracker in Excel and try again.")
    return amounts, hit


def employee_message(date, stores):
    short = f"{date:%b} {date.day}"
    lines = ["Good morning, team", "ENABLE RETAIL!", "",
             f"Sharing the sales performance for Enable and UG stores from yesterday ({date:%m/%d/%Y})", "",
             f"🎯 Daily Target Achievers ({short}):", ""]
    lines += [f"{BULLET}{name}" for name in stores] or [f"No store reached 100% on {short}."]
    return "\n".join(lines)


def employee_capture(path, sheet):
    """One picture of the dashboard for staff: Daily Sales and other peso columns hidden."""
    import openpyxl
    from openpyxl.utils import get_column_letter
    ws = openpyxl.load_workbook(path, data_only=True)[sheet]

    def text(r, c):
        return " ".join(str(ws.cell(r, c).value or "").split()).upper()

    head = next((r for r in range(2, 15) if any(text(r, c) == "DAILY SALES" for c in range(1, 21))), None)
    if head is None:
        raise ValueError("No “Daily Sales” header on this sheet, so no picture was taken.")
    right = 2
    for c in range(2, 30):
        if text(head, c) or text(head - 1, c):
            if c - right > 2:        # helper tables to the right of the dashboard are left out
                break
            right = c
    for m in ws.merged_cells.ranges:
        if m.min_row in (head - 1, head) and m.min_col <= right < m.max_col:
            right = m.max_col
    last = max(r for r in range(head, ws.max_row + 1) if text(r, 2) or text(r, 3))
    hide = [c for c in range(2, right + 1) if text(head, c) in MONEY_HEADERS]
    blank = [f"{get_column_letter(c)}{r}" for r in range(1, head) for c in range(1, right + 1)
             if "WILL BE HIDDEN" in text(r, c)]
    top = next(r for r in range(1, head) if any(text(r, c) for c in range(2, right + 1)))
    file = os.path.join(tempfile.mkdtemp(), "employee_dashboard.png")
    rate = next((c for c in range(2, right + 1) if text(head, c) == "DAILY ACHIEVEMENT %"), None)
    if rate is None:
        raise ValueError("No “Daily Achievement %” header on this sheet.")
    achievers = []
    for r in range(head + 1, last + 1):
        value, name = ws.cell(r, rate).value, text(r, 3)
        if name and "TOTAL" not in name + text(r, 2) and isinstance(value, (int, float)) and value >= 1:
            achievers.append(name)
    # the date typed on the sheet ("Sellout for the date"), else yesterday
    date = next((v for r in range(1, head) for c in range(1, right + 1)
                 if isinstance(v := ws.cell(r, c).value, datetime.datetime)),
                datetime.date.today() - datetime.timedelta(days=1))
    run_excel({"path": os.path.abspath(path), "sheet": sheet, "hide": hide, "blank": blank,
               "sections": [{"range": f"B{top}:{get_column_letter(right)}{last}", "file": file}]})
    return file, employee_message(date, achievers)


def show_employee(ui, parent, file, message):
    import shutil
    from PIL import Image
    ctk = ui.ctk
    with Image.open(file) as source:
        img = source.convert("RGB")
    out = _window(ui, parent, "Employee Dashboard", 940, 680, "Check the message and picture before posting.")
    foot = ctk.CTkFrame(out, fg_color="transparent")
    foot.pack(side="bottom", fill="x", padx=20, pady=12)
    body = ctk.CTkScrollableFrame(out)
    body.pack(fill="both", expand=True, padx=20, pady=8)
    text = ctk.CTkTextbox(body, height=240, wrap="word", font=("Segoe UI", 13))
    text.pack(fill="x", pady=(0, 10))
    text.insert("1.0", message)

    def copy_message():
        out.clipboard_clear()
        out.clipboard_append(text.get("1.0", "end-1c"))
        ui.show_toast("Message copied", "success")

    def copy_all():
        words = text.get("1.0", "end-1c")
        with open(file, "rb") as f:
            data = base64.b64encode(f.read()).decode()
        fragment = message_html(words) + f'<p><img width="{min(900, img.width)}" src="data:image/png;base64,{data}"></p>'
        ok = copy_html(out, fragment, words)
        ui.show_toast("Message and picture copied" if ok else "Could not copy. Copy each part instead",
                      "success" if ok else "warning")

    width = min(860, img.width)
    def copy():
        ok = copy_image(out, img)
        ui.show_toast("Picture copied" if ok else "Could not copy. Use Save PNG", "success" if ok else "warning")

    def save():
        target = filedialog.asksaveasfilename(parent=out, defaultextension=".png",
                                              initialfile="employee_dashboard.png",
                                              filetypes=(("PNG image", "*.png"),))
        if target:
            shutil.copyfile(file, target)

    _picture_card(ui, body, "Dashboard picture", img, copy)

    _button(ui, foot, "Copy all", copy_all).pack(side="right")
    _secondary(ui, foot, "Done", lambda: go_back(out, parent)).pack(side="right", padx=10)
    _secondary(ui, foot, "Copy message", copy_message).pack(side="left")
    _secondary(ui, foot, "Save PNG", save).pack(side="left", padx=10)
    _dark(ui, out)


MAC_SCRIPT = """
on run argv
    set {bookPath, sheetName, hideList, blankList} to {item 1 of argv, item 2 of argv, item 3 of argv, item 4 of argv}
    set AppleScript's text item delimiters to ","
    set hideCells to text items of hideList
    set blankCells to text items of blankList
    set bookName to do shell script "basename " & quoted form of bookPath
    set stepName to "opening the file in Excel"
    tell application "Microsoft Excel"
        activate
        open workbook workbook file name bookPath read only true
        -- opening can take a while (large file, or a Grant File Access prompt)
        repeat 60 times
            if my isOpen(bookName) then exit repeat
            delay 1
        end repeat
        if not (my isOpen(bookName)) then error "Excel did not open " & bookName & ". Allow file access if Excel asks."
        set wb to workbook bookName
        try
            set stepName to "finding the sheet " & sheetName
            set ws to worksheet sheetName of wb
            set stepName to "showing the sheet"
            set visible of ws to sheet visible
            activate object ws
            try
                unprotect ws password ""
            end try
            set stepName to "hiding the money columns"
            repeat with a in hideCells
                if (a as text) is not "" then set hidden of entire column of range (a as text) of ws to true
            end repeat
            set stepName to "clearing the hidden note"
            repeat with a in blankCells
                if (a as text) is not "" then clear contents (merge area of range (a as text) of ws)
            end repeat
            repeat with i from 5 to (count of argv) by 2
                set stepName to "copying the picture of " & (item i of argv)
                copy picture (range (item i of argv) of ws) appearance screen format bitmap
                delay 0.6
                set stepName to "saving the picture of " & (item i of argv)
                my savePicture(item (i + 1) of argv)
            end repeat
            close wb saving no
        on error errText number errNum
            close wb saving no
            error "While " & stepName & ": " & errText number errNum
        end try
    end tell
end run

-- Excel for Mac can reject "exists workbook", so look through the names of the open workbooks instead
on isOpen(bookName)
    try
        tell application "Microsoft Excel" to set openNames to name of every workbook
        return openNames contains bookName
    end try
    return false
end isOpen

on savePicture(target)
    try
        my writeData(the clipboard as «class PNGf», target)
    on error
        -- some Excel versions only put a TIFF picture on the clipboard, so convert that to PNG
        set tiffPath to target & ".tiff"
        my writeData(the clipboard as TIFF picture, tiffPath)
        do shell script "sips -s format png " & quoted form of tiffPath & " --out " & quoted form of target
    end try
end savePicture

on writeData(theData, target)
    set f to open for access (POSIX file target) with write permission
    set eof f to 0
    write theData to f
    close access f
end writeData
"""


def _white_background(path):
    """Excel for Mac leaves cells with no fill see-through; the sheet shows them white."""
    from PIL import Image
    with Image.open(path) as source:
        picture = source.convert("RGBA")
    page = Image.new("RGBA", picture.size, "white")
    page.alpha_composite(picture)
    page.convert("RGB").save(path, "PNG")


def run_excel_mac(job):
    from openpyxl.utils import get_column_letter
    args = [job["path"], job["sheet"], ",".join(f"{get_column_letter(c)}1" for c in job.get("hide", [])),
            ",".join(job.get("blank", []))]
    for section in job["sections"]:
        args += [section["range"], section["file"]]
    done = subprocess.run(["osascript", "-"] + args, input=MAC_SCRIPT, capture_output=True, text=True, timeout=240)
    if done.returncode:
        error = done.stderr.strip()
        if "-1743" in error:
            error = "Allow this app to control Microsoft Excel in System Settings > Privacy & Security > Automation."
        raise RuntimeError("Excel could not take the pictures: " + error[:300])
    for section in job["sections"]:
        _white_background(section["file"])


def run_excel(job):
    if sys.platform == "darwin":
        return run_excel_mac(job)
    done = subprocess.run(["powershell", "-NoProfile", "-STA", "-Command", PS], capture_output=True, text=True,
                          env=dict(os.environ, TRACKER_JOB=json.dumps(job)), timeout=240,
                          creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
    if done.returncode:
        raise RuntimeError("Excel could not take the pictures: " + done.stderr.strip()[:300])


# Post Sales: copies the "Daily Sales" column into yesterday's row of the table at W1:W34 and to its right.
# Excel opens the online tracker itself, signed in as the Office user, so it can save back to SharePoint.
POST_PS = r"""
$ErrorActionPreference = 'Stop'
$job = $env:TRACKER_JOB | ConvertFrom-Json
$xl = $null
$wb = $null
$own = $false
$autosave = $null
$posted = $false; $opened = $false; $ok = $false
# Use the tracker if it is already open in Excel; only open the address when it is not
$file = [Uri]::UnescapeDataString(($job.path -split '/')[-1])
try {
  $xl = [Runtime.InteropServices.Marshal]::GetActiveObject('Excel.Application')
  $wb = @($xl.Workbooks | Where-Object { [Uri]::UnescapeDataString($_.Name) -eq $file })[0]
} catch {}
function text($r, $c) { (([string]$ws.Cells.Item($r, $c).Value2) -replace '\s+', ' ').Trim() }
try {
  if (-not $wb) {
    $own = $true
    $xl = New-Object -ComObject Excel.Application
    $xl.Visible = $true; $xl.DisplayAlerts = $false; $xl.AutomationSecurity = 3   # visible: a sign-in may be asked
    try { if ([Uri]::UnescapeDataString($job.path).Length -gt 218) { throw 'too long' }; $wb = $xl.Workbooks.Open($job.path, 0, (-not $job.write)) }   # 0 = keep the saved values of linked formulas
    catch {__OPEN_DESKTOP__    }
  }
  if ($job.write) {
    if ($wb.ReadOnly) { try { $wb.LockServerFile() } catch {} }
    if ($wb.ReadOnly) { throw 'Excel opened the link read-only. Check that your Office account can edit the tracker.' }
    try { $autosave = $wb.AutoSaveOn; $wb.AutoSaveOn = $false } catch {}   # save once, after the sheet is protected again
  }
  $ws = @($wb.Worksheets | Where-Object { $_.Name.Trim() -eq $job.sheet })[0]
  if (-not $ws) { throw "There is no $($job.sheet) sheet." }

  $head = 0
  foreach ($r in 1..30) { foreach ($c in 1..20) { if (-not $head -and (text $r $c) -eq 'Daily Sales') { $head = $r; $salesCol = $c } } }
  if (-not $head) { throw 'The Daily Sales header was not found.' }
  $sales = @{}
  foreach ($r in ($head + 1)..($head + 100)) {
    if ((text $r 3) -like '*GRAND TOTAL*') { break }
    $name = text $r 4
    if ($name -and $name -notlike '*Total*') {
      $v = $ws.Cells.Item($r, $salesCol).Value2
      if ($v -is [string] -and $v -match '^\s*[-.\u2013\u2014]+\s*$') { $v = [double]0 }   # "-" or "." typed for no sellout
      if ($v -isnot [double]) { throw "Daily Sales for $name is blank or an error." }
      $sales[$name] = $v
    }
  }

  if ((text 2 23) -ne 'Date') { throw 'Cell W2 is not Date. The layout has changed.' }
  $row = 0
  foreach ($r in 4..34) { if ($ws.Cells.Item($r, 23).Value2 -eq $job.date) { $row = $r; break } }
  if (-not $row) { throw 'Yesterday was not found in W4:W34.' }

  $cells = @(); $used = @{}; $c = 24
  while (text 3 $c) {
    $name = text 3 $c
    if (-not $sales.ContainsKey($name)) { throw "$name is in row 3 but not in the store list." }
    $cell = $ws.Cells.Item($row, $c)
    if ($cell.HasFormula) { throw "$($cell.Address(0, 0)) has a formula." }
    $cells += [pscustomobject]@{ store = $name; cell = $cell.Address(0, 0); old = $cell.Value2; new = $sales[$name] }
    $used[$name] = $true; $c++
  }
  $missing = @($sales.Keys | Where-Object { -not $used.ContainsKey($_) })
  if ($missing) { throw "Not found in row 3: $($missing -join ', ')" }
  $sig = ($cells | ForEach-Object { "$($_.cell)=$($_.new)" }) -join ';'
  $locked = [bool]$ws.ProtectContents

  if ($job.write) {
    if ($sig -ne $job.expect) { throw 'The sales changed after the preview. Please preview again.' }
    if ($locked) {
      $p = $ws.Protection
      $o = @($ws.ProtectDrawingObjects, $ws.ProtectScenarios, $p.AllowFormattingCells, $p.AllowFormattingColumns,
        $p.AllowFormattingRows, $p.AllowInsertingColumns, $p.AllowInsertingRows, $p.AllowInsertingHyperlinks,
        $p.AllowDeletingColumns, $p.AllowDeletingRows, $p.AllowSorting, $p.AllowFiltering, $p.AllowUsingPivotTables)
      try { $ws.Unprotect([string]$job.password) } catch { throw 'Wrong sheet password.' }
    }
    try { foreach ($x in $cells) { $ws.Range($x.cell).Value2 = $x.new } }
    finally { if ($locked) {
      $ws.Protect([string]$job.password, $o[0], $true, $o[1], $false, $o[2], $o[3], $o[4], $o[5], $o[6], $o[7],
        $o[8], $o[9], $o[10], $o[11], $o[12])
    } }
    $wb.Save()   # saves to SharePoint; no local file is made
    $posted = $true
  }
  $ok = $true
  ConvertTo-Json -Compress -Depth 3 @{ locked = $locked; sig = $sig; cells = @($cells) }
} finally {
  if ($null -ne $autosave -and -not $own) { try { $wb.AutoSaveOn = $autosave } catch {} }
  if ($wb -and ($own -or $posted)) {
    foreach ($try in 1..10) { try { $wb.Close($false); break } catch { Start-Sleep -Seconds 1 } }
    try {   # quit unless another workbook is on screen (hidden ones such as PERSONAL.XLSB do not count)
      if (@($xl.Workbooks | Where-Object { $_.Windows.Count -and $_.Windows.Item(1).Visible }).Count -eq 0) { $xl.Quit() }
    } catch {}
  } elseif ($opened) { try { $xl.WindowState = -4143 } catch {} }   # failed: show it
}
"""


# The tracker's own address (Excel: File > Info > Copy path, without "?web=1"). A share link does not open here.
POST_LINK = ("https://enabledph-my.sharepoint.com/personal/admin_enable_ph/Documents/Enabled/Retail/Reta"
             "il%20Strategy%20Division%20Files/Strat/Strategy%20%20(Data%20Team)%20-%20%20Proj"
             "ects/Retail%20Sales%20Analytics/Temp%20File/Retail%20Daily%20Sales%20Summary.xlsx")


POST_PS = POST_PS.replace("__OPEN_DESKTOP__", DESKTOP_PS)


# Mac: the preview is read from a copy saved by Excel; this script only writes the cells that preview listed
MAC_POST_SCRIPT = """
on run argv
    set {link, bookName, sheetName, secret, isLocked} to {item 1 of argv, item 2 of argv, item 3 of argv, item 4 of argv, item 5 of argv}
    tell application "Microsoft Excel"
        if my isOpen(bookName) then
            -- already open (often left over from an earlier try): reopen it, unless closing would lose edits
            if not (saved of workbook bookName) then error bookName & " has unsaved changes in Excel. Save or close it, then try again."
            close workbook bookName saving no
            delay 2
        end if
    end tell
    do shell script "open " & quoted form of ("ms-excel:ofe|u|" & link)
    repeat 90 times
        delay 1
        tell application "Microsoft Excel"
            if my isOpen(bookName) then exit repeat
        end tell
    end repeat
    delay 3
    tell application "Microsoft Excel"
        if not (my isOpen(bookName)) then error "The tracker did not open. Nothing was posted."
        set wb to workbook bookName
        if read only of wb then error "Excel opened the tracker read-only. Nothing was posted."
        set ws to worksheet sheetName of wb
        set changed to false
        try
            repeat with i from 6 to (count of argv) by 5
                set nowValue to value of range (item (i + 2) of argv) of ws
                set wanted to (item (i + 1) of argv) as number
                if class of nowValue is text then
                    if wanted is not 0 then set changed to true    -- a dash typed for no sellout counts as 0
                else if (nowValue - wanted) > 0.005 or (wanted - nowValue) > 0.005 then
                    set changed to true
                end if
                set headerNow to (value of range (item (i + 3) of argv) of ws) as text
                if my squeeze(headerNow) is not my squeeze(item (i + 4) of argv) then set changed to true
            end repeat
        on error
            set changed to true
        end try
        if changed then
            close wb saving no
            error "The tracker changed after the preview. Please preview again. Nothing was posted."
        end if
        if isLocked is "1" then
            try
                unprotect ws password secret
            end try
            if protect contents of ws then error "Wrong sheet password. Nothing was posted."
        end if
        set problem to ""
        try
            repeat with i from 6 to (count of argv) by 5
                set value of range (item i of argv) of ws to ((item (i + 1) of argv) as number)
            end repeat
        on error errText
            set problem to errText
        end try
        if isLocked is "1" then
            try
                protect worksheet ws password secret
            end try
            if not (protect contents of ws) then error "THE SHEET IS STILL UNPROTECTED. Protect it again in Excel now."
        end if
        if problem is not "" then error "Writing failed, so check yesterday's row in the tracker: " & problem
        save wb
        close wb saving no
    end tell
end run

-- Excel for Mac can reject "exists workbook", so look through the names of the open workbooks instead
on isOpen(bookName)
    try
        tell application "Microsoft Excel" to set openNames to name of every workbook
        return openNames contains bookName
    end try
    return false
end isOpen

-- the same text with spaces removed, so extra spacing in a store name does not matter
on squeeze(rawName)
    set AppleScript's text item delimiters to " "
    set parts to text items of (rawName as text)
    set AppleScript's text item delimiters to ""
    set joined to parts as text
    return joined
end squeeze
"""


def read_post(path, day):
    """The same checks and preview as the Windows script, read from a saved copy of the tracker."""
    import openpyxl
    book = openpyxl.load_workbook(path, data_only=True)
    month = f"{day:%B %Y}".upper()
    ws = next((w for w in book.worksheets if w.title.strip().upper() == month), None)
    if ws is None:
        raise ValueError(f"There is no {month} sheet.")
    formulas = openpyxl.load_workbook(path)[ws.title]

    def text(r, c):
        return " ".join(str(ws.cell(r, c).value or "").split())

    head, sales_col = next(((r, c) for r in range(1, 31) for c in range(1, 21)
                            if text(r, c).upper() == "DAILY SALES"), (None, None))
    if head is None:
        raise ValueError("The Daily Sales header was not found.")
    sales, where = {}, {}
    for r in range(head + 1, head + 101):
        if "GRAND TOTAL" in text(r, 3).upper():
            break
        name = text(r, 4).upper()
        if not name or "TOTAL" in name:
            continue
        value = ws.cell(r, sales_col).value
        if isinstance(value, str) and value.strip() and not value.strip().strip("-.\u2013\u2014"):
            value = 0       # "-" or "." typed for no sellout
        if isinstance(value, bool) or not isinstance(value, (int, float)):
            raise ValueError(f"Daily Sales for {name} is blank or an error.")
        sales[name] = float(value)
        where[name] = ws.cell(r, sales_col).coordinate

    if text(2, 23).upper() != "DATE":
        raise ValueError("Cell W2 is not Date. The layout has changed.")
    row = next((r for r in range(4, 35) if isinstance(v := ws.cell(r, 23).value, datetime.datetime)
                and v.date() == day), None)
    if row is None:
        raise ValueError("Yesterday was not found in W4:W34.")

    cells, used, col = [], set(), 24
    while text(3, col):
        name = text(3, col).upper()
        if name not in sales:
            raise ValueError(f"{name} is in row 3 but not in the store list.")
        address = ws.cell(row, col).coordinate
        if str(formulas[address].value).startswith("="):
            raise ValueError(f"{address} has a formula.")
        cells.append({"store": text(3, col), "cell": address, "old": ws.cell(row, col).value, "new": sales[name],
                      "source": where[name], "header": ws.cell(3, col).coordinate})
        used.add(name)
        col += 1
    missing = [n for n in sales if n not in used]
    if missing:
        raise ValueError(f"Not found in row 3: {', '.join(missing)}")
    return {"locked": bool(ws.protection.sheet), "sheet": ws.title, "protection": ws.protection,
            "sig": ";".join(f"{c['cell']}={c['new']!r}" for c in cells), "cells": cells}


def post_sales_mac(link, day, expect=None, password="", preview=None):
    """The preview reads a copy. Saving reuses that preview and opens the tracker only once: the script itself
    checks that the sales and store names still match before it writes anything."""
    result = preview or read_post(copy_with_excel(link), day)
    guard = result.pop("protection", None)
    if guard is not None and result["locked"]:
        # Mac Excel puts back only the default protection, so anything customised must not be unprotected
        allowed = ("formatCells", "formatColumns", "formatRows", "insertColumns", "insertRows", "insertHyperlinks",
                   "deleteColumns", "deleteRows", "sort", "autoFilter", "pivotTables")
        custom = [n for n in allowed if not getattr(guard, n)]
        custom += [n for n in ("objects", "scenarios") if not getattr(guard, n)]
        custom += [n for n in ("selectLockedCells", "selectUnlockedCells") if getattr(guard, n)]
        if custom:
            raise RuntimeError("Nothing was posted. The sheet has custom protection settings that a Mac cannot "
                               f"put back ({', '.join(custom)}). Please post from Windows.")
    if expect is None:
        return result
    if result["sig"] != expect:
        raise RuntimeError("Nothing was posted. The sales changed after the preview. Please preview again.")
    url = link.replace(" ", "%20")
    args = [url, urllib.parse.unquote(url.rsplit("/", 1)[-1]), result["sheet"], password,
            "1" if result["locked"] else "0"]
    for c in result["cells"]:
        args += [c["cell"], repr(c["new"]), c["source"], c["header"], c["store"]]
    done = subprocess.run(["osascript", "-"] + args, input=MAC_POST_SCRIPT, capture_output=True, text=True,
                          timeout=240)
    if done.returncode:
        raise RuntimeError(done.stderr.strip()[-300:])
    return result


@ok_circular()
def post_sales(link, day, expect=None, password="", preview=None):
    """Preview when expect is None. Otherwise writes, but only if the sales still match that preview."""
    if sys.platform == "darwin":
        return post_sales_mac(link, day, expect, password, preview)
    if sys.platform != "win32":
        raise RuntimeError("Post Sales needs desktop Excel on Windows or Mac.")
    job = {"path": link, "sheet": f"{day:%B %Y}".upper(), "write": expect is not None,
           "expect": expect, "password": password, "date": (day - datetime.date(1899, 12, 30)).days}
    done = subprocess.run(["powershell", "-NoProfile", "-STA", "-Command", POST_PS], capture_output=True, text=True,
                          env=dict(os.environ, TRACKER_JOB=json.dumps(job)), timeout=240,
                          creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
    if done.returncode:
        raise RuntimeError("Nothing was posted. " + done.stderr.strip()[:300])
    return json.loads(done.stdout)


def capture(path, sheet, keys):
    """[(title, png path)]. The workbook is opened read-only, so the tracker is never changed."""
    ranges = find_ranges(path, sheet)
    missing = [k for k in keys if k not in ranges]
    if missing:
        raise ValueError(f"Sections not found on “{sheet}”: {', '.join(missing)}")
    folder = tempfile.mkdtemp()
    items = [(k, title, os.path.join(folder, k + ".png")) for k, _, title in SECTIONS if k in keys]
    job = {"path": os.path.abspath(path), "sheet": sheet,
           "sections": [{"range": ranges[k], "file": f} for k, _, f in items]}
    run_excel(job)
    return [(title, f) for _, title, f in items]


# One worker process kept ready for the Tracker Report. Reading workbooks in a thread would hold Python's lock
# and make the animations stutter; in its own process it cannot.
_worker_pool = {"pool": None}
_pool_lock = threading.Lock()


def _submit(fn, *args):
    with _pool_lock:
        if _worker_pool["pool"] is None:
            _worker_pool["pool"] = ProcessPoolExecutor(1, mp_context=multiprocessing.get_context("spawn"))
        return _worker_pool["pool"].submit(fn, *args)


def _heavy(fn, *args):
    """Runs fn in the worker and waits for it. Call from a background thread only."""
    try:
        return _submit(fn, *args).result()
    except BrokenProcessPool:               # the worker died: start a new one next time
        with _pool_lock:
            _worker_pool["pool"] = None
        raise RuntimeError("The background worker stopped unexpectedly. Please try again.")


def _warm():
    """Loads openpyxl in the worker ahead of the first real job."""
    import openpyxl  # noqa: F401


def _background(win, work, ok, fail):
    box = {}

    def run():
        try:
            box["ok"] = work()
        except Exception as e:
            box["err"] = e

    def poll():
        if not win.winfo_exists():
            return
        if "ok" in box:
            ok(box["ok"])
        elif "err" in box:
            fail(box["err"])
        else:
            win.after(50, poll)

    threading.Thread(target=run, daemon=True).start()
    poll()


# Default link to the staff copy of the tracker ("Retail Daily Sales (Temp)"); editable in the window
EMPLOYEE_LINK = "https://enabledph-my.sharepoint.com/:x:/g/personal/admin_enable_ph/cQoCtUzU-hhrTrUmAFgx0WOKEgUDHQJ4MdsRXjr7Rujztt5IFw"


def open_tracker(ui, parent, path=None, prism=None):
    old = getattr(ui, "tracker_window", None)
    if old is not None and old.winfo_exists():      # already open: bring it forward instead of opening another
        old.lift()
        old.focus_force()
        old.reuse(path, prism)
        return
    ctk = ui.ctk
    win = ui.tracker_window = _window(ui, parent, "Tracker Report", 680, 715,
                                       "Drag the tracker or PRISM file onto this window, or use the buttons.")
    state = {"path": None, "sheets": {}}

    def cancel(_event=None):
        go_back(win, parent)

    foot = ctk.CTkFrame(win, fg_color="transparent")
    foot.pack(side="bottom", fill="x", padx=20, pady=(0, 14))
    track = ctk.CTkFrame(foot, height=6, fg_color="transparent")   # fixed height, so nothing jumps
    track.pack(side="top", fill="x", pady=(0, 8))
    track.pack_propagate(False)
    bar = ui.SmoothProgressBar(track, height=4, progress_color=ui.ACCENT_ORANGE, bg=ui.NAVY_BLUE)
    ctk.CTkButton(foot, text="Close", width=100, height=34, fg_color=ui.SURFACE_BG, hover_color=ui.BORDER_COLOR,
                  text_color=ui.WHITE, command=cancel).pack(side="right", anchor="s")
    status = ctk.CTkLabel(foot, text="", font=("Segoe UI", 11), wraplength=500, justify="left", anchor="w",
                          text_color=ui.MUTED_TEXT)
    status.pack(side="left", fill="x", expand=True)
    win.bind("<Escape>", cancel)

    def card():
        box = ctk.CTkFrame(win, fg_color=ui.CARD_BG, border_width=1, border_color=ui.BORDER_COLOR, corner_radius=12)
        box.pack(fill="x", padx=20, pady=(0, 8))
        ctk.CTkFrame(box, height=8, fg_color="transparent").pack()
        return box

    head = _step(ui, win, 1, "TRACKER FILE")
    source = card()
    boxes = ctk.CTkFrame(source, fg_color="transparent")
    boxes.pack(fill="x", padx=12, pady=(0, 6))
    boxes.grid_columnconfigure(1, weight=1)

    def link_box(row, label, value, hint):
        ctk.CTkLabel(boxes, text=label, font=("Segoe UI", 11), text_color=ui.MUTED_TEXT, anchor="w").grid(
            row=row, column=0, sticky="w", padx=(0, 10), pady=2)
        box = ctk.CTkEntry(boxes, placeholder_text=hint)
        box.grid(row=row, column=1, sticky="ew", pady=2)
        if value:
            box.insert(0, value)
        return box

    link = link_box(0, "Executive", ui.CONFIG.get("tracker_link", ""), "Paste the executive tracker link")
    staff_link = link_box(1, "Employee", ui.CONFIG.get("employee_link", EMPLOYEE_LINK),
                          "Empty = use the loaded file")
    chips = {}

    def chip_for(name, grid_row, box):      # a short "Connected" line stands in for a long link that works
        chip = ctk.CTkFrame(boxes, fg_color="transparent")
        ctk.CTkLabel(chip, text="CONNECTED", font=("Segoe UI", 12, "bold"), text_color="#34D399").pack(side="left")
        ctk.CTkButton(chip, text="Edit", width=56, height=24, fg_color=ui.SURFACE_BG, hover_color=ui.BORDER_COLOR,
                      command=lambda: connected(name, False)).pack(side="right")
        chips[name] = (box, chip, grid_row)

    def connected(name, ok):
        box, chip, grid_row = chips[name]
        if ok:
            box.grid_remove()
            chip.grid(row=grid_row, column=1, sticky="ew", pady=2)
        else:
            chip.grid_remove()
            box.grid()

    chip_for("Executive", 0, link)
    chip_for("Employee", 1, staff_link)
    row = ctk.CTkFrame(source, fg_color="transparent")
    row.pack(fill="x", padx=12, pady=(0, 8))

    fields = ctk.CTkFrame(source, fg_color="transparent")
    fields.pack(fill="x", padx=12, pady=(0, 12))
    fields.grid_columnconfigure(0, weight=1)
    for column, caption in enumerate(("Sheet", "Report date")):
        ctk.CTkLabel(fields, text=caption, font=("Segoe UI", 11), text_color=ui.MUTED_TEXT, height=18,
                     anchor="w").grid(row=0, column=column, sticky="w", padx=(0, 10))
    menu = ctk.CTkOptionMenu(fields, values=["Refresh links or add a file"], width=300)
    day = ctk.CTkEntry(fields, width=220)
    yesterday = datetime.date.today() - datetime.timedelta(days=1)
    day.insert(0, f"{yesterday:%B} {yesterday.day}, {yesterday.year}")
    menu.grid(row=1, column=0, sticky="ew", padx=(0, 10))
    day.grid(row=1, column=1)

    def say(text):
        """Shows a status message, fading it in."""
        status.configure(text=text, text_color=ui.NAVY_BLUE)
        ui.animate(("tracker-status", id(win)), 260,
                   lambda t: status.configure(text_color=ui._mix(ui.NAVY_BLUE, ui.MUTED_TEXT, t)),
                   min_ms=ui.HEAVY_FRAME_MS)

    def progress(busy):
        """A sweeping bar while working; it fills to the end, then leaves."""
        if busy:
            bar.configure(mode="indeterminate")
            bar.pack(fill="x")
            bar.start()
            return
        bar.stop()
        bar.configure(mode="determinate")
        bar.animate_to(1.0, ms=320, from_value=0.0)

        def hide():
            if win.winfo_exists() and not state.get("busy"):
                bar.pack_forget()

        win.after(500, hide)

    def fail(e):
        say(str(e))
        ui.log_message(f"Error: Tracker report: {e}")
        if isinstance(e, NotUpdated):
            _warning(ui, win, "Update the executive file first", str(e),
                     "Update and save the executive file, then click Refresh Links (or add the file) again.")

    def lock(busy, active=None):
        state["busy"] = busy

        def walk(widget):
            for child in widget.winfo_children():
                if isinstance(child, ctk.CTkToplevel):
                    continue
                if isinstance(child, ctk.CTkButton) and child.cget("text") != "Close":
                    wanted = "disabled" if busy else "normal"
                    if child.cget("state") != wanted:
                        child.configure(state=wanted)
                walk(child)

        walk(win)
        for button in (go, staff, insight, post):
            working = busy and button is active
            button.configure(state="disabled" if busy and not working else "normal", busy=working)
        progress(busy)
        if not busy:
            checker.configure(text="Refresh Links", command=check_links)

    def run(work, ok, failed, active=None, name=None):
        """One job at a time: extra clicks are ignored while Excel or a download is still working."""
        if state.get("busy"):
            return
        lock(True, active)
        job = state["job"] = state.get("job", 0) + 1
        import time
        started = time.time()
        if name:
            state["name"] = name
            ui.log_message(f"Running: {name}...")

        def then(handler, succeeded):
            def finish(result):
                if job != state["job"]:     # cancelled: ignore whatever it brings back
                    return
                lock(False)
                if name and succeeded:
                    done = "" if name == "Tracker link check" else "Success: "      # its links can still fail
                    ui.log_message(f"{done}{name} finished ({time.time() - started:.1f}s).")
                handler(result)
            return finish

        _background(win, work, then(ok, True), then(failed, False))

    def fresh():                # yesterday by today's clock, even if the window stayed open overnight
        return datetime.date.today() - datetime.timedelta(days=1)

    def loaded(result):
        state["path"], state["sheets"] = result
        names = list(state["sheets"])
        wanted = (f"{yesterday:%B} {yesterday.year}".upper(), ui.CONFIG.get("tracker_sheet"))
        pick = next((n for w in wanted for n in names if state["sheets"][n].strip() == w), names[0])
        menu.configure(values=names)
        menu.set(pick)
        tracker_zone.change(title="Tracker loaded", hint="Click or drop a file to replace it")
        say(f"{len(names)} sheets found. Check the sheet, then generate.")

    def load(path, then=None):
        state["path"] = None
        say("Loading the tracker…")

        def done(result):
            loaded(result)
            tracker_zone.change(title=os.path.basename(path))
            if then:
                then()

        run(lambda: (path, _heavy(sheet_list, path)), done, fail,
            name=f"Loading tracker '{os.path.basename(path)}'")

    def browse():
        if state.get("busy"):
            return
        path = filedialog.askopenfilename(parent=win, filetypes=(("Excel", "*.xlsx *.xlsm"),))
        if path:
            load(path)

    def check_links(local=None):
        urls = {"Executive": link.get().strip(), "Employee": staff_link.get().strip()}
        checker.configure(state="disabled")
        say("Checking both links…")

        def test(name, url):
            """(path, sheets, None) when the link gives a readable workbook, else (None, None, why not)."""
            if not url:
                return None, None, "no link pasted"
            if not url.lower().startswith("https://"):
                return None, None, "a link must start with https://"
            try:
                path = download(url, keep=name == "Executive")
                return path, _heavy(sheet_list, path), None
            except Exception as e:
                return None, None, str(e)

        def done(results):
            checker.configure(state="normal")
            path, sheets, _ = results.pop("Local", None) or results["Executive"]
            if path:
                loaded((path, sheets))       # a working executive link is also loaded, ready to report
            lines = []
            for name, (_, _, error) in results.items():
                url = urls[name]
                connected(name, not error)
                if not error:
                    lines.append(f"{name}: connected.")
                else:
                    lines.append(f"{name}: {error}")
                    ui.log_message(f"Error: Tracker report: {name} link: {error}")
            say("\n".join(lines))
            win.attributes("-topmost", True)      # Excel stays behind the app
            win.after(300, lambda: win.winfo_exists() and win.attributes("-topmost", False))
            win.lift()
            win.focus_force()

        def work():
            with ThreadPoolExecutor(2) as both:          # the two downloads run side by side
                results = dict(zip(urls, both.map(test, urls.keys(), urls.values())))
            if local:
                results = {"Local": (local, _heavy(sheet_list, local), None), **results}
            return results

        run(work, done, fail, name="Tracker link check")
        checker.configure(state="normal", text="Cancel check", command=cancel_check)

    def cancel_check():
        state["job"] += 1
        lock(False)
        say("Link check cancelled. You can browse a file or check again.")
        ui.log_message("Warning: Tracker report link check cancelled.")

    checker = ctk.CTkButton(head, text="Refresh Links", command=check_links, font=("Segoe UI", 10, "bold"),
                            fg_color=ui.SURFACE_BG, hover_color=ui.BORDER_COLOR, text_color=ui.WHITE,
                            corner_radius=6, height=22, width=92)
    checker.grid(row=0, column=2, sticky="e")

    def pasted(box):
        """A pasted link replaces the whole box."""
        try:
            text = win.clipboard_get().strip()
        except tk.TclError:
            return None
        if not text.lower().startswith("https://"):
            return None                       # not a link: paste as usual
        box.delete(0, "end")
        box.insert(0, text)
        return "break"

    def save_links():
        """Saves changed links, then refreshes both; each box closes once its link connects."""
        if state.get("busy"):
            say("Still checking. Click Save links again when it finishes.")
            return
        values = {"tracker_link": link.get().strip(), "employee_link": staff_link.get().strip()}
        if any(v and not v.lower().startswith("https://") for v in values.values()):
            say("Not saved: a link must start with https://")
            return
        address = direct_address(values["tracker_link"])
        if address and values["tracker_link"] != ui.CONFIG.get("tracker_link"):
            ui.CONFIG["post_link"] = address
        ui.CONFIG.update(values)
        ui.save_config(ui.CONFIG)
        check_links()

    ctk.CTkButton(head, text="Save links", command=save_links, font=("Segoe UI", 10, "bold"),
                  fg_color=ui.SURFACE_BG, hover_color=ui.BORDER_COLOR, text_color=ui.WHITE,
                  corner_radius=6, height=22, width=92).grid(row=0, column=2, sticky="e", padx=(0, 100))

    for entry in (link, staff_link):
        entry.bind("<<Paste>>", lambda e, box=entry: pasted(box))

    tracker_zone = _upload_card(ui, row, "Drop the tracker here", "or click to browse (.xlsx, .xlsm)", browse)
    tracker_zone.pack(fill="x")

    names = ("Executive", "Employee", "Daily Insight", "Post Sales")
    pages = {}

    def show_page(name):
        for other in pages.values():
            other.place_forget()
        page = pages[name]
        page.place(relx=0.02, rely=0, y=10, relwidth=0.96, relheight=0.9)
        ui.animate(("tracker-tab", id(win)), 180,        # the chosen page slides up into place
                   lambda t: page.place_configure(y=10 + round(12 * (1 - t))))

    _step(ui, win, 2, "CHOOSE A REPORT")
    tabs = ctk.CTkSegmentedButton(win, values=list(names), command=show_page, height=34,
                                  font=("Segoe UI", 12, "bold"), fg_color=ui.CARD_BG,
                                  unselected_color=ui.CARD_BG, unselected_hover_color=ui.SURFACE_BG,
                                  selected_color=ui.ACCENT_ORANGE, selected_hover_color=ui.HOVER_ORANGE,
                                  text_color=ui.WHITE)
    tabs.pack(fill="x", padx=20, pady=(0, 6))
    panel = ctk.CTkFrame(win, height=210, fg_color=ui.CARD_BG, border_width=1, border_color=ui.BORDER_COLOR,
                         corner_radius=10)
    panel.pack(fill="x", padx=20, pady=(0, 8))
    panel.pack_propagate(False)

    def note(page, text):
        ctk.CTkLabel(page, text=text, font=("Segoe UI", 11), text_color=ui.MUTED_TEXT, wraplength=580,
                     justify="left", anchor="w").pack(fill="x", pady=(0, 6))

    def primary(page, text, command):
        button = ui.GradientButton(page, text=text, fg_color=ui.ACCENT_ORANGE, hover_color=ui.HOVER_ORANGE,
                                   gradient_to=ui.ACCENT_GRADIENT_END, corner_radius=8, height=40, width=260,
                                   command=command, bg=ui.CARD_BG)
        button.pack(side="bottom")
        return button

    for name in names:
        pages[name] = ctk.CTkFrame(panel, fg_color="transparent")

    executive = pages["Executive"]
    top = ctk.CTkFrame(executive, fg_color="transparent")
    top.pack(fill="x")
    ctk.CTkLabel(top, text="Sections to include", font=("Segoe UI", 12, "bold"),
                 text_color=ui.SECTION_TEXT).pack(side="left")

    def tick_all(value):
        for tick in ticks.values():
            tick.set(value)

    for text, value in (("Clear all", False), ("Select all", True)):
        ctk.CTkButton(top, text=text, width=80, height=24, fg_color=ui.SURFACE_BG, hover_color=ui.BORDER_COLOR,
                      command=lambda v=value: tick_all(v)).pack(side="right", padx=(6, 0))
    grid = ctk.CTkFrame(executive, fg_color="transparent")
    grid.pack(fill="x", pady=(6, 0))
    grid.grid_columnconfigure((0, 1), weight=1, uniform="sections")
    ticks = {}
    for i, (key, head, _) in enumerate(SECTIONS):
        ticks[key] = ctk.BooleanVar(master=win, value=True)
        ctk.CTkCheckBox(grid, text=head.title(), variable=ticks[key], font=("Segoe UI", 11)).grid(
            row=i % 3, column=i // 3, sticky="w", pady=3)

    def generate():
        if state.get("busy"):       # the working button stays clickable so it can animate
            return
        keys = [k for k, v in ticks.items() if v.get()]
        if not state["path"] or not keys:
            say("Load a tracker and tick at least one section.")
            return
        sheet, path = state["sheets"][menu.get()], state["path"]
        ui.CONFIG["tracker_sheet"] = sheet.strip()
        ui.save_config(ui.CONFIG)
        say("Excel is taking the pictures. Please don't use copy and paste until it finishes.")

        def done(shots):
            go.configure(state="normal")
            say("Report ready. The pictures show the figures saved in the tracker.")
            show_tracker(ui, win, build_message(day.get(), keys), shots)

        def failed(e):
            go.configure(state="normal")
            fail(e)

        run(lambda: (_heavy(check_updated, path, fresh()), _heavy(capture, path, sheet, keys))[1], done, failed, go,
            name=f"Executive report from sheet '{sheet.strip()}'")

    def employee():
        if state.get("busy"):
            return
        url = staff_link.get().strip()
        if not url and not state["path"]:
            say("Paste the employee link, or load a file first.")
            return
        ui.CONFIG["employee_link"] = url
        ui.save_config(ui.CONFIG)
        chosen = state["sheets"][menu.get()] if state["path"] else None
        loaded_path = state["path"]
        say("Making the employee report. Please don't use copy and paste until it finishes.")

        def work():
            if not url:
                return _heavy(employee_capture, loaded_path, chosen)
            path = download(url)                       # fresh copy of the employee file every time
            names = list(_heavy(sheet_list, path).values())
            month = f"{yesterday:%B} {yesterday.year}".upper()
            wanted = [chosen] if chosen else [month, ui.CONFIG.get("tracker_sheet")]
            sheet = next((n for w in wanted if w for n in names if n.strip() == w.strip()), None)
            if sheet is None:
                raise ValueError(f"The employee file has no “{(chosen or month).strip()}” sheet.")
            return _heavy(employee_capture, path, sheet)

        def done(result):
            staff.configure(state="normal")
            say("Employee report ready. Check it before posting.")
            show_employee(ui, win, *result)

        def failed(e):
            staff.configure(state="normal")
            fail(e)

        run(work, done, failed, staff, name="Employee report")

    go = primary(executive, "Generate Executive Report", generate)
    note(pages["Employee"], "Makes the staff version from the Employee link above. If that box is empty, "
                            "it uses the loaded file. Check the report before posting it.")
    staff = primary(pages["Employee"], "Generate Employee Report", employee)

    prefill = {"path": prism}       # the PRISM file loaded in the main window, if any

    def use_prism(file):
        if not state["path"]:
            say("Load the tracker first.")
            return
        sheet, path = state["sheets"][menu.get()], state["path"]
        say("Reading the tracker…")

        def done(result):
            say("")
            note = f"Actual sellout is from the “{sheet.strip()}” tracker sheet."
            open_analyzer(ui, file, preset=(*result, note), parent=win)

        run(lambda: (_heavy(check_updated, path, fresh()), _heavy(tracker_sellout, path, sheet))[1], done, fail, insight,
            name=f"Reading actual sellout from sheet '{sheet.strip()}'")

    def upload_prism():
        if state.get("busy"):
            return
        file = filedialog.askopenfilename(parent=win, title="Select the PRISM file",
                                          filetypes=(("Sales files", "*.xlsx *.xlsm *.xls *.csv"),))
        if file:
            prefill["path"] = file
            show_prefill()
            use_prism(file)

    daily = pages["Daily Insight"]
    note(daily, "Compares a PRISM export with the actual sellout in the selected tracker sheet.")
    prism_zone = _upload_card(ui, daily, "Drop the PRISM file here", "or click to browse (Excel or CSV)",
                              upload_prism)
    prism_zone.pack(fill="x", pady=(2, 0))

    def make_insight():
        if state.get("busy"):
            return
        if prefill["path"]:
            use_prism(prefill["path"])
        else:
            upload_prism()

    insight = primary(daily, "Generate Daily Insight", make_insight)

    def show_prefill():
        if prefill["path"]:
            prism_zone.change(title=os.path.basename(prefill["path"]), hint="Click or drop a file to replace it")

    show_prefill()

    posting = pages["Post Sales"]
    note(posting, "Copies the Daily Sales column into yesterday’s row of the table starting at column W, "
                  "in the online tracker. Excel must be signed in to an account that can edit it.")

    def post_failed(e):
        post.configure(state="normal")
        if "Wrong sheet password" in str(e):
            ui.CONFIG.pop("tracker_password", None)
            ui.save_config(ui.CONFIG)
        fail(e)

    def confirm_post(url, date, result):
        post.configure(state="normal")
        changes = [c for c in result["cells"] if c["old"] != c["new"]]
        if not changes:
            say(f"{_day(date)} already matches the Daily Sales. Nothing to post.")
            ui.log_message(f"{_day(date)} already matches the Daily Sales. Nothing to post.")
            return
        say("Check the preview before saving.")
        out = _window(ui, win, "Post Daily Sales", 620, 560,
                      f"{_day(date)}: {len(changes)} of {len(result['cells'])} stores will change.")
        foot = ctk.CTkFrame(out, fg_color="transparent")
        foot.pack(side="bottom", fill="x", padx=20, pady=12)
        password = ctk.CTkEntry(out, show="•", placeholder_text="Sheet password")
        visible = ctk.BooleanVar(master=out, value=False)
        if result["locked"]:
            ctk.CTkCheckBox(out, text="Show password", variable=visible, font=("Segoe UI", 11),
                            command=lambda: password.configure(show="" if visible.get() else "•")).pack(
                side="bottom", anchor="w", padx=20, pady=(6, 0))
            password.pack(side="bottom", fill="x", padx=20)
            password.insert(0, ui.CONFIG.get("tracker_password", ""))
        box = ctk.CTkTextbox(out, font=("Segoe UI", 12), wrap="none")
        box.pack(fill="both", expand=True, padx=20, pady=8)
        box.insert("1.0", "\n".join(
            f"{c['cell']}   {c['store']}:   {'blank' if c['old'] is None else c['old']}  →  {_num(c['new'])}"
            for c in changes))
        box.configure(state="disabled")

        def close():
            out.grab_release()
            go_back(out, win)

        def save():
            secret = password.get()
            if result["locked"] and not secret:
                ui.show_toast("Enter the sheet password", "warning")
                return
            close()

            def saved(_):
                post.configure(state="normal")
                if secret:
                    ui.CONFIG["tracker_password"] = secret
                    ui.save_config(ui.CONFIG)
                say(f"Posted {_day(date)} sales and saved. Let OneDrive finish syncing.")

            say("Saving to the tracker…")
            run(lambda: _heavy(post_sales, url, date, result["sig"], secret, result), saved, post_failed, post,
                name=f"Posting {_day(date)} sales to the tracker")

        _button(ui, foot, "Save to tracker", save).pack(side="right")
        _secondary(ui, foot, "Cancel", close).pack(side="right", padx=8)
        out.protocol("WM_DELETE_WINDOW", close)
        out.bind("<Return>", lambda e: save())
        out.bind("<KP_Enter>", lambda e: save())
        out.bind("<Escape>", lambda e: close())
        _dark(ui, out)
        out.grab_set()
        out.after(250, lambda: out.winfo_exists() and (password if result["locked"] else out).focus_force())

    def start_post():
        if state.get("busy"):
            return
        url, date = ui.CONFIG.get("post_link", POST_LINK), fresh()
        say("Opening the tracker in Excel…")
        run(lambda: _heavy(post_sales, url, date), lambda r: confirm_post(url, date, r), post_failed, post,
            name=f"Checking {_day(date)} sales before posting")

    post = primary(posting, "Post Yesterday’s Sales", start_post)

    def take_drop(tracker, sales):
        """Same as Browse file and Choose PRISM file, for whichever of the two was dropped."""
        if sales:
            prefill["path"] = sales
            show_prefill()
            tabs.set("Daily Insight")
            show_page("Daily Insight")

        def insight_now():
            if sales:
                use_prism(sales)

        if tracker:
            load(tracker, then=insight_now)
        elif state["path"]:
            insight_now()
        else:
            say("PRISM file added. Now drop or browse the tracker file.")

    def sort_drop(paths):
        """Tells the tracker and the PRISM file apart by their columns, so the drop order does not matter."""
        if state.get("busy"):
            say("Please wait for the current task to finish, then drop the file again.")
            return
        if not 1 <= len(paths) <= 2 or not all(
                os.path.isfile(p) and p.lower().endswith((".xlsx", ".xlsm", ".xls", ".csv")) for p in paths):
            say("Drop the tracker, the PRISM file, or both (Excel or CSV). Nothing was loaded.")
            return

        def is_sales(path):
            if path.lower().endswith((".xls", ".csv")):     # the tracker is always .xlsx or .xlsm
                return True
            return "daily_sale_analyzer" in (ui._sniff_file(path)[1] or ())

        def done(flags):
            sales = [p for p, flag in zip(paths, flags) if flag]
            trackers = [p for p, flag in zip(paths, flags) if not flag]
            if len(sales) > 1 or len(trackers) > 1:
                kind = "PRISM" if len(sales) > 1 else "tracker"
                say(f"Both files look like {kind} files. Drop one tracker and one PRISM file.")
                return
            say("")
            take_drop(trackers[0] if trackers else None, sales[0] if sales else None)

        say("Checking the dropped file(s)…")
        run(lambda: [is_sales(p) for p in paths], done, fail)

    lit = {"zone": None}

    def highlight(zone):
        """Lights one upload card (or none), redrawing only when that changes."""
        if zone is lit["zone"]:
            return
        if lit["zone"] is not None:
            lit["zone"].change(hot=False)
        lit["zone"] = zone
        if zone is not None:
            zone.change(hot=True)

    def zone_at(x, y):
        for zone in (tracker_zone, prism_zone):
            if (zone.winfo_ismapped() and 0 <= x - zone.winfo_rootx() < zone.winfo_width()
                    and 0 <= y - zone.winfo_rooty() < zone.winfo_height()):
                return zone
        return None

    def drag_over(event):
        highlight(zone_at(event.x_root, event.y_root))
        return event.action

    def drag_leave(event):
        highlight(None)
        return event.action

    def drop(event):
        highlight(None)
        paths = list(win.tk.splitlist(event.data))      # handles spaces and braces in file names
        win.after(10, sort_drop, paths)                 # answer Explorer first, then do the work
        return event.action

    try:
        from tkinterdnd2 import DND_FILES               # the main window has already loaded tkdnd
        win.drop_target_register(DND_FILES)             # one target covers everything in this window
        win.dnd_bind("<<DropEnter>>", drag_over)
        win.dnd_bind("<<DropPosition>>", drag_over)
        win.dnd_bind("<<DropLeave>>", drag_leave)
        win.dnd_bind("<<Drop>>", drop)
    except Exception as e:
        ui.log_message(f"Drag and drop is unavailable in Tracker Report ({e}). Use the buttons instead.")

    _dark(ui, win)
    tabs.set(names[0])
    show_page(names[0])

    def reuse(new_path, new_prism):
        if new_prism:
            prefill["path"] = new_prism
            show_prefill()
        if new_path and new_path != state["path"] and not state.get("busy"):
            load(new_path)
        elif not state["path"] and not state.get("busy"):
            check_links()

    win.reuse = reuse

    def auto_check():
        if state.get("busy"):
            return
        if link.get().strip() or staff_link.get().strip():
            check_links(local=path)
        elif path:
            load(path)

    _submit(_warm)
    auto_check()


def show_tracker(ui, parent, intro, shots):
    from PIL import Image
    ctk = ui.ctk
    out = _window(ui, parent, "Tracker Report Preview", 940, 680, "Edit the message if needed, then copy the full report.")
    foot = ctk.CTkFrame(out, fg_color="transparent")
    foot.pack(side="bottom", fill="x", padx=20, pady=12)
    body = ctk.CTkScrollableFrame(out)
    body.pack(fill="both", expand=True, padx=20, pady=8)
    text = ctk.CTkTextbox(body, height=230, wrap="word")
    text.pack(fill="x")
    text.insert("1.0", intro)
    box = text._textbox
    font = tkfont.Font(family="Segoe UI", size=-ui.px(13))
    box.configure(font=font)
    box.tag_configure("bold", font=(font.actual("family"), -ui.px(13), "bold"))
    box.tag_configure("bullet", lmargin2=font.measure(BULLET))
    for n, line in enumerate(intro.split("\n"), 1):
        if line.startswith(BULLET):
            box.tag_add("bullet", f"{n}.0", f"{n}.end")
        span = bold_part(line)
        if span:
            box.tag_add("bold", f"{n}.{span[0]}", f"{n}.{span[1]}")

    def copy_text():
        message = text.get("1.0", "end-1c")
        if not copy_html(out, message_html(message), message):
            out.clipboard_clear()
            out.clipboard_append(message)
        ui.show_toast("Message copied", "success")

    def copy_picture(img):
        ok = copy_image(out, img)
        ui.show_toast("Picture copied" if ok else "Could not copy the picture", "success" if ok else "warning")

    pictures, division_shown = [], False
    heading = ("Segoe UI", 14, "bold")
    for title, file in shots:
        indent = 28 if title.startswith("SD") else 0
        parent_title = None
        if indent and not division_shown:
            parent_title, division_shown = "PERFORMANCE BY SALES DIVISION:", True
            ctk.CTkLabel(body, text=parent_title, font=heading, anchor="w").pack(fill="x", pady=(18, 0))
        with Image.open(file) as source:
            img = source.convert("RGB")
        pictures.append((parent_title, title, indent, file, img))
        _picture_card(ui, body, title, img, lambda i=img: copy_picture(i), indent)

    def copy_all():
        message = text.get("1.0", "end-1c")
        parts, plain = [message_html(message)], [message]
        for parent_title, title, indent, file, img in pictures:
            with open(file, "rb") as f:
                data = base64.b64encode(f.read()).decode()
            if parent_title:
                parts.append(f"<p><b>{parent_title}</b></p>")
                plain.append(parent_title)
            margin = f' style="margin-left:{indent}pt"' if indent else ""
            parts.append(f"<p{margin}><b>{html.escape(title)}</b></p>")
            parts.append(f'<p{margin}><img width="{min(900, img.width)}" src="data:image/png;base64,{data}"></p>')
            plain.append(("    " if indent else "") + title)
        ok = copy_html(out, "".join(parts), "\n\n".join(plain))
        ui.show_toast("Full report copied" if ok else "Could not copy. Copy each part instead",
                      "success" if ok else "warning")

    _button(ui, foot, "Copy full report", copy_all).pack(side="right")
    _secondary(ui, foot, "Done", lambda: go_back(out, parent)).pack(side="right", padx=10)
    _secondary(ui, foot, "Copy message", copy_text).pack(side="left")
    _dark(ui, out)


def copy_html(window, fragment, plain):
    """Formatted text with pictures on the clipboard (Windows and macOS)."""
    import ctypes
    if sys.platform == "darwin":
        with tempfile.TemporaryDirectory() as folder:
            files = [os.path.join(folder, n) for n in ("report.html", "report.txt")]
            for file, content in zip(files, ('<meta charset="utf-8">' + fragment, plain)):
                with open(file, "w", encoding="utf-8") as f:
                    f.write(content)
            script = (f'set h to read (POSIX file "{files[0]}") as «class HTML»\n'
                      f'set t to read (POSIX file "{files[1]}") as «class utf8»\n'
                      'set the clipboard to {«class HTML»:h, «class utf8»:t}')
            return subprocess.run(["osascript", "-"], input=script, capture_output=True, text=True).returncode == 0
    if os.name != "nt":
        return False
    user32, kernel32 = ctypes.WinDLL("user32"), ctypes.WinDLL("kernel32")
    for func, res, args in (
            (kernel32.GlobalAlloc, ctypes.c_void_p, (ctypes.c_uint, ctypes.c_size_t)),
            (kernel32.GlobalLock, ctypes.c_void_p, (ctypes.c_void_p,)),
            (kernel32.GlobalUnlock, ctypes.c_int, (ctypes.c_void_p,)),
            (user32.GetParent, ctypes.c_void_p, (ctypes.c_void_p,)),
            (user32.OpenClipboard, ctypes.c_int, (ctypes.c_void_p,)),
            (user32.RegisterClipboardFormatW, ctypes.c_uint, (ctypes.c_wchar_p,)),
            (user32.SetClipboardData, ctypes.c_void_p, (ctypes.c_uint, ctypes.c_void_p))):
        func.restype, func.argtypes = res, args
    if not user32.OpenClipboard(user32.GetParent(window.winfo_id())):
        return False
    try:
        user32.EmptyClipboard()
        done = True
        for kind, data in ((13, plain.replace("\n", "\r\n").encode("utf-16-le") + b"\0\0"),
                           (user32.RegisterClipboardFormatW("HTML Format"), cf_html(fragment) + b"\0")):
            handle = kernel32.GlobalAlloc(0x0002, len(data))
            ctypes.memmove(kernel32.GlobalLock(handle), data, len(data))
            kernel32.GlobalUnlock(handle)
            done = bool(user32.SetClipboardData(kind, handle)) and done
        return done
    finally:
        user32.CloseClipboard()