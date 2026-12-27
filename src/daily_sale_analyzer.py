"""Daily Sale Analyzer: cleans with the Brand-Model Cleaner's rules, then writes the sellout highlights."""
import ctypes
import html
import multiprocessing
import tkinter as tk
import tkinter.font as tkfont
from concurrent.futures import ProcessPoolExecutor
import os
import sys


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
    if df["DAY"].nunique() < 2:
        raise ValueError("The file needs at least two sales dates to compare.")
    return df


def latest_days(df):
    days = sorted(df["DAY"].unique())
    return days[-1], days[-2]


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


def copy_rich(window, text):
    """Puts both formatted and plain text on the clipboard. False when only plain text could be copied."""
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
                   (user32.RegisterClipboardFormatW("HTML Format"), cf_html(to_html(text)) + b"\0"))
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


def _window(ui, parent, title, width, height):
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
                    anchor="w").pack(fill="x", padx=20, pady=(16, 0))
    ui._show_dialog_settled(win, width, height)
    return win


def _button(ui, parent, text, command):
    return ui.GradientButton(parent, text=text, fg_color=ui.ACCENT_ORANGE, hover_color=ui.HOVER_ORANGE,
                             gradient_to=ui.ACCENT_GRADIENT_END, corner_radius=8, height=38, width=200,
                             command=command, bg=ui.NAVY_BLUE)


def open_analyzer(ui, path):
    ctk = ui.ctk
    win = _window(ui, ui.app, "Daily Sale Analyzer", 620, 620)
    status = ctk.CTkLabel(win, text="Cleaning the file…", font=("Segoe UI", 11), text_color=ui.MUTED_TEXT,
                          anchor="w", justify="left", wraplength=570)
    status.pack(fill="x", padx=20, pady=(2, 8))
    bar = ctk.CTkProgressBar(win, mode="indeterminate", height=4, progress_color=ui.INFO_COLOR)
    bar.pack(fill="x", padx=20)
    bar.start()

    def form(df):
        bar.destroy()
        last, _ = latest_days(df)
        stores = ordered_stores(df["STORE_NAME"].unique())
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

        for col, name in enumerate(("Store Name", "Actual Sellout", "Hit target")):
            cell(tk.Label(grid, text=name, bg=ui.SURFACE_BG, fg=ui.SECTION_TEXT, anchor="w", padx=ui.px(8),
                          font=font + ("bold",)), 0, col)
        entries, ticks = [], []

        def focus(i):
            if 0 <= i < len(entries):
                entries[i].focus_set()
                entries[i].select_range(0, "end")
                grid.update_idletasks()
                top = entries[i].winfo_y() / max(grid.winfo_height(), 1)
                view = grid._parent_canvas.yview()
                if not view[0] <= top < view[1] - 0.05:
                    grid._parent_canvas.yview_moveto(max(top - 0.1, 0))
            return "break"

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
            bg = ui.CARD_BG
            cell(tk.Label(grid, text=store, bg=bg, fg=ui.WHITE, anchor="w", padx=ui.px(8), font=font), i + 1, 0)
            entry = cell(tk.Entry(grid, width=16, bg=bg, fg=ui.WHITE, insertbackground=ui.WHITE, relief="flat",
                                  justify="right", font=font, highlightthickness=1,
                                  highlightbackground=bg, highlightcolor=ui.ACCENT_ORANGE), i + 1, 1)
            hit = tk.BooleanVar(master=win)
            cell(tk.Checkbutton(grid, variable=hit, bg=bg, activebackground=bg, selectcolor=ui.SURFACE_BG,
                                fg=ui.WHITE, activeforeground=ui.WHITE, bd=0, takefocus=0), i + 1, 2)
            entry.bind("<<Paste>>", lambda e, i=i: paste(e, i))
            for key, step in (("<Return>", 1), ("<Down>", 1), ("<Up>", -1)):
                entry.bind(key, lambda e, j=i + step: focus(j))
            entries.append(entry)
            ticks.append(hit)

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
            show(build_report(df, actual, [s for s, t in zip(stores, ticks) if t.get()]))

        _button(ui, foot, "Generate report", generate).pack(side="right")
        ctk.CTkButton(foot, text="Clear amounts", fg_color=ui.SURFACE_BG, hover_color=ui.CANCEL_COLOR,
                      height=38, command=clear).pack(side="left")
        focus(0)

    def show(report):
        out = _window(ui, win, "Sellout Highlights", 920, 620)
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

        def copy():
            rich = copy_rich(out, text.get("1.0", "end-1c"))
            ui.show_toast("Report copied with formatting" if rich else "Report copied as plain text", "success")

        _button(ui, foot, "Copy report", copy).pack(side="right")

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

        data_btn = ctk.CTkButton(foot, text="Open cleaned data", fg_color=ui.OPEN_BTN_COLOR,
                                 hover_color=ui.OPEN_BTN_HOVER, height=38, command=open_data)
        data_btn.pack(side="left")
        ui.log_message("Success: sellout report generated.")

    key = (path, os.path.getmtime(path))
    if key in _cache:
        form(_cache[key])
        return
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
            form(_cache[key])

    poll()