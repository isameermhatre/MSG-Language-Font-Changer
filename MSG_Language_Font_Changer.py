"""MSG Language Font Changer. Needs Windows, classic Outlook and: pip install pywin32"""
import csv, ctypes, html, queue, re, shutil, sys, tempfile, threading, unicodedata, webbrowser
import tkinter as tk
from datetime import datetime
from pathlib import Path
from tkinter import filedialog, font as tkfont, messagebox, ttk

AUTO = "Auto (from folder or file name)"
LANGUAGE_FONTS = {
    "German (de-DE)": "Segoe UI", "Spanish International (es-ES)": "Segoe UI",
    "French (fr-FR)": "Segoe UI", "Italian (it-IT)": "Segoe UI",
    "Japanese (ja-JP)": "MS Gothic", "Korean (ko-KR)": "Malgun Gothic",
    "Portuguese Brazil (pt-BR)": "Segoe UI", "Turkish (tr-TR)": "Segoe UI",
    "Chinese Simplified (zh-CN)": "Microsoft YaHei", "Chinese Traditional (zh-TW)": "Microsoft JhengHei",
}
FONTS = ["Segoe UI", "MS Gothic", "Meiryo", "Yu Gothic", "Malgun Gothic", "Microsoft YaHei", "Microsoft JhengHei"]
SYMBOL_FONTS = re.compile(r"wingdings|webdings|symbol|mdl2", re.I)  # replacing these breaks bullets and icons
THEMES = {
    False: dict(bg="#eef1f5", panel="#ffffff", fg="#17202b", accent="#1f5fbf", on="#ffffff", line="#c7cfda"),
    True: dict(bg="#161b22", panel="#212833", fg="#e6ebf2", accent="#6ea8fe", on="#0d1420", line="#3a4454"),
}


def apply_font_to_html(body, font):
    """Replace the fonts an email declares, keeping symbol fonts."""
    def declaration(m):
        return m[0] if SYMBOL_FONTS.search(m[2]) else m[1] + font

    def css(text):
        return re.sub(r"""(?i)((?:mso-[a-z]+-)?font-family\s*:\s*)((?:&quot;.*?&quot;|&#39;.*?&#39;|"[^"]*"|'[^']*'|[^;{}"'&!])+)""", declaration, text)

    def block(m):
        parts = re.split(r"(?is)(@font-face\s*\{[^}]*\})", m[2])  # leave font definitions alone
        return m[1] + "".join(p if i % 2 else css(p) for i, p in enumerate(parts)) + m[3]

    body = re.sub(r"(?is)(<style\b[^>]*>)(.*?)(</style>)", block, body)
    body = re.sub(r"""(?is)(\bstyle\s*=\s*)(["'])(.*?)\2""", lambda m: m[1] + m[2] + css(m[3]) + m[2], body)
    body = re.sub(r"""(?is)(<font\b[^>]*?\bface\s*=\s*)("[^"]*"|'[^']*'|[^\s>]+)""",
                  lambda m: m[0] if SYMBOL_FONTS.search(m[2]) else f'{m[1]}"{font}"', body)
    default = f"<style>body,table,td,div,p,li{{font-family:{font},sans-serif;mso-fareast-font-family:{font};}}</style>"
    body, count = re.subn(r"(?i)</head\s*>", lambda m: default + m[0], body, count=1)
    return body if count else default + body


def fonts_in(body):
    """Font names an email declares (first choice of each list)."""
    found = re.findall(r"""(?i)font-family\s*:\s*([^;{}<>]+)""", html.unescape(body))
    found += re.findall(r"""(?i)<font\b[^>]*?\bface\s*=\s*["']?([^"'>]+)""", body)
    names = {value.split(",")[0].strip(" \"'") for value in found}
    return sorted(name for name in names if name)


def visible_characters(body):
    text = re.sub(r"(?is)<!--.*?-->|<(head|style|script)\b.*?</\1>|<[^>]+>", " ", body)
    # Skip spaces, control characters and private-use symbol bullets.
    return sorted(c for c in set(html.unescape(text)) if unicodedata.category(c)[0] not in "CZ")


def missing_characters(body, font):
    """Characters the font has no glyph for (Windows only; None if unchecked)."""
    if sys.platform != "win32":
        return None
    from ctypes import wintypes as w
    gdi = ctypes.WinDLL("gdi32")
    gdi.CreateCompatibleDC.restype = gdi.CreateFontW.restype = gdi.SelectObject.restype = w.HANDLE
    gdi.CreateCompatibleDC.argtypes = [w.HANDLE]
    gdi.CreateFontW.argtypes = [ctypes.c_int] * 5 + [w.DWORD] * 8 + [w.LPCWSTR]
    gdi.SelectObject.argtypes = [w.HANDLE, w.HANDLE]
    gdi.DeleteObject.argtypes = gdi.DeleteDC.argtypes = [w.HANDLE]
    gdi.GetGlyphIndicesW.argtypes = [w.HANDLE, w.LPCWSTR, ctypes.c_int, ctypes.POINTER(w.WORD), w.DWORD]
    characters = [c for c in visible_characters(body) if ord(c) <= 0xFFFF]  # emoji are not checked
    device = gdi.CreateCompatibleDC(None)
    handle = gdi.CreateFontW(-16, 0, 0, 0, 400, 0, 0, 0, 1, 0, 0, 0, 0, font)
    previous = gdi.SelectObject(device, handle)
    try:
        glyphs = (w.WORD * len(characters))()
        if characters and gdi.GetGlyphIndicesW(device, "".join(characters), len(characters), glyphs, 1) == 0xFFFFFFFF:
            return None
        return [c for c, glyph in zip(characters, glyphs) if glyph == 0xFFFF]
    finally:
        gdi.SelectObject(device, previous)
        gdi.DeleteObject(handle)
        gdi.DeleteDC(device)


def measure(body):
    """Things a font change should leave exactly as they were."""
    markup = re.sub(r"(?is)<!--.*?-->|<(head|style|script)\b.*?</\1>", " ", body)
    text = "".join(html.unescape(re.sub(r"<[^>]+>", "", markup)).split())

    def count(pattern):
        return len(re.findall(pattern, markup, re.I))

    symbols = sum(bool(SYMBOL_FONTS.search(value)) for value in re.findall(
        r"""(?i)(?:font-family\s*:|\bface\s*=)\s*["']?([^;"'<>]+)""", html.unescape(markup)))
    return {"bullets or numbering": count(r"<li\b") + count(r"mso-list\s*:\s*l\d"), "symbol-font bullets": symbols,
            "tables": count(r"<table\b"), "table rows": count(r"<tr\b"), "images": count(r"<img\b|<v:imagedata\b"),
            "links": count(r"<a\b[^>]*\bhref")}, text, markup


def differences(before, after, font):
    """Compare (HTML, attachment names) pairs. An empty list means nothing was found."""
    old, old_text, _ = measure(before[0])
    new, new_text, markup = measure(after[0])
    found = [f"{name}: {old[name]} before, {new[name]} after" for name in old if old[name] != new[name]]
    if old_text != new_text:
        position = next((i for i, (a, b) in enumerate(zip(old_text, new_text)) if a != b), min(len(old_text), len(new_text)))
        found.append(f"text differs from character {position + 1} ({len(old_text)} before, {len(new_text)} after)")
    if before[1] != after[1]:
        found.append(f"attachments: {len(before[1])} before, {len(after[1])} after, or names changed")
    others = [n for n in fonts_in(markup) if n.lower() != font.lower() and not SYMBOL_FONTS.search(n)]
    if others:
        found.append("other fonts remain: " + ", ".join(others))
    return found


def attachment_names(mail):
    names = []
    for index in range(1, mail.Attachments.Count + 1):
        item = mail.Attachments.Item(index)
        try:
            names.append(str(item.FileName))
        except Exception:
            names.append(str(item.DisplayName))
    return sorted(names)


def comparison_page(before, after):
    """Both versions side by side. Scripts and remote content are blocked."""
    frames = "".join(f'<section><h3>{title}</h3><iframe sandbox="" srcdoc="{html.escape(body)}"></iframe></section>'
                     for title, body in (("Original", before), ("With new font", after)))
    return ('<!doctype html><meta charset="utf-8"><meta http-equiv="Content-Security-Policy" '
            "content=\"default-src 'none'; style-src 'unsafe-inline'; img-src data:\">"
            "<style>body{display:flex;gap:12px;font-family:sans-serif}section{flex:1}"
            "iframe{width:100%;height:85vh;background:#fff}</style>" + frames)


def language_for(path, choice):
    if choice != AUTO:
        return choice
    for text in (path.parent.name, path.stem):
        for name in LANGUAGE_FONTS:
            if re.search(rf"(?<![a-z]){name[-6:-1]}(?![a-z])", text, re.I):
                return name
    return None


def free_path(folder, source):
    """A path that does not exist yet, so nothing is ever overwritten."""
    target, number = folder / source.name, 2
    while target.exists():
        target, number = folder / f"{source.stem} ({number}){source.suffix}", number + 1
    return target


class App:
    def __init__(self, root):
        self.root = root
        root.title("MSG Language Font Changer")
        root.geometry("1000x700")
        root.minsize(880, 560)
        self.files, self.output, self.dark, self.busy = [], None, False, False
        self.overrides, self.roots, self.created, self.temp = {}, {}, [], None
        self.events, self.stop = queue.Queue(), threading.Event()
        self.language = tk.StringVar(value=AUTO)
        self.font = tk.StringVar(value="Automatic")
        self.status = tk.StringVar(value="Add MSG files and choose an output folder.")
        self.build()
        self.theme()
        root.protocol("WM_DELETE_WINDOW", self.close)
        root.after(80, self.poll)

    def build(self):
        main = ttk.Frame(self.root, padding=16)
        main.pack(fill="both", expand=True)
        top = ttk.Frame(main)
        top.pack(fill="x")
        ttk.Label(top, text="MSG Language Font Changer", font=("Segoe UI Semibold", 18)).pack(side="left")
        link = ttk.Label(top, text="Help me understand this tool", style="Link.TLabel", cursor="hand2")
        link.pack(side="right")
        link.bind("<Button-1>", self.help)
        row = ttk.Frame(main)
        row.pack(fill="x", pady=10)
        self.locked = []

        def button(parent, text, command, **options):
            widget = ttk.Button(parent, text=text, command=command, **options)
            widget.pack(side="left", padx=(0, 8))
            return widget

        for text, command in (("Add files", self.add_files), ("Add folder", self.add_folder),
                              ("Remove selected", self.remove), ("Output folder", self.pick_output)):
            self.locked.append(button(row, text, command))
        self.theme_button = ttk.Button(row, command=self.toggle)
        self.theme_button.pack(side="right")

        choices = ttk.Frame(main)
        choices.pack(fill="x", pady=(0, 10))
        for text, var, values, width in (("Language", self.language, [AUTO, *LANGUAGE_FONTS], 32),
                                         ("Font", self.font, ["Automatic", *FONTS], 22)):
            ttk.Label(choices, text=text).pack(side="left", padx=(0, 6))
            box = ttk.Combobox(choices, textvariable=var, values=values, width=width, state="readonly")
            box.pack(side="left", padx=(0, 20))
            box.bind("<<ComboboxSelected>>", lambda _: None if self.tree.selection() else self.refresh())
            self.locked.append(box)

        for text, command in (("Apply to selected", self.override), ("Reset selected", self.reset)):
            self.locked.append(button(choices, text, command))
        self.keep = tk.BooleanVar(value=True)
        keep = ttk.Checkbutton(choices, text="Keep folder structure", variable=self.keep)
        keep.pack(side="right")
        self.locked.append(keep)

        self.tree = ttk.Treeview(main, columns=("file", "language", "font", "status"), show="headings")
        for name, width in (("file", 420), ("language", 210), ("font", 150), ("status", 170)):
            self.tree.heading(name, text=name.title())
            self.tree.column(name, width=width, stretch=name == "file")
        self.tree.pack(fill="both", expand=True)

        actions = ttk.Frame(main)
        actions.pack(fill="x", pady=10)
        self.test_button = button(actions, "Test run", lambda: self.run(save=False))
        self.run_button = button(actions, "Apply fonts", self.run, style="Accent.TButton")
        self.cancel_button = button(actions, "Cancel", self.stop.set, state="disabled")
        for text, command in (("Preview", self.preview), ("Undo last run", self.undo)):
            self.locked.append(button(actions, text, command))
        ttk.Button(actions, text="Exit application", command=self.close).pack(side="right")
        self.progress = ttk.Progressbar(main)
        self.progress.pack(fill="x")
        ttk.Label(main, textvariable=self.status).pack(anchor="w", pady=6)
        self.log_box = tk.Text(main, height=4, relief="flat", wrap="word", state="disabled")
        self.log_box.pack(fill="x")

    def theme(self):
        c = self.colors = THEMES[self.dark]
        style = ttk.Style()
        style.theme_use("clam")
        self.root.configure(bg=c["bg"])
        style.configure(".", background=c["bg"], foreground=c["fg"], bordercolor=c["line"], lightcolor=c["line"], darkcolor=c["line"], troughcolor=c["panel"], font=("Segoe UI", 10))
        style.configure("TButton", background=c["panel"], padding=(10, 6))
        style.map("TButton", background=[("active", c["line"])], foreground=[("disabled", c["line"])])
        style.configure("Accent.TButton", background=c["accent"], foreground=c["on"])
        style.map("Accent.TButton", background=[("disabled", c["panel"]), ("active", c["accent"])])
        style.configure("TCombobox", fieldbackground=c["panel"], background=c["panel"], arrowcolor=c["fg"])
        style.map("TCombobox", fieldbackground=[("readonly", c["panel"])], foreground=[("readonly", c["fg"])])
        style.configure("Treeview", background=c["panel"], fieldbackground=c["panel"], rowheight=26)
        style.map("Treeview", background=[("selected", c["accent"])], foreground=[("selected", c["on"])])
        style.configure("Treeview.Heading", background=c["bg"])
        style.map("Treeview.Heading", background=[("active", c["bg"])])
        style.configure("Horizontal.TProgressbar", background=c["accent"])
        style.configure("Link.TLabel", foreground=c["accent"], font=("Segoe UI", 10, "underline"))
        self.tree.tag_configure("Review", foreground="#f2b85c" if self.dark else "#9a5b00")
        self.tree.tag_configure("Failed", foreground="#ff8a80" if self.dark else "#b3261e")
        self.log_box.configure(bg=c["panel"], fg=c["fg"])
        self.theme_button.configure(text="Light mode" if self.dark else "Dark mode")

    def toggle(self):
        self.dark = not self.dark
        self.theme()

    def plan(self, path):
        choice, font = self.overrides.get(path, (self.language.get(), self.font.get()))
        language = language_for(path, choice)
        if font == "Automatic":
            font = LANGUAGE_FONTS.get(language)
        return language, font

    def refresh(self):
        self.tree.delete(*self.tree.get_children())
        for index, path in enumerate(self.files):
            language, font = self.plan(path)
            self.tree.insert("", "end", iid=str(index), values=(str(path), language or "Not found", font or "-", "Ready" if font else "Choose a language"))

    def override(self):
        for i in self.tree.selection():
            self.overrides[self.files[int(i)]] = (self.language.get(), self.font.get())
        self.refresh()

    def reset(self):
        for i in self.tree.selection():
            self.overrides.pop(self.files[int(i)], None)
        self.language.set(AUTO)
        self.font.set("Automatic")
        self.refresh()

    def add(self, paths):
        self.files += [p for p in dict.fromkeys(map(Path, paths)) if p not in self.files]
        self.refresh()
        self.status.set(f"{len(self.files)} file(s) listed.")

    def add_files(self):
        self.add(filedialog.askopenfilenames(filetypes=[("Outlook MSG files", "*.msg")]))

    def add_folder(self):
        folder = filedialog.askdirectory()
        if folder:
            root = Path(folder)
            found = sorted(p for p in root.rglob("*") if p.suffix.lower() == ".msg")
            # If a locale folder itself was chosen, keep its name in the output.
            if language_for(root / "x", AUTO):
                root = root.parent
            self.roots.update({p: root for p in found})
            self.add(found)

    def remove(self):
        chosen = {int(i) for i in self.tree.selection()}
        self.files = [p for i, p in enumerate(self.files) if i not in chosen]
        self.refresh()

    def pick_output(self):
        folder = filedialog.askdirectory()
        if folder:
            self.output = Path(folder)
            self.log(f"Output folder: {folder}")

    def log(self, text):
        self.log_box.configure(state="normal")
        self.log_box.insert("end", text + "\n")
        self.log_box.see("end")
        self.log_box.configure(state="disabled")

    def run(self, save=True):
        jobs = []
        for i, p in enumerate(self.files):
            language, font = self.plan(p)
            root = self.roots.get(p)
            sub = p.parent.relative_to(root) if root and self.keep.get() else Path()
            jobs.append((str(i), p, font, language or "", sub))
        jobs = [job for job in jobs if job[2]]
        if not jobs or (save and not self.output):
            messagebox.showwarning("Not ready", "Add files with a known language and choose an output folder.")
            return
        self.busy = True
        self.stop.clear()
        self.progress.configure(value=0, maximum=len(jobs))
        if save:
            self.created = []
        installed = {name.lower() for name in tkfont.families()}
        for name in sorted({job[2] for job in jobs if job[2].lower() not in installed}):
            self.log(f"Warning: the font {name} does not appear to be installed.")
        for widget in self.locked + [self.run_button, self.test_button]:
            widget.configure(state="disabled")
        self.cancel_button.configure(state="normal")
        threading.Thread(target=self.work, args=(jobs, self.output, save), daemon=True).start()

    def work(self, jobs, output, save):
        ok, review, lines, records = 0, 0, [], []
        try:
            import pythoncom
            import win32com.client
            pythoncom.CoInitialize()
            namespace = win32com.client.Dispatch("Outlook.Application").GetNamespace("MAPI")
            for number, (row, source, font, language, sub) in enumerate(jobs, 1):
                if self.stop.is_set():
                    break
                mail, before, after, saved, missing, details = None, [], [], "", "", ""
                try:
                    mail = namespace.OpenSharedItem(str(source.resolve()))
                    if not mail.HTMLBody:
                        raise RuntimeError("Outlook found no body to change.")
                    original = mail.HTMLBody
                    source_view = (original, attachment_names(mail))
                    before = fonts_in(original)
                    changed = apply_font_to_html(original, font)
                    found = missing_characters(original, font)
                    missing = "Not checked" if found is None else " ".join(f"{c} (U+{ord(c):04X})" for c in found)
                    if save:
                        mail.HTMLBody = changed
                        (output / sub).mkdir(parents=True, exist_ok=True)
                        target = free_path(output / sub, source)
                        mail.SaveAs(str(target.resolve()), 9)  # 9 = Unicode MSG
                        self.created.append(target)
                        saved = str(target)
                        # Reopen the saved file so the check covers what was really written.
                        copy = namespace.OpenSharedItem(str(target.resolve()))
                        try:
                            written = (copy.HTMLBody, attachment_names(copy))
                        finally:
                            copy.Close(1)
                        line = f"{source.name} -> {target.name} ({font})"
                    else:
                        written = (changed, source_view[1])
                        line = f"TEST: {source.name} ({font})"
                    after = fonts_in(written[0])
                    issues = differences(source_view, written, font)
                    if found:
                        issues.append(f"missing in {font}: {missing[:200]}")
                    details = "; ".join(issues)
                    result = "Review" if issues else "Passed"
                    line = f"{result.upper()}: {line}" + (f". {details}" if issues else "")
                    review += bool(issues)
                    ok += 1
                except Exception as error:
                    result, line = "Failed", f"FAILED: {source.name}: {error}"
                finally:
                    if mail is not None:
                        try:
                            mail.Close(1)  # discard changes to the opened original
                        except Exception:
                            pass
                lines.append(line)
                records.append([str(source), language, font, "; ".join(before), "; ".join(after), missing, result, details, saved or line])
                self.events.put(("row", row, result, line, number))
        except Exception as error:
            lines.append(f"Could not start Outlook: {error}")
            self.events.put(("log", lines[-1]))
        summary = f"{'Cancelled' if self.stop.is_set() else 'Finished'}: {ok - review} passed, {review} to review, {len(jobs) - ok} not completed."
        if not save:
            summary = f"Test run, nothing saved. {summary}"
            self.events.put(("done", summary))
            return
        try:
            stamp = f"{datetime.now():%Y%m%d_%H%M%S}"
            (output / f"font_log_{stamp}.txt").write_text("\n".join([summary, *lines]), encoding="utf-8")
            with open(output / f"font_report_{stamp}.csv", "w", newline="", encoding="utf-8-sig") as handle:
                writer = csv.writer(handle)
                writer.writerow(["File", "Language", "Chosen font", "Fonts before", "Fonts after", "Missing characters", "Result", "Check details", "Saved as or error"])
                for record in records:
                    # Stop email text from being run as a spreadsheet formula.
                    writer.writerow(["'" + v if v.startswith(("=", "+", "-", "@")) else v for v in record])
        except OSError as error:
            self.events.put(("log", f"Log not saved: {error}"))
        self.events.put(("done", summary))

    def poll(self):
        while not self.events.empty():
            kind, *data = self.events.get()
            if kind == "row":
                row, result, line, number = data
                self.tree.set(row, "status", result)
                self.tree.item(row, tags=(result,))
                self.progress["value"] = number
                self.log(line)
            elif kind == "log":
                self.log(data[0])
            else:
                self.busy = False
                self.status.set(data[0])
                for widget in self.locked:
                    widget.configure(state="readonly" if isinstance(widget, ttk.Combobox) else "normal")
                self.run_button.configure(state="normal")
                self.test_button.configure(state="normal")
                self.cancel_button.configure(state="disabled")
        self.root.after(80, self.poll)

    def preview(self):
        rows = self.tree.selection()
        if not rows:
            messagebox.showinfo("Preview", "Select a file first.")
            return
        path = self.files[int(rows[0])]
        font = self.plan(path)[1]
        if not font:
            messagebox.showinfo("Preview", "Choose a language for this file first.")
            return
        try:
            import win32com.client
            mail = win32com.client.Dispatch("Outlook.Application").GetNamespace("MAPI").OpenSharedItem(str(path.resolve()))
            try:
                body = mail.HTMLBody
            finally:
                mail.Close(1)
            self.temp = self.temp or Path(tempfile.mkdtemp(prefix="font_preview_"))
            page = self.temp / "preview.html"
            page.write_text(comparison_page(body, apply_font_to_html(body, font)), encoding="utf-8")
            webbrowser.open(page.as_uri())
        except Exception as error:
            messagebox.showerror("Preview not available", str(error))

    def undo(self):
        if not self.created:
            messagebox.showinfo("Undo", "There is no run to undo in this session.")
            return
        if not messagebox.askyesno("Undo last run?", f"Delete the {len(self.created)} copies it created? Originals are not touched."):
            return
        left = []
        for path in self.created:
            try:
                path.unlink(missing_ok=True)
            except OSError as error:
                left.append(path)
                self.log(f"Could not delete {path.name}: {error}")
        self.log(f"Deleted {len(self.created) - len(left)} copies. Logs and reports were kept.")
        self.created = left
        self.refresh()

    def help(self, event=None):
        messagebox.showinfo("About this tool", "Changes the font in Outlook .msg emails to suit each language, for localization work.\n\n"
                            "1. Add MSG files or a folder.\n2. Choose an output folder.\n3. Check the language and font for each file.\n4. Click Apply fonts.\n\n"
                            "Auto mode reads a locale such as ja-JP from the folder or file name. New copies are saved; originals are not changed.\n\n"
                            "Needs Windows and classic Outlook.")

    def close(self):
        if self.busy:
            self.stop.set()
            self.status.set("Cancelling. Exit again once the current file finishes.")
        else:
            if self.temp:
                shutil.rmtree(self.temp, ignore_errors=True)
            self.root.destroy()


if __name__ == "__main__":
    window = tk.Tk()
    App(window)
    window.mainloop()
