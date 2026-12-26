import sys, os, math, tempfile, threading, queue, ctypes, subprocess
from pathlib import Path
import tkinter as tk
from tkinter import filedialog, messagebox
from PIL import Image, ImageDraw

formats = {
    "docx": ("Word", "#75acff"),
    "pdf": ("PDF", "#ff817b"),
    "txt": ("Text", "#73e0ca"),
    "rtf": ("Rich text", "#c1a1ff"),
    "odt": ("OpenDoc", "#ffcb79"),
    "doc": ("Word 97", "#97c6fa"),
}

WINDOWS = sys.platform == "win32"


def external_env():
    env = os.environ.copy()
    if sys.platform == "linux" and getattr(sys, "frozen", False):
        env.pop("LD_LIBRARY_PATH", None)
        if env.get("LD_LIBRARY_PATH_ORIG"):
            env["LD_LIBRARY_PATH"] = env["LD_LIBRARY_PATH_ORIG"]
    return env


def open_file(path):
    if WINDOWS:
        os.startfile(path)
    elif sys.platform == "linux":
        subprocess.Popen(["xdg-open", str(path)], env=external_env())
    else:
        subprocess.Popen(["/usr/bin/open", str(path)])


def office(src, dst):
    exe = next(
        (
            p
            for p in [
                Path("/Applications/LibreOffice.app/Contents/MacOS/soffice"),
                Path.home() / "Applications/LibreOffice.app/Contents/MacOS/soffice",
                Path(os.environ.get("PROGRAMFILES", "C:/Program Files"))
                / "LibreOffice/program/soffice.exe",
            ]
            if p.is_file()
        ),
        None,
    )
    if sys.platform == "linux":
        import shutil
        exe = shutil.which("libreoffice") or shutil.which("soffice")
    if not exe:
        raise ValueError(
            "Install LibreOffice to convert Word documents, or use Microsoft Word on Windows."
        )
    with tempfile.TemporaryDirectory() as td:
        folder = Path(td).resolve()
        fmt = "txt:Text (encoded):UTF8" if dst.suffix == ".txt" else dst.suffix[1:]
        args = [
            str(exe),
            "-env:UserInstallation=" + (folder / "profile").as_uri(),
            "--headless",
            "--convert-to",
            fmt,
            "--outdir",
            str(folder),
            str(src),
        ]
        subprocess.run(args, check=True, timeout=180, capture_output=True, env=external_env())
        out = folder / (src.stem + dst.suffix)
        if not out.is_file():
            raise ValueError("LibreOffice could not convert " + src.name)
        import shutil

        shutil.copyfile(out, dst)


def save_new(tmp, target):
    if WINDOWS:
        tmp.rename(target)
    else:
        os.link(tmp, target)


def word(src, dst):
    if not WINDOWS:
        return office(src, dst)
    import winreg

    try:
        with winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, r"Word.Application\CLSID"):
            pass
    except FileNotFoundError:
        return office(src, dst)
    import pythoncom, win32com.client

    pythoncom.CoInitialize()
    try:
        app = win32com.client.DispatchEx("Word.Application")
        try:
            app.Visible = False
            app.DisplayAlerts = 0
            app.AutomationSecurity = 3
            links = app.Options.UpdateLinksAtOpen
            try:
                app.Options.UpdateLinksAtOpen = False
                args = dict(
                    ReadOnly=True,
                    AddToRecentFiles=False,
                    ConfirmConversions=False,
                    Visible=False,
                )
                if src.suffix.lower() == ".txt":
                    args.update(Encoding=65001, NoEncodingDialog=True, Format=7)
                d = app.Documents.Open(str(src), **args)
                try:
                    if dst.suffix == ".txt":
                        dst.write_text(
                            d.Content.Text.replace("\r", "\n").replace("\x07", "\t"),
                            encoding="utf-8",
                        )
                    elif dst.suffix == ".pdf":
                        d.ExportAsFixedFormat(str(dst), 17)
                    else:
                        d.SaveAs2(
                            str(dst),
                            {".rtf": 6, ".odt": 23, ".docx": 16}[dst.suffix],
                            AddToRecentFiles=False,
                        )
                finally:
                    d.Close(0)
            finally:
                app.Options.UpdateLinksAtOpen = links
        finally:
            app.Quit(0)
    finally:
        pythoncom.CoUninitialize()


def convert(src, fmt):
    with tempfile.TemporaryDirectory(dir=src.parent) as folder:
        tmp = Path(folder) / ("copy." + fmt)
        if src.suffix.lower() == ".pdf":
            import pymupdf, docx, re

            with pymupdf.open(str(src)) as pdf:
                pages = [
                    re.sub(r"[\x00-\x08\x0b-\x1f]", "", p.get_text(sort=True)).strip()
                    for p in pdf
                ]
            if not all(pages):
                raise ValueError(
                    "A page has no readable text. Scanned PDFs need OCR first. Blank pages can also cause this error."
                )
            if fmt == "txt":
                tmp.write_text("\n\n".join(pages), encoding="utf-8")
            else:
                doc = docx.Document()
                for i, t in enumerate(pages):
                    if i:
                        doc.add_page_break()
                    doc.add_paragraph(t)
                intermediate = tmp.with_suffix(".docx")
                doc.save(intermediate)
                if fmt != "docx":
                    word(intermediate, tmp)
        else:
            word(src, tmp)
        if not tmp.stat().st_size:
            raise ValueError("The conversion produced an empty file.")
        i = 1
        while True:
            target = src.with_name(src.stem + ("" if i == 1 else f" ({i})") + "." + fmt)
            try:
                save_new(tmp, target)
                return target
            except FileExistsError:
                i += 1


def publish(tmp, src, tag):
    for i in range(1, 10000):
        target = src.with_name(
            src.stem + " - " + tag + ("" if i == 1 else f" ({i})") + tmp.suffix
        )
        try:
            save_new(tmp, target)
            return target
        except FileExistsError:
            pass
    raise ValueError("Too many copies in this folder.")


def size_dialog(root, src):
    from decimal import Decimal, InvalidOperation

    win = tk.Toplevel(root)
    win.title("Compress")
    win.resizable(False, False)
    win.attributes("-topmost", True)
    bg = "#161e2d"
    win.configure(bg=bg, padx=24, pady=20)
    win.geometry(f"+{root.winfo_rootx()+32}+{root.winfo_rooty()+70}")
    size = src.stat().st_size
    result = []
    unit = tk.StringVar(win, value="KB")

    def text(t, n=10, color="#c5cfe1"):
        l = tk.Label(
            win,
            text=t,
            bg=bg,
            fg=color,
            font=("Segoe UI", n),
            anchor="w",
            justify="left",
        )
        l.pack(anchor="w")
        return l

    text("Maximum file size", 16, "white")
    text(f"Original   {size/1000:,.2f} KB   â€¢   {size/1000000:,.3f} MB")
    row = tk.Frame(win, bg=bg)
    row.pack(fill="x", pady=12)
    field = tk.Entry(row, width=11, font=("Segoe UI", 14), relief="flat")
    field.pack(side="left", ipady=4, padx=(0, 10))
    field.insert(0, str(max(0.001, size // 2 / 1000)))
    field.select_range(0, "end")
    for u in ["KB", "MB"]:
        tk.Radiobutton(
            row,
            text=u,
            value=u,
            variable=unit,
            indicatoron=False,
            font=("Segoe UI", 11, "bold"),
            bg="#303c54",
            fg="white",
            selectcolor="#23645e",
            activebackground="#23645e",
            activeforeground="white",
            relief="flat",
            padx=12,
            pady=5,
        ).pack(side="left", padx=2)
    text(
        "Smaller limits can reduce image quality.\nYour original stays unchanged. 1 MB = 1,000 KB."
    )
    error = text("", 10, "#ff958e")

    def submit(*_):
        try:
            v = Decimal(field.get().strip())
            if not v.is_finite() or v <= 0 or v > 10**15:
                raise ValueError()
            limit = int(v * (1000 if unit.get() == "KB" else 1000000))
            if limit < 1:
                raise ValueError()
        except (ValueError, InvalidOperation):
            error.config(text="Enter a positive size, such as 500 or 1.5.")
            return
        if limit >= size:
            error.config(text="Choose a size below the original.")
            return
        result.append(limit)
        win.destroy()

    for t, fn in [
        ("Compress", submit),
        ("Auto", lambda: (result.append(None), win.destroy())),
        ("Cancel", win.destroy),
    ]:
        tk.Button(
            win,
            text=t,
            command=fn,
            font=("Segoe UI", 10, "bold"),
            bg="#73e0ca" if t == "Compress" else "#303c54",
            fg=bg if t == "Compress" else "white",
            relief="flat",
            padx=12,
            pady=6,
        ).pack(side="left", padx=(0, 8))
    win.bind("<Return>", submit)
    win.bind("<Escape>", lambda e: win.destroy())
    win.grab_set()
    field.focus_force()
    root.wait_window(win)
    return result


def compress(src, limit=None):
    original = src.stat().st_size
    if limit is not None and not 0 < limit < original:
        raise ValueError("Choose a smaller positive size.")
    profiles = [
        (240, 3000, 90),
        (180, 2200, 84),
        (144, 1800, 75),
        (115, 1400, 65),
        (90, 1080, 55),
        (72, 850, 45),
        (55, 640, 35),
        (42, 480, 28),
        (32, 320, 22),
    ]
    if limit is None:
        profiles = [profiles[2]]
    best = original
    with tempfile.TemporaryDirectory(dir=src.parent) as folder:
        tmp = Path(folder) / ("small" + src.suffix.lower())
        for dpi, edge, quality in profiles:
            if tmp.exists():
                tmp.unlink()
            encode_copy(src, tmp, dpi, edge, quality)
            count = tmp.stat().st_size
            if count <= 0:
                raise ValueError("Empty output. No file saved.")
            best = min(best, count)
            if count < original and (limit is None or count <= limit):
                return publish(tmp, src, "Compressed")
    if limit is not None:
        raise ValueError(
            f"Could not reach {limit/1000:,.3f} KB. The smallest size found was {best/1000:,.3f} KB.\nTry a larger limit. No copy was saved."
        )
    return None


def encode_copy(src, tmp, dpi, edge, quality):
    import zipfile, io

    if tmp.suffix == ".pdf":
        import pymupdf as pdf

        with pdf.open(str(src)) as d:
            if d.needs_pass:
                raise ValueError("Unlock this PDF first.")
            d.rewrite_images(
                dpi_threshold=dpi + 1, dpi_target=dpi, quality=quality, bitonal=False
            )
            d.save(str(tmp), garbage=4, deflate=True, use_objstms=1)
            with pdf.open(str(tmp)) as check:
                assert len(check) == len(d)
    else:
        with zipfile.ZipFile(src) as z, zipfile.ZipFile(
            tmp, "w", zipfile.ZIP_DEFLATED, compresslevel=9
        ) as out:
            for name in z.namelist():
                data = z.read(name)
                if name.lower().startswith("word/media/") and name.lower().endswith(
                    (".jpg", ".jpeg", ".png")
                ):
                    try:
                        with Image.open(io.BytesIO(data)) as pic:
                            if not getattr(pic, "is_animated", False):
                                pic.thumbnail((edge, edge), Image.Resampling.LANCZOS)
                                buf = io.BytesIO()
                                pic.save(
                                    buf,
                                    format=pic.format,
                                    quality=quality,
                                    optimize=True,
                                    exif=pic.info.get("exif", b""),
                                )
                                if buf.tell() < len(data):
                                    data = buf.getvalue()
                    except (OSError, ValueError):
                        pass
                out.writestr(name, data)


def merge(paths):
    import pymupdf as pdf

    with tempfile.TemporaryDirectory(
        dir=paths[0].parent
    ) as folder, pdf.open() as result:
        for i, p in enumerate(paths):
            source = p
            if p.suffix.lower() != ".pdf":
                source = Path(folder) / f"{i}.pdf"
                word(p, source)
            with pdf.open(str(source)) as part:
                if part.needs_pass:
                    raise ValueError(f"Unlock {p.name} first.")
                result.insert_pdf(part)
        tmp = Path(folder) / "merged.pdf"
        result.save(str(tmp), garbage=3, deflate=True)
        return publish(tmp, paths[0], "Merged")


def arrange(paths):
    root = tk.Tk()
    root.title("Orbit Convert â€¢ Merge to PDF")
    bg = "#11151f"
    root.configure(bg=bg, padx=22, pady=20)
    root.attributes("-topmost", True)

    def title(t, size):
        tk.Label(root, text=t, bg=bg, fg="white", font=("Segoe UI", size)).pack(
            anchor="w"
        )

    title("Merge to PDF", 17)
    title("Select a file to move it. The PDF saves beside the first file.", 10)
    box = tk.Listbox(
        root,
        width=53,
        height=8,
        bg="#202838",
        fg="white",
        selectbackground="#365b87",
        font=("Segoe UI", 11),
        borderwidth=0,
        highlightthickness=0,
        exportselection=False,
    )
    box.pack(fill="both", expand=True, pady=15)

    def refresh(i):
        box.delete(0, "end")
        for j, p in enumerate(paths):
            box.insert("end", f"  {j+1}   {p.name}")
        box.selection_set(i)
        box.see(i)

    def move(step):
        if not box.curselection():
            return
        i = box.curselection()[0]
        j = i + step
        if not step:
            paths.pop(i)
            refresh(max(0, min(i, len(paths) - 1)))
        elif 0 <= j < len(paths):
            paths[i], paths[j] = paths[j], paths[i]
            refresh(j)

    def add():
        files = filedialog.askopenfilenames(
            parent=root,
            filetypes=[("Documents", "*.pdf *.docx *.doc *.rtf *.odt *.txt")],
        )
        paths.extend(map(Path, files))
        refresh(max(0, len(paths) - 1))

    q = queue.Queue()

    def poll():
        if q.empty():
            root.after(150, poll)
            return
        r = q.get()
        if isinstance(r, Exception):
            messagebox.showerror("Merge failed", str(r), parent=root)
            for b in buttons:
                b.config(state="normal")
            buttons[-1].config(text="Merge PDF")
            root.protocol("WM_DELETE_WINDOW", root.destroy)
        else:
            if messagebox.askyesno("Merged", f"Saved {r}\n\nOpen PDF?", parent=root):
                open_file(r)
            root.destroy()

    def start():
        if len(paths) < 2:
            return messagebox.showinfo("Merge", "Add at least two files.", parent=root)
        for b in buttons:
            b.config(state="disabled")
        buttons[-1].config(text="Mergingâ€¦")
        root.protocol("WM_DELETE_WINDOW", lambda: None)

        def run():
            try:
                q.put(merge(paths))
            except Exception as e:
                q.put(e)

        threading.Thread(target=run).start()
        poll()

    buttons = []
    for t, fn in [
        ("+ Add", add),
        ("â†‘ Up", lambda: move(-1)),
        ("â†“ Down", lambda: move(1)),
        ("Remove", lambda: move(0)),
        ("Merge PDF", start),
    ]:
        b = tk.Button(
            root,
            text=t,
            command=fn,
            bg="#73e0ca" if fn == start else "#303c54",
            fg=bg if fn == start else "white",
            font=("Segoe UI", 10, "bold"),
            relief="flat",
            padx=9,
            pady=5,
        )
        buttons.append(b)
        b.pack(side="left", padx=3)
    refresh(0)
    root.mainloop()


def picker(src):

    root = tk.Tk()
    root.withdraw()
    if not src:
        paths = filedialog.askopenfilenames(
            title="Orbit Convert â€” Choose one file or several to merge",
            filetypes=[("Documents", " ".join("*." + x for x in formats))],
        )
        if len(paths) > 1:
            root.destroy()
            return arrange(list(map(Path, paths)))
        src = paths[0] if paths else ""
    if not src:
        return
    src = Path(src).resolve()
    ext = src.suffix[1:].lower()
    if ext not in formats or not src.is_file():
        return messagebox.showerror(
            "Convert", "Choose a Word, PDF, TXT, RTF or ODT file."
        )
    opts = [x for x in formats if x not in (ext, "doc")]
    root.title("Convert")
    root.overrideredirect(True)
    root.attributes("-topmost", True)
    if WINDOWS:
        root.attributes("-transparentcolor", "#010203")
    formats.update(
        {"compress": ("Reduce size", "#ffcb79"), "merge": ("To PDF", "#73e0ca")}
    )
    if ext in ("pdf", "docx"):
        opts.append("compress")
    opts.append("merge")
    s = 460
    x, y = root.winfo_pointerxy()
    rect = ctypes.wintypes.RECT(
        0, 0, root.winfo_screenwidth(), root.winfo_screenheight()
    )
    if WINDOWS:
        ctypes.windll.user32.SystemParametersInfoW(48, 0, ctypes.byref(rect), 0)
    root.geometry(
        f"{s}x{s}+{max(0,min(x-230,rect.right-s))}+{max(0,min(y-230,rect.bottom-s))}"
    )
    c = tk.Canvas(root, width=s, height=s, bg="#010203", highlightthickness=0)
    c.pack()
    points = [
        (
            230 + 153 * math.sin(i * math.tau / len(opts)),
            230 - 153 * math.cos(i * math.tau / len(opts)),
        )
        for i in range(len(opts))
    ]
    q = queue.Queue()
    state = ["", -1]

    def label(x, y, t, size, color="white", weight="normal"):
        c.create_text(x, y, text=t, font=("Segoe UI", -size, weight), fill=color)

    def draw():
        busy, hover = state
        c.delete("all")
        im = Image.new("RGB", (1380, 1380), "#010203")
        pen = ImageDraw.Draw(im)

        def circle(x, y, r, bg, line):
            pen.ellipse(
                tuple(round(v * 3) for v in (x - r, y - r, x + r, y + r)),
                fill=bg,
                outline=line,
                width=4,
            )

        circle(230, 230, 226, "#11151f", "#434c60")
        circle(230, 230, 153, "#11151f", "#384154")
        circle(230, 230, 95, "#1b2231", "#37435a")
        for i, (a, b) in enumerate(points):
            active = opts[i] == busy or i == hover
            circle(
                a,
                b,
                51,
                "#303c54" if active else "#202838",
                formats[opts[i]][1] if active else "#3a465b",
            )
        # Tk reads binary PPM directly, including in frozen builds.
        pixels = im.resize((460, 460), Image.Resampling.LANCZOS).tobytes()
        c.pic = tk.PhotoImage(master=c, data=b"P6\n460 460\n255\n" + pixels, format="PPM")
        c.create_image(0, 0, image=c.pic, anchor="nw")
        for f, (a, b) in zip(opts, points):
            name, color = formats[f]
            label(
                a,
                b - 11,
                f.title() if len(f) > 4 else f.upper(),
                15 if len(f) > 4 else 19,
                color,
                "bold",
            )
            label(a, b + 13, name, 13, "#dce3f2")
        label(230, 190, ext.upper(), 13, formats[ext][1], "bold")
        label(
            230,
            216,
            src.name if len(src.name) < 17 else src.stem[:10] + "â€¦" + src.suffix,
            14,
        )
        label(230, 245, "Workingâ€¦" if busy else "Choose action", 17, "white", "bold")
        label(230, 275, "Please wait" if busy else "Ã—  Cancel", 13, "#b4c4df")

    def hit(e):
        for i, (a, b) in enumerate(points):
            if math.hypot(e.x - a, e.y - b) <= 51:
                return i
        return -1

    def move(e):
        if state[0]:
            return
        i = hit(e)
        if i != state[1]:
            state[1] = i
            draw()

    def close(*_):
        if not state[0]:
            root.destroy()

    def poll():
        if q.empty():
            root.after(100, poll)
            return
        r = q.get()
        root.withdraw()
        if isinstance(r, Exception):
            messagebox.showerror("Operation failed", str(r), parent=root)
            state[:] = ["", -1]
            draw()
            root.deiconify()
            root.focus_force()
        else:
            if r is None:
                messagebox.showinfo(
                    "Compress",
                    "No smaller copy was possible. Your original is unchanged.",
                    parent=root,
                )
                root.destroy()
                return
            summary = (
                f"{src.stat().st_size/1000:,.3f} KB â†’ {r.stat().st_size/1000:,.3f} KB"
                if state[0] == "compress"
                else "Saved beside the original"
            )
            if messagebox.askyesno(
                "Copy saved",
                f"{summary}\n\n{r.name}\n\nOpen the new file?",
                parent=root,
            ):
                open_file(r)
            root.destroy()

    def click(e):
        if state[0]:
            return
        i = hit(e)
        if i < 0:
            if abs(e.x - 230) < 55 and abs(e.y - 275) < 18:
                close()
            return
        if opts[i] == "merge":
            state[0] = "merge"
            root.destroy()
            return
        if opts[i] == "compress":
            choice = size_dialog(root, src)
            if not choice:
                return
        state[0] = opts[i]
        draw()

        def run():
            try:
                q.put(
                    compress(src, choice[0])
                    if opts[i] == "compress"
                    else convert(src, opts[i])
                )
            except Exception as exc:
                q.put(exc)

        threading.Thread(target=run).start()
        poll()

    c.configure(cursor="hand2")
    c.bind("<Motion>", move)
    c.bind("<Button-1>", click)
    root.bind("<Escape>", close)
    draw()
    root.deiconify()
    root.after(100, root.focus_force)
    root.mainloop()
    if state[0] == "merge":
        arrange([src])


def main():
    import ctypes.wintypes
    import updates

    if sys.platform == "linux" and sys.argv[1:] == ["--desktop-test"]:
        with tempfile.TemporaryDirectory() as td:
            import docx, pymupdf
            sample = Path(td) / "Orbit example.docx"
            document = docx.Document()
            document.add_paragraph("Orbit example")
            document.save(sample)
            pdf = convert(sample, "pdf")
            with pymupdf.open(str(pdf)) as pages:
                assert "Orbit example" in pages[0].get_text()
            def verify_window(root):
                root.update()
                canvas = next(w for w in root.winfo_children() if isinstance(w, tk.Canvas))
                assert canvas.winfo_viewable() and len(canvas.find_all()) > 10
                root.destroy()
            tk.Tk.mainloop = verify_window
            picker(pdf)
        return
    if sys.argv[1:] == ["--self-test"]:
        import pymupdf, docx

        if WINDOWS:
            import pythoncom, win32com.client
        with tempfile.TemporaryDirectory() as td:
            sample = Path(td) / "sample.pdf"
            with pymupdf.open() as pdf:
                pdf.new_page().insert_text((20, 40), "Orbit")
                pdf.save(str(sample))
            assert convert(sample, "txt").read_text().strip() == "Orbit"
        return
    if WINDOWS:
        ctypes.windll.user32.SetProcessDPIAware()
    updates.start()
    paths = [Path(a).absolute() for a in sys.argv[1:]]
    if any(p.suffix[1:].lower() not in formats or not p.is_file() for p in paths):
        return messagebox.showerror(
            "Orbit Convert", "Select PDF, TXT, RTF, ODT, DOC or DOCX documents."
        )
    if len(paths) > 1:
        arrange(paths)
    else:
        picker(paths[0] if paths else "")


if __name__ == "__main__":
    try:
        main()
    except Exception as exc:
        if sys.argv[1:] not in (["--desktop-test"], ["--self-test"]):
            messagebox.showerror("Orbit Convert", str(exc))
        raise
