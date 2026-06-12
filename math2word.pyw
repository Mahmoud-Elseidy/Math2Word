"""
Math2Word — paste a message copied from ChatGPT / Claude / Gemini
and convert it to a Word (.docx) file with native, editable equations.

THE COPY METHOD MATTERS
-----------------------
Use the chat message's **Copy button** (or Claude's copy icon). That puts the
real markdown/LaTeX (or MathML) on the clipboard.

Do NOT select the text with the mouse and Ctrl+C — that grabs only the *visual*
rendering, where fractions have already collapsed into "=====" / "-----" bars
and brackets. Once that happens the equations are gone and nothing can rebuild
them. The Preview button below shows you exactly what you'll get, so you can
catch a bad copy before exporting.

SNIP (image OCR) — the Mathpix-style fallback
---------------------------------------------
When a copy has no usable math (mouse-selected, unrendered, or an image), click
✂ Snip and drag a box around the equation on screen. A local LaTeX-OCR model
(pix2tex) reads the pixels and drops the LaTeX into the editor as $$…$$, which
then converts like any other equation. Works no matter how broken the clipboard
copy is, because it reads the rendered picture.

Requires: pip install pypandoc-binary beautifulsoup4 pix2tex pillow
"""

import datetime
import os
import re
import subprocess
import sys
import tempfile
import threading
import webbrowser
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, messagebox, ttk

import pypandoc
from bs4 import BeautifulSoup
from PIL import Image, ImageGrab

# Resolve the app's resource directory for both source runs and a frozen .exe
if getattr(sys, "frozen", False):
    _APP_DIR = sys._MEIPASS  # PyInstaller unpack dir
else:
    _APP_DIR = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, _APP_DIR)
from repair import repair as repair_corrupted

# Optional drag-and-drop support (graceful fallback if tkinterdnd2 is missing)
try:
    from tkinterdnd2 import DND_FILES, TkinterDnD
    _BaseTk = TkinterDnD.Tk
    _HAS_DND = True
except Exception:
    _BaseTk = tk.Tk
    _HAS_DND = False

_IMAGE_EXTS = {".png", ".jpg", ".jpeg", ".bmp", ".gif", ".tif", ".tiff", ".webp"}
_TEXT_EXTS = {".txt", ".md", ".markdown", ".tex"}

DEFAULT_DIR = Path.home() / "Desktop"
CREATE_NO_WINDOW = 0x08000000
MD_FORMAT = "markdown+tex_math_dollars+tex_math_single_backslash+pipe_tables"

_OCR_MODEL = None  # lazily loaded pix2tex LatexOCR (heavy import)


def get_ocr_model():
    global _OCR_MODEL
    if _OCR_MODEL is None:
        from pix2tex.cli import LatexOCR
        _OCR_MODEL = LatexOCR()
    return _OCR_MODEL


# --------------------------------------------------------------------------- #
#  Clipboard (rich HTML flavor)
# --------------------------------------------------------------------------- #
def get_clipboard_html() -> str:
    fd, tmp = tempfile.mkstemp(suffix=".html")
    os.close(fd)
    ps = (
        "$h = Get-Clipboard -TextFormatType Html; "
        "if ($h) { [IO.File]::WriteAllText('%s', ($h -join [Environment]::NewLine), "
        "[Text.Encoding]::UTF8) } else { [IO.File]::WriteAllText('%s','',[Text.Encoding]::UTF8) }"
        % (tmp, tmp)
    )
    try:
        subprocess.run(["powershell", "-NoProfile", "-NonInteractive", "-Command", ps],
                       capture_output=True, timeout=15, creationflags=CREATE_NO_WINDOW)
        data = Path(tmp).read_text(encoding="utf-8", errors="replace")
    except Exception:
        data = ""
    finally:
        try:
            os.unlink(tmp)
        except OSError:
            pass
    return data


def extract_fragment(cf_html: str) -> str:
    if not cf_html or not cf_html.strip():
        return ""
    start = cf_html.find("<!--StartFragment-->")
    end = cf_html.find("<!--EndFragment-->")
    if start != -1 and end != -1:
        return "<!DOCTYPE html><html><body>%s</body></html>" % cf_html[start + 20:end]
    i = cf_html.lower().find("<html")
    return cf_html[i:] if i != -1 else cf_html


def html_has_math(html: str) -> bool:
    low = html.lower()
    return any(t in low for t in ("<math", "katex", "mjx-container", "mathjax"))


def clean_html(html: str) -> str:
    soup = BeautifulSoup(html, "html.parser")
    for el in soup.select(".katex-html"):
        el.decompose()
    for el in soup.find_all("mjx-container"):
        mml = el.find("math")
        el.replace_with(mml) if mml else el.decompose()
    for el in soup.find_all(attrs={"aria-hidden": "true"}):
        el.decompose()
    for tag in soup(["style", "script"]):
        tag.decompose()
    return str(soup)


# --------------------------------------------------------------------------- #
#  Plain-text / markdown fallback + corruption detection
# --------------------------------------------------------------------------- #
def normalize_math(text: str) -> str:
    text = text.replace("\r\n", "\n")
    text = re.sub(r"\\\\([\[\]()])", r"\\\1", text)
    text = re.sub(r"\\\[(.*?)\\\]", r"$$\1$$", text, flags=re.DOTALL)
    text = re.sub(r"\\\((.*?)\\\)", lambda m: "$" + m.group(1).strip() + "$",
                  text, flags=re.DOTALL)
    return text


def looks_corrupted(text: str) -> bool:
    """Signatures of a mouse-selected (rendered) copy where math is destroyed."""
    if re.search(r"={5,}", text):           # collapsed fraction bars
        return True
    if re.search(r"[—―]{2,}|-{4,}", text):  # em-dash / dash fraction bars
        return True
    if "�" in text:                    # mojibake replacement char
        return True
    return False


def text_has_math(text: str) -> bool:
    return bool(re.search(r"\$.+?\$|\\\(|\\\[|\$\$", text))


# --------------------------------------------------------------------------- #
#  Source resolution + conversion
# --------------------------------------------------------------------------- #
_BRACKET_BLOCK = re.compile(r"^[ \t]*\[[ \t]*\n(.*?)\n[ \t]*\][ \t]*$",
                            re.MULTILINE | re.DOTALL)


def has_bracket_math(text: str) -> bool:
    """Bare '[ ... ]'-on-their-own-lines display math, with LaTeX-ish content.
    Covers ChatGPT's Copy-button output (clean) AND the mouse-selected variant
    with '====' bars — repair_corrupted() rebuilds both."""
    for inner in _BRACKET_BLOCK.findall(text):
        if re.search(r"[\\_^=]|[βεθμασγδλ]", inner):
            return True
    return False


def resolve_source(use_rich: bool, cf_html: str, text: str):
    """Return (input_string, pandoc_input_format)."""
    if use_rich:
        return clean_html(extract_fragment(cf_html)), "html"
    if has_bracket_math(text):             # bare-bracket math → normalize to $$/$ via repair
        text = repair_corrupted(text)
    return normalize_math(text), MD_FORMAT


def to_docx(use_rich, cf_html, text, out_path):
    src, fmt = resolve_source(use_rich, cf_html, text)
    pypandoc.convert_text(src, "docx", format=fmt, outputfile=out_path,
                          extra_args=["--standalone"])


def to_preview_html(use_rich, cf_html, text) -> tuple[str, int]:
    src, fmt = resolve_source(use_rich, cf_html, text)
    body = pypandoc.convert_text(src, "html5", format=fmt,
                                 extra_args=["--standalone", "--mathml"])
    eqs = body.count("<math")
    css = (
        "<style>body{font-family:Segoe UI,Arial,sans-serif;max-width:820px;"
        "margin:24px auto;padding:0 20px;line-height:1.5;color:#1a1a1a}"
        "math{font-size:1.1em}table{border-collapse:collapse}"
        "td,th{border:1px solid #bbb;padding:4px 10px}"
        ".m2w-banner{background:#eef6ff;border:1px solid #b6d4fe;border-radius:8px;"
        "padding:10px 14px;margin-bottom:18px;font-size:14px}</style>"
    )
    note = ("⚠ <b>No equations detected.</b> If this message had math, your copy "
            "probably grabbed the rendered text. Use the chat's <b>Copy button</b> "
            "and paste again." if eqs == 0 else
            f"✓ <b>{eqs} equation(s)</b> rendered below. This is exactly what the "
            "Word file will contain.")
    banner = f'<div class="m2w-banner">{note}</div>'
    return body.replace("<body>", "<body>" + css + banner, 1) if "<body>" in body \
        else css + banner + body, eqs


# --------------------------------------------------------------------------- #
#  GUI
# --------------------------------------------------------------------------- #
class App(_BaseTk):
    def __init__(self):
        super().__init__()
        self.title("Math2Word — chat message ➜ Word with equations")
        self.geometry("880x640")
        self.minsize(620, 460)
        self.captured_html = ""

        bar = ttk.Frame(self, padding=6)
        bar.pack(fill="x")
        ttk.Button(bar, text="📋 Paste from clipboard", command=self.paste).pack(side="left")
        ttk.Button(bar, text="👁 Preview", command=self.preview).pack(side="left", padx=(6, 0))
        ttk.Button(bar, text="✂ Snip equation", command=self.snip).pack(side="left", padx=(6, 0))
        ttk.Button(bar, text="📄 Convert to Word…", command=self.convert).pack(side="left", padx=(6, 0))
        ttk.Button(bar, text="🧹 Clear", command=self.clear).pack(side="left", padx=(6, 0))
        ttk.Button(bar, text="❓ Guide", command=self.open_guide).pack(side="left", padx=(6, 0))
        self.open_after = tk.BooleanVar(value=True)
        ttk.Checkbutton(bar, text="Open when done", variable=self.open_after).pack(side="left", padx=12)

        mode = ttk.Frame(self, padding=(6, 0))
        mode.pack(fill="x")
        ttk.Label(mode, text="Source:").pack(side="left")
        self.mode = tk.StringVar(value="auto")
        for val, lbl in [("auto", "Auto"), ("rich", "Rich math (clipboard)"),
                         ("plain", "Plain text (box)")]:
            ttk.Radiobutton(mode, text=lbl, value=val, variable=self.mode).pack(side="left", padx=4)
        self.badge = tk.StringVar(value="")
        ttk.Label(mode, textvariable=self.badge, foreground="#1a7f37").pack(side="left", padx=12)

        body = ttk.Frame(self, padding=(6, 4, 6, 0))
        body.pack(fill="both", expand=True)
        self.text = tk.Text(body, wrap="word", font=("Consolas", 11), undo=True)
        sb = ttk.Scrollbar(body, command=self.text.yview)
        self.text.configure(yscrollcommand=sb.set)
        self.text.pack(side="left", fill="both", expand=True)
        sb.pack(side="right", fill="y")

        self.status = tk.StringVar(
            value="Tip: copy with the chat's Copy button (not mouse-select), click 📋 Paste, "
                  "then 👁 Preview to check the math before exporting.")
        ttk.Label(self, textvariable=self.status, padding=6, anchor="w",
                  wraplength=860, justify="left").pack(fill="x")
        self.bind("<Control-Return>", lambda e: self.convert())
        self.bind("<Control-p>", lambda e: self.preview())

        if _HAS_DND:
            self.drop_target_register(DND_FILES)
            self.dnd_bind("<<Drop>>", self.on_drop)
            self.status.set("Tip: copy with the chat's Copy button, click 📋 Paste — or "
                            "drag an equation image / text file onto this window.")

    # -- helpers ----------------------------------------------------------- #
    def _use_rich(self):
        m = self.mode.get()
        return (m == "rich") or (m == "auto" and html_has_math(self.captured_html))

    def _guard(self):
        """Validate there is something convertible; return True if OK."""
        if self.mode.get() == "rich" and not html_has_math(self.captured_html):
            messagebox.showwarning("Math2Word",
                "No rich math on the clipboard. Click 📋 Paste right after using the "
                "chat's Copy button, or switch Source to “Plain text”.")
            return False
        if not self._use_rich():
            txt = self.text.get("1.0", "end").strip()
            if not txt:
                messagebox.showwarning("Math2Word", "Nothing to convert — paste a message first.")
                return False
            # Bare-bracket math IS rebuilt automatically (resolve_source).
            # Only warn for the unrecoverable kind (no [ ] blocks, no real math).
            if looks_corrupted(txt) and not has_bracket_math(txt) and not text_has_math(txt):
                if not messagebox.askyesno("Math2Word — math looks broken",
                        "This text looks like a mouse-selected copy whose equations have "
                        "collapsed into bars/brackets, and I can't recover the structure.\n\n"
                        "Re-copy using the chat message's Copy button, or use ✂ Snip.\n\n"
                        "Convert anyway (text only, no math)?"):
                    return False
        return True

    # -- actions ----------------------------------------------------------- #
    def paste(self):
        self.captured_html = get_clipboard_html()
        try:
            plain = self.clipboard_get()
        except tk.TclError:
            plain = ""
        self.text.delete("1.0", "end")
        self.text.insert("1.0", plain)
        if html_has_math(self.captured_html):
            self.badge.set("✓ Rich math detected")
            self.status.set("Rich math captured. Click 👁 Preview to verify, then Convert.")
        elif has_bracket_math(plain):
            self.badge.set("✓ Math detected — will convert to equations")
            self.status.set("Bracketed LaTeX found (Copy-button or mouse-selected). I'll turn "
                            "it into equations on convert. Click 👁 Preview to verify.")
        elif looks_corrupted(plain) and not text_has_math(plain):
            self.badge.set("⚠ Looks like a rendered copy — math may be lost")
            self.status.set("This copy has no real equations. Re-copy with the chat's "
                            "Copy button (not mouse-select), or use ✂ Snip.")
        else:
            self.badge.set("")
            self.status.set("Text captured. Click 👁 Preview to check before exporting.")

    def preview(self):
        if not self._guard():
            return
        try:
            html, eqs = to_preview_html(self._use_rich(), self.captured_html,
                                        self.text.get("1.0", "end").strip())
        except Exception as exc:
            messagebox.showerror("Math2Word", f"Preview failed:\n\n{exc}")
            return
        fd, tmp = tempfile.mkstemp(suffix=".html", prefix="m2w_preview_")
        os.close(fd)
        Path(tmp).write_text(html, encoding="utf-8")
        webbrowser.open(Path(tmp).as_uri())
        self.status.set(f"Preview opened in your browser — {eqs} equation(s) detected.")

    # -- snip → OCR → LaTeX ------------------------------------------------ #
    def snip(self):
        """Drag a box over any equation on screen; OCR it to LaTeX."""
        self.withdraw()
        self.after(180, self._open_overlay)

    def _open_overlay(self):
        ov = tk.Toplevel(self)
        ov.attributes("-fullscreen", True)
        ov.attributes("-alpha", 0.25)
        ov.attributes("-topmost", True)
        ov.configure(bg="#202830", cursor="crosshair")
        cv = tk.Canvas(ov, bg="#202830", highlightthickness=0)
        cv.pack(fill="both", expand=True)
        tk.Label(ov, text="Drag a box around the equation  ·  Esc to cancel",
                 bg="#202830", fg="white", font=("Segoe UI", 12)).place(x=20, y=14)
        state = {"x": 0, "y": 0, "rect": None}

        def on_press(e):
            state["x"], state["y"] = e.x, e.y
            state["rect"] = cv.create_rectangle(e.x, e.y, e.x, e.y,
                                                outline="#4aa3ff", width=2)

        def on_drag(e):
            if state["rect"]:
                cv.coords(state["rect"], state["x"], state["y"], e.x, e.y)

        def on_release(e):
            box = (min(state["x"], e.x), min(state["y"], e.y),
                   max(state["x"], e.x), max(state["y"], e.y))
            ov.destroy()
            self._grab_and_ocr(box)

        def cancel(_=None):
            ov.destroy()
            self.deiconify()
            self.status.set("Snip cancelled.")

        cv.bind("<ButtonPress-1>", on_press)
        cv.bind("<B1-Motion>", on_drag)
        cv.bind("<ButtonRelease-1>", on_release)
        ov.bind("<Escape>", cancel)

    def _grab_and_ocr(self, box):
        x0, y0, x1, y1 = box
        if x1 - x0 < 8 or y1 - y0 < 8:
            self.deiconify()
            self.status.set("Snip too small — try again.")
            return
        # Grab full screen (physical px) and scale logical tk coords onto it,
        # so the crop is correct even under Windows display scaling (125/150%).
        self.update_idletasks()
        full = ImageGrab.grab()
        sx = full.width / self.winfo_screenwidth()
        sy = full.height / self.winfo_screenheight()
        crop = full.crop((int(x0 * sx), int(y0 * sy), int(x1 * sx), int(y1 * sy)))

        self.deiconify()
        self.status.set("Reading equation… (first snip loads the OCR model, ~a few seconds)")
        self.update_idletasks()

        def worker():
            try:
                latex = get_ocr_model()(crop.convert("RGB")).strip()
            except Exception as exc:
                self.after(0, lambda: self._ocr_done(None, str(exc)))
                return
            self.after(0, lambda: self._ocr_done(latex, None))

        threading.Thread(target=worker, daemon=True).start()

    def _ocr_done(self, latex, err):
        if err:
            messagebox.showerror("Math2Word", f"OCR failed:\n\n{err}")
            self.status.set("OCR failed.")
            return
        if not latex:
            self.status.set("No equation recognised in that area.")
            return
        snippet = f"\n$$\n{latex}\n$$\n"
        self.text.insert("end", snippet)
        self.text.see("end")
        self.status.set("Equation added as $$…$$ — check it (edit if needed), "
                        "then 👁 Preview or 📄 Convert.")

    # -- drag & drop ------------------------------------------------------- #
    def on_drop(self, event):
        paths = self._parse_drop(event.data)
        if not paths:
            return
        images = [p for p in paths if Path(p).suffix.lower() in _IMAGE_EXTS]
        texts = [p for p in paths if Path(p).suffix.lower() in _TEXT_EXTS]
        for p in texts:
            try:
                self.text.insert("end", "\n" + Path(p).read_text(encoding="utf-8", errors="replace"))
            except Exception as exc:
                self.status.set(f"Could not read {Path(p).name}: {exc}")
        if images:
            self.status.set(f"Reading {len(images)} dropped image(s)… "
                            "(first one loads the OCR model)")
            self.update_idletasks()
            threading.Thread(target=self._ocr_images, args=(images,), daemon=True).start()
        elif texts:
            self.status.set("Text file loaded. Click 👁 Preview, then 📄 Convert.")

    @staticmethod
    def _parse_drop(data: str):
        # tkdnd returns space-separated paths; paths with spaces are wrapped in {}
        return [a or b for a, b in re.findall(r"\{([^}]*)\}|(\S+)", data)]

    def _ocr_images(self, images):
        results = []
        for p in images:
            try:
                latex = get_ocr_model()(Image.open(p).convert("RGB")).strip()
                if latex:
                    results.append(latex)
            except Exception as exc:
                self.after(0, lambda e=exc: self.status.set(f"OCR failed: {e}"))
        def finish():
            for latex in results:
                self.text.insert("end", f"\n$$\n{latex}\n$$\n")
            self.text.see("end")
            self.status.set(f"Added {len(results)} equation(s) from image(s) — "
                            "check, then 👁 Preview / 📄 Convert.")
        self.after(0, finish)

    def open_guide(self):
        here = Path(_APP_DIR)
        guide = here / "GUIDE.html"
        target = guide if guide.exists() else (here / "README.md")
        if target.exists():
            webbrowser.open(target.as_uri())
        else:
            messagebox.showinfo("Math2Word", "Guide file not found next to the app.")

    def clear(self):
        self.captured_html = ""
        self.badge.set("")
        self.text.delete("1.0", "end")
        self.status.set("Cleared.")

    def convert(self):
        if not self._guard():
            return
        out_path = filedialog.asksaveasfilename(
            title="Save Word file", defaultextension=".docx",
            initialdir=str(DEFAULT_DIR if DEFAULT_DIR.exists() else Path.home()),
            initialfile=f"chat-math-{datetime.datetime.now():%Y-%m-%d_%H%M}.docx",
            filetypes=[("Word document", "*.docx")],
        )
        if not out_path:
            return
        try:
            to_docx(self._use_rich(), self.captured_html,
                    self.text.get("1.0", "end").strip(), out_path)
        except Exception as exc:
            messagebox.showerror("Math2Word", f"Conversion failed:\n\n{exc}")
            self.status.set("Conversion failed.")
            return
        how = "rich equations" if self._use_rich() else "markdown text"
        self.status.set(f"Saved ({how}): {out_path}")
        if self.open_after.get():
            os.startfile(out_path)


if __name__ == "__main__":
    App().mainloop()
