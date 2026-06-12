# Math2Word

Turn any math-heavy message from **ChatGPT, Claude, or Gemini** into a **Word
document with real, editable equations** — not pictures.

---

## Install

**Requirements:** Windows, Python 3.9+ (with Tkinter, which is included in the
standard [python.org](https://www.python.org/downloads/) installer).

**Option A — run from source:**

```bash
git clone https://github.com/Mahmoud-Elseidy/Math2Word.git
cd Math2Word
pip install -r requirements.txt
python math2word.pyw
```

**Option B — build a standalone `.exe`** (runs with no Python installed):

```powershell
git clone https://github.com/Mahmoud-Elseidy/Math2Word.git
cd Math2Word
pip install -r requirements.txt pyinstaller
powershell -ExecutionPolicy Bypass -File build_exe.ps1
```

The app is built to `dist\Math2Word\Math2Word.exe`. It's large (~1.2 GB) because
it bundles PyTorch and the local OCR model. To share it, zip the whole
`dist\Math2Word` folder.

> The first run downloads nothing extra — Pandoc and the OCR weights are
> installed with the packages above (and bundled into the `.exe`).

---

## Quick start (the 10-second version)

1. **Double-click `Math2Word`** (the desktop shortcut → the `.exe`, or `math2word.pyw`).
2. In the chat, click the message's **Copy button** (the little clipboard icon).
3. In Math2Word, click **Paste from clipboard**.
4. Click **Preview** — your browser opens and shows the equations rendered.
   If they look right, continue. If not, see *Troubleshooting* below.
5. Click **Convert to Word…**, choose where to save — done. The file opens
   automatically.

That's the whole workflow: **Copy → Paste → Preview → Convert.**

---

## The buttons

| Button | What it does |
|---|---|
| **Paste from clipboard** | Grabs the copied message, including the hidden *rich* math (MathML) that the plain text loses. **Use this, not Ctrl+V.** |
| **Preview** | Opens the result in your browser with equations fully rendered, *before* you save. A banner tells you how many equations were found. |
| **Snip equation** | Drag a box around any equation on screen; it's read by OCR into LaTeX. Use this when a copy has no usable math, or for equations in images/PDFs. |
| *(drag & drop)* | Drag an **equation image** (`.png/.jpg/…`) onto the window to OCR it, or a **text file** (`.txt/.md`) to load it. |
| **Convert to Word…** | Saves the `.docx` with native Word equations. |
| **Clear** | Empties the box. |
| **Guide** | Opens this guide. |

`Source` radio: leave it on **Auto** — the app picks the best path. *Rich math*
forces the clipboard's MathML; *Plain text* forces whatever is in the box.

---

## Three ways to get math in (most to least reliable)

### 1. Copy button → Paste  *(best)*
Use the chat message's **Copy button**. This puts clean LaTeX/MathML on the
clipboard and converts perfectly. Works for ChatGPT, Claude, and Gemini.

### 2. Mouse-selected copy → Paste  *(auto-repaired)*
If you select the message text with the mouse and copy, the equations arrive
*broken* — fractions become `=====` bars, minus signs become `-----`, etc.
Math2Word **detects this and rebuilds the equations automatically.** You'll see
the badge **"Rendered copy — math will be auto-repaired"**. Preview to confirm.

### 3. Snip  *(universal fallback)*
When there's no usable text at all — an equation inside an image, a PDF, a
screenshot, or a copy that can't be repaired — click **Snip**, drag a box
around **one equation**, and it's read into the editor as `$$…$$`. Edit if
needed, then Preview/Convert. The OCR model loads on your first snip (a few
seconds, once per session).

> **Snip tip:** one equation per box. For several equations, snip them one at a
> time — each result is appended to the editor.

---

## What converts

- Equations — inline (`$…$`) and display (`$$…$$`), as **native Word equations**
- Headings, **bold**, *italic*, bullet/numbered lists
- Tables (Markdown pipe tables)

---

## Troubleshooting

**Preview says "0 equations" but the message had math.**
Your copy lost the math. Re-copy using the chat's **Copy button** (not
mouse-select), Paste again, and Preview. If it still fails, use **Snip**.

**An equation came out wrong after Snip.**
OCR isn't perfect. The result sits in the editor as `$$…$$` — just fix the
LaTeX by hand, then Preview again. (It's most accurate on crisp, zoomed-in
equations; zoom the chat in before snipping if an equation is tiny.)

**The Word equations show as code like `\frac{a}{b}` instead of a fraction.**
That means the math wasn't recognized as math. Re-copy with the Copy button, or
wrap inline math yourself as `$ … $` and display math as `$$ … $$` in the box,
then Convert with Source = *Plain text*.

**Snip box grabbed the wrong area (display scaling).**
The app already compensates for Windows scaling (125/150 %). If it's still off,
try snipping a slightly larger area around the equation.

---

## Two ways to run it

- **The app (`.exe`)** — no Python needed. Double-click the desktop shortcut
  (or `dist\Math2Word\Math2Word.exe`). Everything is bundled: Pandoc, the OCR
  model, drag-drop. This is the easy way to share or move it.
- **From source** — run `math2word.pyw` with Python (needs the packages in
  `requirements.txt`). Smaller footprint; good for tweaking the code.

## If you ever need to reinstall the engine (source mode)

From the project folder, run:

```
pip install -r requirements.txt
```

This installs everything: Pandoc (bundled), the HTML cleaner, drag-drop, the OCR
model, and imaging support.

---

*Files: `math2word.pyw` (the app), `repair.py` (broken-copy rebuilder),
`requirements.txt` (dependencies), `GUIDE.html` (this guide, rendered).*
