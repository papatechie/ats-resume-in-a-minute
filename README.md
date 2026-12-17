# ats-resume-in-a-minute

**Write your details once. Rebuild a tailored, ATS-friendly Word resume and cover letter in a minute.**

Many application systems read Word files more reliably than PDFs. This tool writes real `.docx` files: one column, real bullets, no tables or text boxes, and your contact details in the body (not a header), so tracking systems can read every line.

<p align="center">
  <img src="assets/example_cv.png" alt="Example CV" width="48%">
  <img src="assets/example_cover_letter.png" alt="Example cover letter" width="48%">
</p>

*The example person, Alex Morgan, is fictional.*

Works on **Windows, macOS and Linux**.

---

## What you need

| Tool | Needed? | Why | Get it (free unless noted) |
|---|---|---|---|
| **Python 3.9 or newer** | Yes | Runs the builder | [python.org/downloads](https://www.python.org/downloads/) |
| **A text editor** | Yes | To fill in your JSON file | Any works: Notepad (Windows), TextEdit in plain-text mode (Mac), or [Visual Studio Code](https://code.visualstudio.com/download) |
| **An app that opens .docx** | Yes | To view your finished CV | [Microsoft Word](https://www.microsoft.com/microsoft-365/word) (paid), [Apple Pages](https://www.apple.com/pages/) (Mac), [LibreOffice](https://www.libreoffice.org/download/download-libreoffice/), or [Google Docs](https://docs.google.com/) |
| **Git** | Optional | To download with `git clone` (you can download a ZIP instead) | [git-scm.com/downloads](https://git-scm.com/downloads) |
| **A PDF preview app** | Optional | To check page count before you apply | Word on Windows, Pages on Mac, or [LibreOffice](https://www.libreoffice.org/download/download-libreoffice/) on any system |

> **Installing Python on Windows:** on the first installer screen, tick **"Add python.exe to PATH"** before clicking *Install Now*.

---

## Step-by-step setup

### 1. Download this project

- **With Git:** `git clone https://github.com/papatechie/ats-resume-in-a-minute.git`
- **Without Git:** on this page click the green **Code** button, then **Download ZIP**, and unzip it.

### 2. Open a terminal in the project folder

- **Windows:** open the unzipped folder in File Explorer, click the address bar, type `cmd` and press Enter.
- **Mac:** open **Terminal** (in Applications › Utilities), type `cd ` (with a space), drag the project folder onto the window, and press Enter.
- **Linux:** open a terminal and `cd` into the folder.

### 3. Install (one time)

**Windows**
```bat
py -m venv .venv
.venv\Scripts\pip install -r requirements.txt
```

**Mac / Linux**
```bash
python3 -m venv .venv
.venv/bin/pip install -r requirements.txt
```

### 4. Build the example

**Windows**
```bat
.venv\Scripts\python build_docx.py examples\cv_example.json my_cv.docx
.venv\Scripts\python build_docx.py examples\cover_letter_example.json my_cover_letter.docx
```

**Mac / Linux**
```bash
.venv/bin/python build_docx.py examples/cv_example.json my_cv.docx
.venv/bin/python build_docx.py examples/cover_letter_example.json my_cover_letter.docx
```

Open `my_cv.docx` in Word, Pages, LibreOffice or Google Docs. If it looks like the picture above, you're set up.

---

## Make your own CV

1. Copy `templates/cv.json` and name it, for example, `my_cv.json`. (For a cover letter, copy `templates/cover_letter.json`.)
2. Open it in your text editor and replace every `[PLACEHOLDER]` with your own content. Keep the quotes, commas and brackets as they are.
3. Build it, the same way as step 4 above:
   `build_docx.py my_cv.json my_cv.docx`

Tips:
- Wrap text in `**double asterisks**` to make it **bold**.
- CV sections can hold `paragraphs`, `labeled` lines (label: text), `bullets`, or `roles`.
- A role can have plain `bullets`, or `assignments` for consulting or agency work, where each client gets its own block split into **Technical Execution** and **Leadership** bullets.
- If the build stops with a "JSON" error, you've usually missed a comma or a quote. Paste the file into [jsonlint.com](https://jsonlint.com/) to find the line.

Files named `my_*.json`, `*.docx` and `*.pdf` are ignored by Git, so your personal CV won't be uploaded if you push changes to your own copy.

---

## Check the page count (optional)

Word files have no fixed pages: page breaks depend on the app that opens them. To see how your CV lays out, make a PDF preview:

**Windows**
```bat
.venv\Scripts\python render_pdf_preview.py my_cv.docx
```

**Mac / Linux**
```bash
.venv/bin/python render_pdf_preview.py my_cv.docx
```

It saves the PDF in a `preview` folder and prints the page count. It uses:

| System | App used | Notes |
|---|---|---|
| Windows | Microsoft Word | Falls back to LibreOffice if Word isn't installed |
| macOS | Apple Pages | Falls back to LibreOffice. Mac may ask once to let Terminal control Pages: click **OK** |
| Linux | LibreOffice | Install with your package manager, e.g. `sudo apt install libreoffice` |

**No preview app?** Open the `.docx` and choose **File › Save As › PDF** (Word), **File › Export To › PDF** (Pages) or **File › Download › PDF** (Google Docs).

The PDF is only for checking. **Send the `.docx`.**

---

## Style

Calibri, dark green (#2D6A4F) headings over a thin green rule, Letter size, narrow margins. Change the colors and sizes at the top of `build_docx.py`.

## Problems?

[Open an issue](https://github.com/papatechie/ats-resume-in-a-minute/issues) with your system (Windows, Mac or Linux) and the error message. Please don't paste your real CV content.

## License

MIT. See [LICENSE](LICENSE).
