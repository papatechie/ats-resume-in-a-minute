#!/usr/bin/env python3
"""Make a PDF preview of a .docx so you can check its page count and layout.

The PDF is only for checking. Send the .docx itself.

Which app makes the PDF:
  - Windows: Microsoft Word (if installed)
  - macOS:   Apple Pages (free, usually pre-installed)
  - Any OS:  LibreOffice (free) - used on Linux, or when the app above is missing

The app works on a copy and closes it without saving, so your .docx is never changed.

Usage:
    python render_pdf_preview.py <file.docx> [out_dir]      (out_dir defaults to "preview")
"""
import os
import platform
import shutil
import subprocess
import sys
import time
from pathlib import Path


def _with_word_windows(docx: Path, pdf: Path) -> bool:
    """Ask Microsoft Word (Windows) to save the copy as PDF, via PowerShell."""
    d, p = str(docx).replace("'", "''"), str(pdf).replace("'", "''")
    script = (
        "$w = New-Object -ComObject Word.Application; $w.Visible = $false; "
        f"$d = $w.Documents.Open('{d}', $false, $true); "
        f"$d.SaveAs([ref]'{p}', [ref]17); "  # 17 = PDF
        "$d.Close([ref]0); $w.Quit()"
    )
    try:
        subprocess.run(["powershell", "-NoProfile", "-Command", script],
                       check=False, timeout=120, capture_output=True)
    except (OSError, subprocess.TimeoutExpired):
        return False
    return pdf.exists() and pdf.stat().st_size > 0


def _with_pages_macos(docx: Path, pdf: Path) -> bool:
    """Ask Apple Pages (macOS) to export the copy as PDF."""
    script = f'''
tell application "Pages"
  set d to open POSIX file "{docx}"
  delay 3
  export d to POSIX file "{pdf}" as PDF
  close d saving no
end tell'''
    try:
        subprocess.run(["osascript", "-e", script], check=False, timeout=120, capture_output=True)
    except (OSError, subprocess.TimeoutExpired):
        return False
    return pdf.exists() and pdf.stat().st_size > 0


def _find_libreoffice():
    for name in ("soffice", "libreoffice"):
        found = shutil.which(name)
        if found:
            return found
    for path in ("/Applications/LibreOffice.app/Contents/MacOS/soffice",
                 r"C:\Program Files\LibreOffice\program\soffice.exe",
                 r"C:\Program Files (x86)\LibreOffice\program\soffice.exe"):
        if os.path.exists(path):
            return path
    return None


def _with_libreoffice(docx: Path, pdf: Path) -> bool:
    soffice = _find_libreoffice()
    if not soffice:
        return False
    try:
        subprocess.run([soffice, "--headless", "--convert-to", "pdf", "--outdir", str(pdf.parent), str(docx)],
                       check=False, timeout=120, capture_output=True)
    except (OSError, subprocess.TimeoutExpired):
        return False
    return pdf.exists() and pdf.stat().st_size > 0


def _page_count(pdf: Path):
    try:
        import logging
        from pypdf import PdfReader
    except ImportError:
        return None
    logging.getLogger("pypdf").setLevel(logging.ERROR)  # hide harmless warnings
    try:
        return len(PdfReader(str(pdf)).pages)
    except Exception:
        return None


def main():
    if len(sys.argv) not in (2, 3):
        sys.exit(__doc__)
    src = Path(sys.argv[1]).resolve()
    if not src.exists():
        sys.exit(f"File not found: {src}")
    out = Path(sys.argv[2] if len(sys.argv) == 3 else "preview").resolve()
    out.mkdir(parents=True, exist_ok=True)
    copy = out / src.name
    if copy != src:
        shutil.copyfile(src, copy)
    pdf = out / (src.stem + ".pdf")
    if pdf.exists():
        pdf.unlink()

    system = platform.system()
    attempts = []
    if system == "Windows":
        attempts.append(("Microsoft Word", _with_word_windows))
    elif system == "Darwin":
        attempts.append(("Apple Pages", _with_pages_macos))
    attempts.append(("LibreOffice", _with_libreoffice))

    for app, fn in attempts:
        if fn(copy, pdf):
            pages = _page_count(pdf)
            note = f", {pages} page(s)" if pages else ""
            print(f"Made {pdf} with {app}{note}")
            return
        time.sleep(1)

    tried = " and ".join(a for a, _ in attempts)
    sys.exit(f"Could not make a PDF (tried {tried}). Install LibreOffice (free): "
             "https://www.libreoffice.org/download/download-libreoffice/ - "
             "or open the .docx yourself and use File > Save As / Export > PDF.")


if __name__ == "__main__":
    main()
