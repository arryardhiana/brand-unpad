#!/usr/bin/env python3
"""Render a .pptx to PNG images so the slides can be checked visually.

Usage:
    python3 render_preview.py deck.pptx out_dir/

Tries, in order:
  1. LibreOffice (`soffice`/`libreoffice`) -> PDF -> PNG (needs `pdftoppm`,
     otherwise leaves the PDF for you to read).
  2. Keynote on macOS (exports one PNG per slide).
Prints the produced files, or explains why no renderer was found.
Fonts: LibreOffice substitutes fonts that are not installed, so text may
look slightly wider/narrower than in PowerPoint. Install Noto Sans (Google
Fonts) for the closest result.
"""
import glob
import os
import shutil
import subprocess
import sys


def via_soffice(pptx, out):
    exe = shutil.which("soffice") or shutil.which("libreoffice")
    mac = "/Applications/LibreOffice.app/Contents/MacOS/soffice"
    if not exe and os.path.exists(mac):
        exe = mac
    if not exe:
        return None
    subprocess.run([exe, "--headless", "--convert-to", "pdf", "--outdir", out, pptx],
                   check=True, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, timeout=300)
    pdf = os.path.join(out, os.path.splitext(os.path.basename(pptx))[0] + ".pdf")
    if shutil.which("pdftoppm"):
        subprocess.run(["pdftoppm", "-png", "-r", "60", pdf, os.path.join(out, "slide")], check=True)
        return sorted(glob.glob(os.path.join(out, "slide*.png")))
    return [pdf]


def via_keynote(pptx, out):
    if sys.platform != "darwin" or not os.path.exists("/Applications/Keynote.app"):
        return None
    script = '''
    tell application "Keynote"
        activate
        delay 2
        open POSIX file "%s"
        delay 3
        export front document to POSIX file "%s" as slide images with properties {image format:PNG, skipped slides:false}
        close front document saving no
    end tell
    ''' % (os.path.abspath(pptx), os.path.abspath(out))
    # Keynote sometimes drops the first Apple Event while it is still
    # launching ("Connection is invalid"), so try twice.
    for attempt in range(2):
        r = subprocess.run(["osascript", "-e", script], timeout=300, capture_output=True, text=True)
        if r.returncode == 0:
            break
    else:
        raise RuntimeError(r.stderr.strip())
    files = []
    for root, _, names in os.walk(out):
        files += [os.path.join(root, n) for n in names if n.lower().endswith(".png")]
    return sorted(files)


def main():
    if len(sys.argv) != 3:
        sys.exit(__doc__)
    pptx, out = sys.argv[1], sys.argv[2]
    os.makedirs(out, exist_ok=True)
    for fn in (via_soffice, via_keynote):
        try:
            files = fn(pptx, out)
        except Exception as e:  # try the next renderer
            print("%s failed: %s" % (fn.__name__, e), file=sys.stderr)
            files = None
        if files:
            print("\n".join(files))
            return
    sys.exit("No renderer found. Install LibreOffice (https://www.libreoffice.org) "
             "or open the .pptx in PowerPoint/Keynote to check it by eye.")


if __name__ == "__main__":
    main()
