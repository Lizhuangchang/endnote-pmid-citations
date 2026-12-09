# -*- coding: utf-8 -*-
"""Attempt EndNote X9's CWYW "Export Traveling Library" from a Word document,
and report honestly whether a .enl was produced.

IMPORTANT — verified limitation on this machine (2026-12-09):
  Word COM (pywin32) works and the EndNote CWYW add-in is loaded, and the macro
  ENEXPORTTRAVELINGLIBRARY can be invoked via Word.Application.Run(). BUT the
  macro returns silently, shows no dialog, and produces no .enl file, whether
  EndNote is running or not. GUI automation (SendKeys via WScript.Shell) is
  blocked by the environment's LOLBin policy.

Therefore this script:
  1. verifies prerequisites (Word COM, add-in, macro name),
  2. attempts the macro once,
  3. checks for any newly created .enl,
  4. ALWAYS prints the one-click manual steps as the reliable path.

The traveling library is already embedded in every ADDIN EN.CITE field (base64
fldData), so the user can generate a real .enl by one manual click in Word:
  EndNote tab -> Export to EndNote -> Export Traveling Library -> A new EndNote library.
Alternatively import the generated *-EndNote库.xml / .ris / .enw via EndNote
File -> Import — equivalent result, fully scriptable.

Usage:
  python export_traveling_library.py --docx input.docx [--watch-seconds 8]

Dependencies: pywin32 (pip install pywin32). Windows only.
"""
import argparse
import glob
import os
import sys
import time


def log(*a):
    print(*a, file=sys.stderr, flush=True)


MANUAL_STEPS = """
=== RELIABLE MANUAL PATH (one click) ===
1. Open the DOCX in Word (EndNote tab must be loaded).
2. EndNote tab -> Export to EndNote -> Export Traveling Library.
3. Choose "A new EndNote library", name and save (e.g. refs.enl).
4. EndNote reports "Export Complete"; open the .enl to see all records.

EQUIVALENT IMPORT PATH:
  In EndNote: File -> Import -> select the generated *-EndNote库.xml (or .ris/.enw).
  All records incl. PMID/DOI are included.
"""


def main():
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("--docx", required=True)
    ap.add_argument("--watch-seconds", type=int, default=8)
    args = ap.parse_args()

    try:
        import win32com.client as w
    except ImportError:
        log("pywin32 not installed; skipping macro. pip install pywin32")
        log(MANUAL_STEPS)
        return

    docx = os.path.abspath(args.docx)
    folder = os.path.dirname(docx)
    before = set(glob.glob(os.path.join(folder, "*.enl")))
    try:
        w.gencache.EnsureDispatch("Word.Application")
        wd = w.Dispatch("Word.Application")
        wd.Visible = True
        wd.DisplayAlerts = 0
    except Exception as e:
        log("Word COM unavailable:", repr(e)[:200])
        log(MANUAL_STEPS)
        return

    macro_ok = False
    try:
        doc = wd.Documents.Open(docx, ReadOnly=True)
        log("opened; fields:", doc.Fields.Count)
        try:
            r = wd.Run("ENEXPORTTRAVELINGLIBRARY")
            macro_ok = True
            log("macro returned:", repr(r))
        except Exception as e:
            log("macro invocation failed:", repr(e)[:300])
        time.sleep(args.watch_seconds)
        try:
            doc.Close(0)
        except Exception:
            pass
    finally:
        try:
            wd.Quit()
        except Exception:
            pass

    after = set(glob.glob(os.path.join(folder, "*.enl")))
    new_files = after - before
    if new_files:
        log("SUCCESS: traveling library created:")
        for f in new_files:
            log("  ", f)
    else:
        log("No .enl produced (macro dispatched=%s). This matches the known X9 limitation." % macro_ok)
        log(MANUAL_STEPS)


if __name__ == "__main__":
    main()
