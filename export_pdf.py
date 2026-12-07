"""Export decks to PDF with PowerPoint (COM), read-only, leaving PowerPoint open if it was already running.

Usage: py -3 export_pdf.py <deck.pptx> [<deck.pptx> ...]   (writes <deck>.pdf beside each deck)
"""
from __future__ import annotations

import sys
from pathlib import Path

import pythoncom
import win32com.client

PP_SAVE_AS_PDF = 32


def export(decks: list[Path]) -> list[Path]:
    pythoncom.CoInitialize()
    try:
        win32com.client.GetActiveObject("PowerPoint.Application")
        was_running = True
    except pythoncom.com_error:
        was_running = False
    app = win32com.client.Dispatch("PowerPoint.Application")
    out = []
    try:
        for deck in decks:
            pdf = deck.with_suffix(".pdf")
            presentation = app.Presentations.Open(str(deck), True, False, False)   # read-only, titled, no window
            try:
                presentation.SaveAs(str(pdf), PP_SAVE_AS_PDF)
            finally:
                presentation.Close()
            out.append(pdf)
            print(f"exported {pdf}")
    finally:
        if not was_running and app.Presentations.Count == 0:
            app.Quit()
    return out


if __name__ == "__main__":
    export([Path(a).resolve() for a in sys.argv[1:]])
