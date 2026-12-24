"""PDF → Word in its own process (R-formulas): `python word_job.py SRC OUT BUDGET_S`.

Run as a child process so that a conversion over the time limit can be killed: a thread
cannot be stopped, and a stuck pdf2docx thread would slow every later request in the
container. Prints one JSON line with the stats; exit code 3 = encrypted PDF.
"""
import json
import sys
import time
from pathlib import Path


def pdf_to_word(src: Path, out: Path, budget_s: float = 180) -> dict:
    import pymupdf
    import formulas

    started = time.monotonic()
    with pymupdf.open(src) as d:
        if d.needs_pass:
            raise PermissionError("encrypted")
        # Math formulas (R-formulas): rebuilt as Word equations, or pictures as a fallback.
        # At most a quarter of the time limit: pages after that convert the plain way.
        try:
            plan = formulas.analyze(d, deadline=started + 0.25 * budget_s)
        except Exception:  # noqa: BLE001 - formulas must never break a conversion
            plan = None
    if plan is not None and not plan.all:
        plan = None
    try:
        run_pdf2docx(src, out, plan)
        return formulas.finish_docx(out, plan) if plan else {}
    except Exception:
        # convert again the old way, unless that would no longer fit in the time limit
        if plan is None or time.monotonic() - started > 0.45 * budget_s:
            raise
        run_pdf2docx(src, out, None)  # same conversion as before formulas existed
        return {"fallback": 1}


def run_pdf2docx(src: Path, out: Path, plan) -> None:
    import formulas
    import speedups
    from pdf2docx import Converter

    speedups.install()

    cv = Converter(str(src))
    try:
        with formulas.active(plan):
            # Office PDFs are single-column. pdf2docx's column detection mistakes the
            # two-column letterhead (company / national motto) for a multi-column
            # layout and emits multi-column section breaks, which makes Word reflow
            # text across pages. A huge minimum section height disables it.
            cv.convert(str(out), min_section_height=10000)
    finally:
        cv.close()


if __name__ == "__main__":
    import logging
    logging.disable(logging.CRITICAL)  # pdf2docx logs every page; keep the container log quiet
    try:
        stats = pdf_to_word(Path(sys.argv[1]), Path(sys.argv[2]), float(sys.argv[3]))
    except PermissionError:
        sys.exit(3)
    print(json.dumps(stats))
