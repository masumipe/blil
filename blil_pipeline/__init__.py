"""BLIL budget deck pipeline.

Single entry point: ``python pipeline.py <command>`` (see pipeline.py).
Modules:
  config     - paths, section map, canonical headers
  pptxlib    - shared python-pptx helpers (backup, text ops, page boxes)
  deckops    - dump / section map / defect scan / content fixes
  wbops      - consolidated workbook dump
"""


def write_lines(lines, out=None):
    """Join ``lines`` with newlines; write to ``out`` or return for printing.

    Single place where the "dump report to stdout or file" pattern lives,
    shared by the deck dump, workbook dump and build report.
    """
    if out:
        with open(out, "w", encoding="utf-8") as fh:
            fh.write("\n".join(lines) + "\n")
    return lines