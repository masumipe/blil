"""BLIL budget pack pipeline.

Single entry point: ``python pipeline.py <command>`` (see pipeline.py).
Modules:
  config      - paths and stale-wording guard
  drivers     - canonical driver defaults, load/save and overrides
  model       - articulated five-year model (baseline + priced variant)
  analytics   - integrity checks, conflicts, loopholes, leverage, scenarios
  facts       - single computed table and narrative layer
  docxbuild   - action-plan renderer
  pptxbuild   - Board deck renderer
  xlsxbuild   - both workbook renderers
  analysisdoc - budget-versus-economy analysis note
  readmedoc   - developer README with debugging log and instructions
  verifier    - cross-file consistency checks
  deckops     - deck dump, section map and defect scan
  pptxlib     - shared python-pptx helpers
"""


def write_lines(lines, out=None):
    """Join ``lines`` with newlines; write to ``out`` or return for printing.

    Single place where the "dump report to stdout or file" pattern lives,
    shared by the dump commands.
    """
    if out:
        with open(out, "w", encoding="utf-8") as fh:
            fh.write("\n".join(lines) + "\n")
    return lines
