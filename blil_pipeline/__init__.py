"""BLIL budget deck pipeline.

Single entry point: ``python pipeline.py <command>`` (see pipeline.py).
Modules:
  config     - paths, section map, canonical headers
  pptxlib    - shared python-pptx helpers (backup, text ops, page boxes)
  deckops    - dump / section map / defect scan / content fixes
  wbops      - consolidated workbook dump
"""