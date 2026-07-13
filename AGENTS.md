# AGENTS.md

## Cursor Cloud specific instructions

This repository generates an **editable** PowerPoint deck from a Chinese outline.

- Deliverable: `Agent架构从洞察到工程化落地.pptx` (16:9, 11 slides). It is authored
  entirely with native PowerPoint shapes / text boxes / connectors — **no image
  bitmaps** — so it stays editable in PowerPoint / WPS. Keep it that way (avoid
  pasting rendered images as slide content).
- Generator: `build_ppt.py`. Regenerate with `python3 build_ppt.py`; it overwrites
  the `.pptx` in place. See `README.md` for details.
- Only runtime dependency is `python-pptx` (installed by the update script).
- Previewing/verifying layout is done with LibreOffice, which is **not** installed by
  the update script (it is a heavy system dependency). If you need to render the deck
  to images for visual review, install it in-session:
  `sudo apt-get install -y libreoffice-impress poppler-utils`, then
  `soffice --headless --convert-to pdf <file>.pptx` and `pdftoppm -r 120 -png <file>.pdf slide`.
  LibreOffice substitutes the Windows font `微软雅黑` with a bundled CJK font when
  rendering on Linux — the shipped `.pptx` still references `微软雅黑` for Windows users.
- There is no server/app to run and no automated test suite; "running" the project
  means executing the generator and confirming the `.pptx` opens with editable shapes.
