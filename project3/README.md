# Pixel / Signal

A responsive, static exhibit about video game history. Open [index.html](./index.html) in a browser, or serve this folder with any static web server. No JavaScript, remote fonts, or trackers are required.

## Files
hey
- `index.html` — exhibit home and era selector
- `arcade-origins.html` — 1971–1979
- `console-revolution.html` — 1980–1993
- `3d-networked.html` — 1994–2006
- `streaming-esports.html` — 2007–present, with the latest dated IOC milestone in 2025
- `styles.css` — responsive layout, accessible focus styles, reduced-motion support, and CSS-only decorative artwork
- `img/` — timeline images from Wikimedia Commons; each image has a creator and license credit in its caption
- `sources.docx` — editable milestone tables and linked source register
- `build_source_guide.py` — source data and script used to regenerate the DOCX

## Updating content

Each timeline page has superscript footnote links that jump to a source list; each source list links back to the note. In the DOCX, source IDs use the page letter plus the source's order in that page's numbered footnotes. When changing a milestone, update its context, impact, and citation in the HTML and the matching row and source entry in `build_source_guide.py`, then regenerate the Word guide. The final era records the IOC's 2024 announcement and 2025 partnership change; verify current plans before extending that entry.

To regenerate `sources.docx`, install `python-docx` in the selected Python environment and run `python build_source_guide.py` from this folder.

All information is paraphrased. Most game and platform references use Wikipedia, with Smithsonian, HISTORY, first-party, and IOC references added where they provide useful institutional or primary context. The decorative artwork is drawn with CSS; timeline photographs are local copies from Wikimedia Commons with attribution and license links in their captions.
