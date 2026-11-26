# Visual rendering and Docker CI

Valid OOXML can still overflow margins, break equations across lines, or leave blank trailing pages. `memo_docx/render.py` adds a rendered-page visual check on top of XML QA.

## Renderer tiers

1. **Isolated LibreOffice (`--renderer libreoffice`, default in `auto`)**:
   - On Windows, `find_soffice()` selects `soffice.com` before `soffice.exe` so headless runs wait for exit and report real exit codes.
   - Every invocation creates a temporary directory and passes `-env:UserInstallation=<profile_uri> --headless --norestore --nolockcheck`. This prevents Windows profile-lock crashes (`0xe06d7363`) when desktop LibreOffice or parallel runs exist.
   - PDF pages rasterize to PNG via Poppler `pdftoppm`.
2. **Isolated Windows Word COM (`--renderer word-com`)**:
   - Uses `win32com.client.DispatchEx("Word.Application")` to launch an independent Word process that does not hijack an open desktop Word window.
   - Calls `doc.Fields.Update()` before exporting PDF (`FileFormat=17`), giving authoritative Microsoft Word field and pagination rendering on Windows.

## Automated page checks

`inspect_rendered_pages` scans every rendered PNG in grayscale:

- Flags blank pages where ink ratio drops below `0.0005`.
- Flags left and right outer-margin bleed where dark pixels appear inside the outer 45 percent of declared page margins outside the header and footer bands.

`make_before_after_diff` renders two `.docx` files and outputs side-by-side `compare-page-XX.png` cards plus normalized pixel diff ratios.

## Docker visual CI

Build and run the reproducible Linux container with pre-configured fontconfig aliases ([docker/fonts-local.conf](../docker/fonts-local.conf)):

```bash
docker build -f docker/Dockerfile -t memo-docx-visual-ci .
docker run --rm memo-docx-visual-ci sh -c "pytest && python demo-compendium/run_demos.py --render --out-dir /tmp/demo-out"
```

Note on cross-engine metrics: LibreOffice Writer with Liberation Serif, STIX Two Math, and Noto Serif CJK SC provides consistent CI regression checks, while final print pagination for high-stakes handouts should still be opened once in Microsoft Word.
