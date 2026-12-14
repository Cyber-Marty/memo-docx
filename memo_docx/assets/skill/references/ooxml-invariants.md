# OOXML and Schematron invariants

`validate_docx` in `memo_docx/qa.py` evaluates 15 declarative rules over the unpacked OPC archive. Every `compile` and `remediate` run executes this gate automatically unless `--no-qa` is passed.

## Rule catalog

| Rule ID | Severity | Condition checked |
| --- | --- | --- |
| `OPC_XML_WELLFORMED` | error | Every `.xml` and `.rels` member parses cleanly with `lxml.etree`. |
| `OPC_RELS_INTEGRITY` | error | Every non-external `Relationship/@Target` resolves to an existing ZIP entry. |
| `STYLE_REAL_HEADINGS` | error / warning | Used heading styles declare `w:outlineLvl`; no bold oversized `Normal` pseudo-headings exist; warns if 8 or more body paragraphs have 0 headings. Automatically disabled when `--no-headings` is passed to `remediate`. |
| `STYLE_DIRECT_FMT_RATIO` | error | Fraction of non-table body paragraphs with direct `w:rFonts`, `w:sz`, or `w:color` overrides stays at or below `contract.max_direct_rpr_ratio` (default `0.25`). |
| `MONOCHROME_ZERO_SHD` | error | Under `contract.monochrome=true`, active style parts (`document.xml`, `styles.xml`, `header*.xml`, `footer*.xml`, `footnotes.xml`, `endnotes.xml`) contain zero `<w:shd>` or `<w:highlight>` elements outside revision history snapshots. Disabled under `--no-monochrome`. |
| `MONOCHROME_ALL_BLACK` | error | Under `contract.monochrome=true`, active style parts contain zero non-`text_color_hex` explicit or theme colors outside revision history snapshots. Disabled under `--no-monochrome`. |
| `OMML_ZERO_EMPTY_NODES` | error | Zero empty argument slots across `sSub`, `sSup`, `sSubSup`, `f`, `d`, `rad`, `bar`, `acc`, `eqArr`, `mr`, `limLow`, `limUpp`, `func`, and active `nary` bounds. |
| `OMML_ZERO_RAW_BACKSLASH` | error | Zero raw `\` characters inside `<m:t>` math text nodes. |
| `TEXT_ZERO_STRAY_MARKDOWN` | error | Zero unparsed `**...**`, `*...*`, `$$`, raw LaTeX commands, internal sentinels, or math-like `$...$` tokens in `<w:t>` outside code styles; currency values such as `$0.04`, `$128/hr ($USD)`, and statistical significance stars such as `0.004**` pass. Disabled under `--no-latex`. |
| `OMML_DISPLAY_SPACING` | error | Every `<m:oMathPara>` parent paragraph sets `w:spacing/@w:line="240"`. |
| `BOOKTABS_RULES` | error | Every top-level non-equation table with 2 or more rows uses `top_rule_eighth_pt`, `mid_rule_eighth_pt`, and `bottom_rule_eighth_pt`, zero vertical borders, `w:tblHeader` on row 0, and `w:cantSplit` on every row. Disabled under `--no-tables`. |
| `BOOKTABS_WIDTH_EXACT` | error | Every top-level table `tblGrid/gridCol` sum stays within 25 dxa of the governing section's content width. Disabled under `--no-tables`. |
| `FIELDS_UPDATE_ON_OPEN` | error | If any `w:fldChar` or `w:fldSimple` exists, `word/settings.xml` contains `<w:updateFields w:val="true"/>`. |
| `FIELDS_NO_ERROR_STRINGS` | error | Zero Word field error strings and zero unresolved `REF` bookmark targets. |
| `LOSSLESS_PRESERVATION` | error | When `--original` is passed, `word/comments.xml` IDs and anchor ranges, footnote and endnote references, every `word/media/*` entry, and prior `w:ins` and `w:del` revision keys survive intact. |

## Remediation and `--redline` semantics

When `remediate` runs on an existing `.docx`:

- Leading unnumbered oversized bold banner paragraphs appearing at the very top of `w:body` (at or above `contract.title_size_pt` when subsequent headings exist and no `Title` paragraph is already present) promote to `Title` rather than `Heading1`, keeping the document title out of Word's Navigation Pane.
- Unparsed `**bold**` and `*italic*` Markdown markers outside code styles convert to `<w:b/>` and `<w:i/>` runs while leaving p-value stars (`0.01**`) untouched.
- Under `--redline`, revision IDs start above the highest existing `w:id` across all XML parts. Prior formatting lives inside `<w:pPrChange>`, `<w:rPrChange>`, `<w:tblPrChange>`, `<w:tcPrChange>`, and `<w:sectPrChange>` emitted as the final schema child of each property element. Replaced LaTeX and Markdown spans wrap deleted text in `<w:del><w:r><w:delText>` and insert native OMML or formatted runs inside `<w:ins>`.
