# OOXML and Schematron invariants

`validate_docx` in [qa.py](../memo_docx/qa.py) evaluates 15 declarative rules over the unpacked OPC archive. Every `compile` and `remediate` run executes this gate automatically unless `--no-qa` is passed.

## Rule catalog

| Rule ID | Severity | Condition checked |
| --- | --- | --- |
| `OPC_XML_WELLFORMED` | error | Every `.xml` and `.rels` member parses cleanly with `lxml.etree`. |
| `OPC_RELS_INTEGRITY` | error | Every non-external `Relationship/@Target` resolves to an existing ZIP entry. |
| `STYLE_REAL_HEADINGS` | error / warning | Used heading styles declare `w:outlineLvl`; no bold oversized `Normal` pseudo-headings exist; warns if 8 or more body paragraphs have 0 headings. |
| `STYLE_DIRECT_FMT_RATIO` | error | Fraction of non-table body paragraphs with direct `w:rFonts`, `w:sz`, or `w:color` overrides stays at or below `contract.max_direct_rpr_ratio` (default `0.25`). |
| `MONOCHROME_ZERO_SHD` | error | Under `contract.monochrome=true`, active style parts (`document.xml`, `styles.xml`, `header*.xml`, `footer*.xml`) contain zero `<w:shd>` elements outside revision history snapshots. |
| `MONOCHROME_ALL_BLACK` | error | Under `contract.monochrome=true`, active style parts contain zero non-`text_color_hex` explicit or theme colors outside revision history snapshots. |
| `OMML_ZERO_EMPTY_NODES` | error | Zero empty `m:e`, `m:sub`, `m:sup`, `m:num`, or `m:den` slots across `sSub`, `sSup`, `sSubSup`, `f`, `d`, `rad`, `bar`, `acc`, `eqArr`, and `mr`. |
| `OMML_ZERO_RAW_BACKSLASH` | error | Zero raw `\` characters inside `<m:t>` math text nodes. |
| `TEXT_ZERO_STRAY_MARKDOWN` | error | Zero unparsed `**...**`, `$$`, or math-like `$...$` tokens in `<w:t>` outside code styles; currency values such as `$0.04` and `$100` pass. |
| `OMML_DISPLAY_SPACING` | error | Every `<m:oMathPara>` parent paragraph sets `w:spacing/@w:line="240"`. |
| `BOOKTABS_RULES` | error | Every non-equation table with 2 or more rows uses `top_rule_eighth_pt`, `mid_rule_eighth_pt`, and `bottom_rule_eighth_pt`, zero vertical borders, `w:tblHeader` on row 0, and `w:cantSplit` on every row. |
| `BOOKTABS_WIDTH_EXACT` | error | Every table `tblGrid/gridCol` sum stays within 25 dxa of `contract.page.content_width_dxa`. |
| `FIELDS_UPDATE_ON_OPEN` | error | If any `w:fldChar` or `w:fldSimple` exists, `word/settings.xml` contains `<w:updateFields w:val="true"/>`. |
| `FIELDS_NO_ERROR_STRINGS` | error | Zero Word field error strings (`Error! Reference source not found`, `Error! Bookmark not defined`, `错误!未找到引用源`). |
| `LOSSLESS_PRESERVATION` | error | When `--original` is passed, `word/comments.xml` comment count, every `word/media/*` filename, and prior `w:ins`/`w:del` revision counts survive intact. |

## Tracked changes (`--redline`) semantics

When `remediate --redline` runs:

- Revision IDs start above the highest existing `w:id` in `word/document.xml` to avoid ID collisions.
- Prior formatting lives inside `<w:pPrChange>` and `<w:rPrChange>` snapshots emitted as the final child of `w:pPr` and `w:rPr`.
- Replaced LaTeX runs wrap the removed string in `<w:del><w:r><w:delText>` and insert the native OMML inside `<w:ins>`.
- Pre-existing reviewer `<w:ins>` and `<w:del>` nodes stay untouched. `MONOCHROME_ZERO_SHD` and `MONOCHROME_ALL_BLACK` ignore historical `*PrChange` and `<w:del>` snapshots plus pre-existing reviewer insertions.
