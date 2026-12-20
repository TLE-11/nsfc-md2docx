# nsfc-md2docx

**English** | [简体中文](README_cn.md)

[![License: MIT](https://img.shields.io/badge/License-MIT-informational.svg)](LICENSE)
[![python 3+](https://img.shields.io/badge/python%203%2B-stdlib%20only-success.svg)](#dependencies)
[![pandoc](https://img.shields.io/badge/pandoc-required-orange.svg)](https://pandoc.org)
[![platform](https://img.shields.io/badge/platform-macOS%20%7C%20Linux%20%7C%20Windows-60707f.svg)](#usage)

**Markdown → editable .docx for grant proposals and theses.**

Turns a Markdown file full of LaTeX math into an editable Word document.
Check the layout in your target Word/WPS application before submission:

- Equations become **native Word equation objects** — double-click to edit in Word or WPS.
  Not LaTeX code, not images, no plugins required
- **Every display equation gets an automatic right-aligned number**, laid out with tab
  stops (not borderless tables, so Word/WPS never draws those on-screen gridlines)
- In-text references such as `式（6）` follow the renumbering and become **Word REF
  fields** — press F9 and everything stays in sync
- Chinese typographic conventions configured in one pass: SimSun 12 pt body text,
  2-character first-line indent, 1.5× line spacing, bold-face headings, centered
  10.5 pt captions
- A relay mode for MathType / AxMath for when a template mandates them

Converting "LaTeX → OMML" is already a solved problem. This project is about **the
typographic conventions of Chinese academic documents** (right-aligned equation
numbers, live cross-references, caption styles) and about **the traps that silently
eat content** — the pitfall tables below are arguably worth more than the code.

Dependencies: Python 3 (standard library only) + pandoc. Nothing else.

## Why "NSFC"?

NSFC is the National Natural Science Foundation of China. Its grant proposals — like
Chinese theses — are submitted as Word files under strict conventions: SimSun body
text, right-aligned equation numbers such as （2-1）, cross-references that must
survive renumbering, centered captions. This tool produces documents like that
straight from Markdown.

The pipeline itself is language-agnostic. What is currently Chinese-specific:

| Behavior | Chinese-specific part | With an English document |
|---|---|---|
| Typography presets | SimSun / SimHei / KaiTi (reviewers' machines always have them) | Fonts are just presets — edit `SPEC` in `make_reference.py` |
| In-text reference rewriting | matches `式（n）` / `式(n)` | `Eq. (n)` is **not** rewritten yet |
| Caption detection | matches `图 N：` / `表 N：` | `Figure 1:` is **not** styled yet |
| `--number-style chapter` | accepts `# 第2章` and `# 第二章` (Chinese numerals from 0 to 99) | accepts digit-leading headings such as `# 2 Methods` |
| `verify.py` content check | character-by-character comparison of CJK text, numbers and adjacent units | numbers, adjacent units and equation counts |

Everything else — equation conversion, numbering, tab-stop layout, field codes,
image handling — works regardless of language. Patches for the gaps above are
welcome and well-scoped.

## Usage

Same on all platforms; all logic lives in `md2docx.py`. Step-by-step for Windows
(including the MathType/AxMath macros): **[WINDOWS.md](WINDOWS.md)** (in Chinese;
the short version: `winget install python pandoc`, then `md2docx.bat input.md`).

```bash
python3 md2docx.py input.md [-o output.docx] [options]   # all platforms
./md2docx.sh input.md ...                                # macOS/Linux wrapper
md2docx.bat input.md ...                                 # Windows wrapper
```

Examples:

```bash
python3 md2docx.py example/sample.md
python3 md2docx.py proposal.md -o proposal.docx --assets ~/Obsidian/vault/attachments
python3 md2docx.py proposal.md --number-style chapter    # numbers become (2-1)(3-1)
python3 md2docx.py proposal.md --math-mode latex         # for MathType/AxMath
python3 md2docx.py proposal.md --fonts macos --pdf       # render a PDF preview locally
```

### Options

| Option | Description |
|---|---|
| `--math-mode omml\|latex` | Equation form. Default `omml` |
| `--number all\|tag\|none` | Number all display equations (default), only those with `\tag` or `\label`, or none |
| `--number-style plain\|chapter` | `(1)(2)…` or `(2-1)(3-1)…`. Default `plain` |
| `--fonts windows\|macos` | Font preset for the style template. Default `windows` (SimSun/SimHei/KaiTi, for submission); `macos` uses Songti SC etc. for local preview |
| `--assets DIR…` | Directories searched for image attachments (e.g. an Obsidian vault) |
| `--reference FILE` | Reuse DOCX styles and page settings. The template body is omitted. |
| `--template FILE` | Insert the document at the template's `{{正文}}` paragraph and keep surrounding content. Mutually exclusive with `--reference`. |
| `--strict` | Stop on missing images, figure placeholders, ambiguous numbering or unresolved references. |
| `--number-captions` | Number Chinese figure and table captions separately and update references in the text. |
| `--bibliography FILE` | Resolve citations and generate a bibliography with Pandoc's built-in citeproc. |
| `--csl FILE` | Choose a citation and bibliography style. Requires `--bibliography`. |
| `--pdf` | Additionally render a PDF via LibreOffice for visual inspection |
| `--keep-temp` | Keep intermediate files for troubleshooting |

## Try it in one minute

The first sample includes an intentionally unresolved reference. The second is a complete example with a small fictional bibliography.

```bash
python3 md2docx.py example/sample.md -o /tmp/sample.docx
python3 md2docx.py example/submission.md -o /tmp/submission.docx --strict --number-captions --bibliography example/refs.bib
```

### Preparing a submission

- Put each caption on its own line, e.g. `图 7：Overview` or `表 3: Results`. With `--number-captions`, the [sample](example/submission.md) produces figures 1 and 2 and table 1, using Word SEQ and REF fields. Grouped references such as `图 7、9`, `表 5 和 6` and `图 7 至 9` update each number. Counts such as `折线图 7 张` and `数据表 5 列` and chapter numbers such as `图 2.1` and `表 3-2` stay unchanged.
- In `$$H = W h/w \label{eq:height} \tag{7}$$`, the tag is optional. Both `\eqref{eq:height}` and the number in `式（7）` refer to the same equation. Use `\ref{eq:height}` for the number alone. Forward references work. Both `式（__7__）` and `式（**7**）` keep the number bold. `--number none` leaves references as plain text.
- Manual equation references also support dotted tags and letter suffixes, such as `式（2.7）` for `\tag{2.7}` and `式（7a）` for `\tag{7a}`.
- Use `<br>`, `<br/>` or `<br />` to insert line breaks in paragraphs, table cells and footnotes. A cell containing `5<br>10` shows two separate numbers. Line heights vary by font, so put records that need to align across columns in separate rows. Code keeps the literal tags.
- For superscripts and subscripts, use `10<sup>6</sup>` and `CO<sub>2</sub>`. Keep each pair of tags in the same paragraph and formatting context. Use one inline equation for nested scripts or expressions containing math.
- Images shrink proportionally to fit the paragraph, list indentation, table cell and available page height. Tall images in footnotes leave room for the text and separator above them. Check final pagination in your target application. Image links such as `[![](plot.png)](https://example.org/data)` remain clickable in PDF previews.
- Internal links keep the original heading ID. For example, `[Details](#图-7-分析)` still points to `# 图 7 分析` after the heading changes to 图 1 分析. Missing or duplicate bookmarks trigger a warning in drafts and stop conversion with `--strict`.
- Figure and table references can span a soft line break. In `图 7 和 9 名专家`, `图 7 与 9 ± 0.2 mg/L` and `图 7 与 9,000 个样本`, only the figure number changes. Check uncommon units manually. Conditions like `x<y 且 y-x>2` and paired ranges like `20~30℃/40~55℃` keep their symbols. Use `\~` for a literal tilde in ambiguous text.
- You can bold just the name in a reference, as in `**公式**（7）`, `**图** 7` or `**表** 9`.
- Set an Obsidian embed's width in pixels with `![[plot.png|80]]` to keep its aspect ratio. Use `![[plot.png|120x90]]` to set both dimensions. Text aliases leave the size unchanged.
- Cite with `[@size]` or `\cite{size,unit}`. With `--bibliography refs.bib`, citeproc lists the cited entries under the final heading or adds `参考文献`. The default style uses author and year. Supply `--csl numeric.csl` for a custom style. In LaTeX mode, use inline math in bibliography entries.

Drafts can include missing Obsidian images, `【图占位…】` placeholders and unresolved references. `--strict` rejects these, duplicate equation labels or tags, citations without a bibliography, and citeproc warnings. Caption checks require `--number-captions`. If these checks fail, existing DOCX and PDF files stay intact.

Draft mode warns about the following conflicts. Strict mode stops before replacing existing outputs.

- An image matches several distinct files under `--assets`. Markdown images use the given relative path. Obsidian embeds such as `![[curve.png]]` also search subdirectories. Use an explicit path such as `![](final/curve.png)`. A direct match relative to the Markdown file takes priority. Multiple paths to the same file count once.
- A footnote is missing its definition or has multiple definitions. You can reuse `[^a]` as long as there is one `[^a]: Note`. Equation, figure and table references are checked in every copy of the note.
- A misplaced separator hides a citation in a group. Use `[@size; @unit]` or `\cite{size,unit}`.
- A cited key identifies different entries in the bibliography. Identical parsed entries and unused keys are allowed.
- A manual image caption duplicates a generated number with `--number-captions`. Keep numbered captions on separate lines and check any ambiguous wording.

To keep a cover page, fixed text, tables, headers and footers, put `{{正文}}` in a single paragraph outside tables and text boxes. Use the marker exactly once, with no other content or section break in the paragraph. To start on a fresh page, set **Page break before** on the marker paragraph or its style, or insert a page break in the preceding paragraph. Direct paragraph settings take precedence over inherited settings.

```bash
python3 md2docx.py proposal.md -o result.docx --template form.docx --strict --number-captions --bibliography refs.bib
```

When `--template` or `--reference` sets exact line spacing, generated paragraphs containing pictures use that spacing as a minimum so the pictures fit. Other paragraphs keep their original line spacing.

The converter checks the generated text before inserting it into the template. It preserves title, subject and author properties referenced by fields in the fixed body, headers and footers. Review fixed content and final page layout separately. All sections must have the same usable page dimensions. The converter rejects templates with footnotes, endnotes, comments or bookmark names that conflict with the generated document. The original template stays intact.

## Regression tests

```bash
./example/run_tests.sh                 # 24 sample/encoding combinations + scenario regressions
./example/run_tests.sh my-doc.md       # also runs your own document
```

`run_tests.sh` checks process exit codes, then discovers unit tests under
`example/test_*.py`, including bibliography, caption, template and static VBA checks.
The conversion regressions independently check equation characters, REF targets, images, tables,
footnotes, and deliberately damaged outputs. Run it alone with
`python3 example/test_regressions.py`; inputs are in `example/fixtures/`. Each section
of `example/sample.md` ends with an HTML comment naming the trap it exists to
trigger — keep those structures when modifying it.

### The two math modes

| Mode | Equations become | When to use |
|---|---|---|
| `omml` (default) | Native Word equation objects | Word/WPS edit them natively, **no plugins needed** — covers almost every case |
| `latex` | LaTeX source as blue monospace text | Intermediate product for MathType / AxMath batch conversion, see below |

## Dependencies

Python 3 + pandoc. **No third-party Python packages** — standard library only.

```bash
# macOS
brew install pandoc
# Windows
winget install --id Python.Python.3.12
winget install --id JohnMacFarlane.Pandoc
# Debian/Ubuntu
sudo apt install python3 pandoc
```

The optional `--pdf` preview needs LibreOffice. Developed against pandoc 3.11.

Output paths must be distinct from the source and the template. For `proposal.md`
and a template named `proposal.docx` in the same directory, use `-o proposal-final.docx`.
Existing styles are preserved. Incompatible style types or a conflicting `MathSource`
name in LaTeX mode stop conversion before the output is replaced.

## Pipeline

```
md ──pre.py──> normalized md ──pandoc──> step1.docx ──post.py──> final docx
```

### Problems pre.py solves

Inline math accepts `$...$` and `\(...\)`. Display math accepts `$$...$$`, `\[...\]`
and `\begin{equation}...\end{equation}` (including `equation*`). The `--number`
option controls numbering. Commands such as `\cite{...}` and `\textbf{...}` in prose
remain literal text by default. With a bibliography, simple `\cite{key1,key2}`
commands are supported. Commands with optional arguments are outside this syntax.

Escaped numeric citations after text, such as `文献\[1\]` and `文献\[2-4\]`, remain
in the paragraph. For a numeric display equation, put `\[1\]` on its own line or
use `$$1$$`. Simple comparisons such as `p<α 且 z>0` are preserved in prose.
Use `$...$` for complex expressions.

| Problem | What actually happens without it |
|---|---|
| `\rm` and other legacy font commands | texmath **does not support** `\rm`/`\bf`/`\it` and silently degrades the **whole equation into literal LaTeX text** — the #1 cause of "my equations turned into code". Rewritten to `\mathrm{}` etc. |
| `\tag{n}` | texmath drops it silently; the number vanishes completely. Extracted here, applied by post.py |
| **Blank lines inside a `$$` block** | A blank line ends the paragraph in Markdown, so pandoc never sees a closing `$$` — **the entire equation is silently swallowed** with zero warnings. Blank lines are meaningless in LaTeX math, so they are squeezed out |
| `\boxed{}` | Preserved as native OMML `m:borderBox`, including grouping and scripts |
| `---` horizontal rules | pandoc's `multiline_tables` treats them as table separators and **swallows the following text into table cells** (even `##` stops parsing). The reader disables simple/multiline tables while preserving Setext headings |
| Obsidian `![[image]]` embeds | Non-standard syntax that pandoc renders as plain text. Rewritten to `![](resolved-path)` with a recursive search through `--assets` directories; a loud placeholder is left if the file can't be found |
| Inverted heading levels | `##` nested under `###` breaks the Word outline and auto-numbering. Normalized by the shape of the heading text (`x.y` / `x.y.z` / `（n）`) |
| `【图占位N】` markers | Turned into loud placeholder paragraphs |

### Problems post.py solves

| Problem | What it does |
|---|---|
| `&` in `aligned` | texmath writes alignment markers as ordinary characters — a visible `&` appears inside the equation. Rewritten into proper OMML alignment points (`m:rPr/m:aln`) |
| Numbered-equation layout | `TAB equation TAB （n）` in a single paragraph with tab stops — centered equation, right-aligned number, no table involved |
| Figure/table captions | `图 N：…` / `表 N：…` paragraphs get the Caption style (centered, 10.5 pt, no indent) and become cross-referenceable |
| Display-equation paragraphs | Uniformly given the `EquationPara` style (centered, no first-line indent) |

### Right-aligned numbering and cross-references

Every display equation gets a number by default, laid out with **tab stops**: one
paragraph containing `TAB equation TAB （n）`.

An earlier version used a 1×3 borderless table per equation; it was abandoned
because Word/WPS draw **screen gridlines** around borderless tables — they never
print, but they are ugly, and "view gridlines" is an application-level toggle that
cannot be stored in the file, so it had to be turned off manually on every machine.
The tab-stop scheme has no table, hence no gridlines. `verify.py` checks that the
document contains none.

By default Word uses `SEQ` fields for numbers and `REF` fields for references to
bookmarked numbers. F9 updates both. Chapter numbering restarts at 1 in each
numbered chapter and uses static labels. Bold text and Setext level-one headings are supported.

**Renumbering would scramble existing references**, so pre.py builds an
`old \tag → new number` map and rewrites the `式（n）` references in the body text.
Lists such as `式（7）、（8）和（9）` and ranges such as `式（7）至（9）` are supported.
Chapter tags such as `\tag{2-1}` also update matching references such as `式（2-1）`.
Missing or duplicate tags leave that reference unchanged and trigger a warning.
The rule skips common non-references such as `方式（1）`. Review ambiguous wording manually.

### verify.py — post-conversion checks (run automatically; non-zero exit on failure)

This step is non-negotiable. Conversion failures are frequently **silent** — no
error, the content is simply gone. One real case caught in development: a `$$`
block contained a blank line, pandoc never saw the closing delimiter, and a
multi-line optimization equation vanished without a trace — the output just had
two orphaned `$$`, and not a single warning was emitted.

Checks:

- every XML part inside the docx package is well-formed
- **equation counts**: block / inline equation counts from the source must match
  what is actually in the docx
- **character-by-character comparison of visible CJK text** (parsed from the
  Pandoc document tree, with footnotes expanded in reading order; code, math and
  link destinations excluded) — catches swallowed paragraphs
- numbers, signs, exponents and adjacent units in reading order, including table cell and footnote boundaries. A mismatch stops conversion even without `--strict`. This check excludes math and code. Automatic numbering and references are handled separately.
- with caption numbering on, the verifier checks measurements against the values displayed in Word before mapping caption fields back to their original numbers. This catches an incorrect reference even when it points to a valid figure.
- visible angle-bracket text, hyperlinks, footnote references and REF field targets, counts and cached values
- image counts and missing Obsidian image names and occurrences. The pipeline also follows image relationships and compares embedded PNG, JPEG and GIF files from Obsidian links with the original files by SHA-256
- equation-number continuity and counts for the selected numbering mode, plus caption bookmarks, targets and displayed numbers when caption numbering is enabled
- no leftover internal markers, no leaked Markdown syntax, no unprocessed alignment markers; literal `\&` characters are preserved
- OOXML structure: table cells must contain a paragraph; adjacent tables must not
  be glued together

## MathType / AxMath support

**These cannot be generated directly.** Both store equations as OLE-embedded
objects — MathType uses the proprietary MTEF binary format, AxMath its own format
(the [AxMath docs](https://axmath.gitbooks.io/axmath-docs-en/6._equation_output_and_word_plugin.html)
confirm OLE). There is no public library for writing either, an EMF preview image
is required alongside, and the result wouldn't be editable anyway on machines
without the software installed.

**The right approach is to let them do the converting.** Two routes:

### Route A: via OMML (using the default output)

In Word: MathType tab → Convert Equations → input "Word 2007 and later (OMML)
equations", output "MathType equations", scope "Whole document". This is officially
documented ([Typefi notes](https://help.typefi.com/hc/en-us/articles/360001608675-Add-and-edit-equations-with-MathType-Writer)).

**This route is not lossless.** WIRIS maintains dedicated troubleshooting pages for
[OMML conversion errors](https://wiris.helpjuice.com/en_US/conversion-and-compatibility/error-message-problem-converting-omml-to-mathml)
and [missing symbols](https://docs.wiris.com/en_US/conversion-and-compatibility/symbols-missing-in-equations-converted-from-words-equation-editor-to-mathtype)
— visually identical symbols can have different encodings in OMML, and MathType may
misinterpret them. Spot-check after converting.

### Route B: via LaTeX source (`--math-mode latex`)

Skips texmath entirely: equations land in the docx as LaTeX source (a blue
monospace `MathSource` character style, so unconverted ones are visible at a
glance), and MathType / AxMath parse them themselves.

**Advantage**: preserves source for commands unsupported by texmath. `\boxed`
is preserved in both modes; OMML uses a native mathematical box.

The companion VBA macros are in `mathtype_axmath.bas`; see [WINDOWS.md](WINDOWS.md).
`ProbeEquationMacros` reports installed add-ins and configured macro names without
executing them. Conversion requires an explicitly configured, locally verified
macro name and confirmation. Without one, use the plugin GUI. Counting, highlighting
and conversion include footnotes and endnotes; failed sources remain available for retry.

### Platform reality

- **AxMath is Windows-only** — its GitHub releases ship only .exe files. It cannot
  be installed on macOS.
- MathType has a Mac version, but Convert Equations is an **MS Word add-in**
  feature and doesn't exist in WPS.
- So the final step of both routes has to happen on a **Windows + MS Word** machine.

### Think before you go

OMML is Word's native format. Word and WPS edit it directly with no plugins, and
reviewers won't hit missing plugins or fonts when they open the file. The
legitimate reasons for MathType / AxMath usually boil down to three: the template
mandates it, you want their equation-numbering + cross-reference system, or your
collaborators are used to it. If you just want "editable equations", the default
omml mode already delivers that.

### make_reference.py — the style template

Generates `reference.docx`. Adapt the `SPEC` dict to your institution's template
without hand-tuning styles in Word. Current settings:

| Element | Spec |
|---|---|
| Body text | SimSun / Times New Roman, 12 pt, 1.5× line spacing, 2-character first-line indent |
| Heading 1 | SimHei, 16 pt, centered |
| Heading 2 | SimHei, 14 pt, left |
| Headings 3/4 | SimHei, 12 pt, left |
| Block quotes | KaiTi, 12 pt |
| Captions | SimSun, 10.5 pt, centered |
| Page | A4, 2.54 cm top/bottom, 3.17 cm left/right |
| Equation font | Cambria Math (change with `--math-font`) |

Regenerate after changing styles:

```bash
python3 make_reference.py reference.docx
```

## Verified results

`example/sample.md` and its BOM/CRLF variant pass verify.py under **24 conversions**: `omml`/`latex` × `plain`/`chapter` numbering × `all`/`tag`/`none`
numbering scope.

- zero pandoc warnings during conversion
- block equations 11/11, inline equations 18/18
- right-aligned numbers 11/11, consecutive, none missing
- resolvable references remapped to REF fields; the sample also retains an intentional dangling-reference warning
- CJK body text compared character by character: 972/972, zero content loss
- all XML well-formed; no equation-numbering tables (hence no screen gridlines)

A historical version was also validated on a real 1700+ line proposal containing
350+ equations (not public and not rerun in this round).

During development verify.py caught **four** silent content losses — no error, the
content was simply gone:

1. a blank line inside a `$$` block → the whole equation vanished, leaving two
   orphaned `$$`
2. after numbering all equations, paragraphs mixing "body text + equation" were
   dropped entirely → both the text and its inline equations disappeared
3. in latex mode, equations in such mixed paragraphs didn't get numbers
4. a backtick-quoted `` `$$` `` in the body text (the document was explaining the
   syntax itself) was treated as a math delimiter, mispairing every equation
   after it

The first two slipped through precisely because only the Chinese text was compared
and equation counts weren't checked. **That is why verify.py exists.**

## Automatic wrapping of long equations

OMML display equations use the section/page margins, table cell width and equation
font size to estimate available space, reserving room for the number. Long sums
and relations wrap before top-level operators into an editable `m:eqArr` inside
one native equation; numbering and cross-references remain intact. Short and
inline equations are not reflowed. Fractions, radicals, scripts and grouped
expressions stay intact. Oversized existing `aligned` rows can also wrap.
LaTeX relay mode keeps its source representation.

Width estimation is conservative, not a complete font-layout engine. An oversized
indivisible expression fails with an actionable error and preserves any existing
output file, rather than truncating content or reducing the font size. Equations
whose estimated height exceeds one page are rejected too; split them into separate
equations or adjust the page height. Rewrite
such expressions with explicit `aligned` breaks or adjust the page layout.
Check the target Word/WPS application when fonts are substituted.

Optional PDF layout regression requires LibreOffice and `pdfplumber` (neither is
an additional requirement for ordinary conversion):

```bash
python3 example/test_layout.py --output-dir /tmp/nsfc-layout
```

It checks horizontal and vertical PDF bounds, equation terms, pagination, text
following boxed formulas, image clipping, clickable links, numbering and list order, and verifies rejection of an
oversized 200-term equation. DOCX/PDF outputs are retained for visual inspection.

DOCX output is replaced only after validation succeeds. PDF previews are exported
in isolation; failed exports preserve an existing PDF and report that it was not updated.

## Known limitations

- Programmatic checks and LibreOffice layout tests do not replace visual review
  in the target Word/WPS application.
- Unsupported inline OMML math (for example `\ce{H2O}`) now fails conversion,
  rather than warning and reporting success. Rewrite it using supported syntax
  or use `--math-mode latex` for a later conversion.

- Native `\boxed` output is covered by regression tests with Pandoc 3.11.
  Unsupported formulas fail validation instead of silently losing structure.
  The LibreOffice renderer used for these checks omits native `m:borderBox`
  borders in PDF previews. Box structure and script grouping are verified in DOCX
  XML; their appearance still needs checking in the target Word/WPS application.
- When renumbering, references that match no original `\tag` are **left as-is and
  reported** — no guessing. The source may genuinely contain dangling references
  (e.g. a whole section missing from the md); those need manual attention.
- `--number-style chapter` uses static number text; F9 does not renumber it in
  Word (`plain` uses SEQ fields and does). Chapter-style numbers like "2-1" would
  require stacking STYLEREF, which is worse for compatibility and readability.
- Each missing Obsidian embed (`![[plot.png]]`) produces a highlighted placeholder.
  A missing standard Markdown image (`![](plot.png)`) fails the image count check.

## Not yet programmatically verified

- **How OMML actually renders in WPS / Word.** The dev machine is macOS, where
  LibreOffice finds no CJK-capable font for rasterization (Chinese comes out
  blank; the PDF text layer is intact — purely a rasterization issue). Everything
  structural is verified; the look of fonts, sizes and spacing needs a human to
  open the file.
- **Word VBA integration has not been executed in this macOS environment.**
  Portable checks in `example/test_vba_contract.py` check the no-execution probe
  and shared story traversal contracts, but cannot validate Word's object model.
  On Windows with Word and VBA project access already enabled, run
  `powershell -File example/test_word_macros.ps1`. It uses a temporary document and
  controlled callbacks to check confirmation, footnotes/endnotes, no-op and failed
  conversions, and cleanup. It does not change Office security settings or validate
  a real MathType/AxMath version.

## Other traps we hit

- **Word matches styles by *name*, not styleId.** Both `Find.Style` and `Styles()`
  take the name. Name the `MathSource` style `Math Source (LaTeX)` and none of the
  VBA will find anything.
- **pandoc emits self-closing tags with a trailing space** (`<w:pStyle w:val="X" />`);
  hand-built XML usually doesn't. Mix both in one document and any regex written
  against the literal `w:val="X"/>` silently matches only half of them.
  `post.normalize_xml()` normalizes at the entry point, fixing this class of bug
  at the root.
- **`grep -c` returning 0 is not success.** Once, pandoc failed on a YAML error
  and produced no file at all — but the grep count was 0, which looked like a
  pass. **Always assert the artifact exists.**
- In bash, a variable followed immediately by a full-width character needs
  `${VAR}`. `"$MODE）"` treats the UTF-8 bytes of the full-width paren as part of
  the variable name, which blows up with `set -u`.

## Contributing

- **Bug reports**: attach a minimal .md snippet that reproduces the issue, the
  exact command, and the full console output. Running with `--keep-temp` and
  including the intermediate files makes locating the problem much faster.
- **Windows users**: the report produced by `ProbeEquationMacros` (pasted into an
  issue) is exactly what's needed to pin down the MathType/AxMath macro names for
  everyone else.
- **Pull requests**: run `./example/run_tests.sh` first; all 12 combinations must
  pass.
- **English-language support** (`Eq. (n)` reference rewriting, `Figure 1:`
  caption detection) is a welcome, well-scoped contribution — see the table in
  [Why "NSFC"?](#why-nsfc).

## License

[MIT](LICENSE) — with one caveat: the auto-generated `reference-*.docx` style
templates derive from pandoc's own `data/reference.docx`, and pandoc is GPL (v2+).
Those files are gitignored, not distributed with this repository, and are generated
locally by *your* pandoc on first run. If you bundle this project into a
closed-source product, do not ship those generated templates.

This project is not affiliated with, endorsed by, or sponsored by the National
Natural Science Foundation of China, Microsoft, Kingsoft, Wiris (MathType), or
AxMath. All product names are used solely to describe compatibility.

Built on top of [pandoc](https://pandoc.org) — thanks to John MacFarlane and the
texmath contributors.
