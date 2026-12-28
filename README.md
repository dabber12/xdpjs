# FormSync 9.3

Open **FormSync.html** in a modern browser, choose a DOCX, convert it and save the XDP. The converter runs locally. The HTML file contains the application and its ZIP reader. The separate docx-compare.html tool compares Word documents.

## Editing in Workbench

**Optimise for Workbench** is on by default. Structure the Word file with heading styles and give its content controls unique tags. FormSync creates a flowing body under the document root. Each Word section keeps its page master and overflow rules. An automatically wrapped line or an automatically generated page does not start a new object.

- A heading with content creates a named subform such as `sfPersonalDetails`. The heading itself remains editable. Nested heading levels define nested groups.
- Consecutive body paragraphs with compatible formatting share small, editable rich-text objects. Each source paragraph remains a separate XHTML paragraph. A Word paragraph is never spread over several text objects, unless it contains a page break or a picture that cannot share its line. Hard breaks, bookmarks, lists, blank lines, controls, paragraph keep rules and changes in paragraph style separate blocks. Where a blank line becomes spacing, its source remains in the structure report.
- The items of one list share a text object, up to 15 items or 3,000 characters. List numbers are typed text. Turn on **Number simple lists automatically**, or `{automaticLists: true}`, to write real XFA lists that renumber themselves. This applies to bullets and to plain sequences such as `1.`, `a.` or `iv.` that start at the first number. The form viewer then places the numbers.
- Turn on **Share fonts and paragraph settings**, or `{sharedStyles: true}`, to define each look once in the template's `proto` section, for example `font_Heading1` or `para_Normal`. Objects refer to it with `use`. Edit the definition in the XML source to change every text of that style. Direct values are the default, because the use of shared definitions has not been checked in Adobe.
- Put a short label and one control in the same Word paragraph to get a native caption. The text after a tick box becomes its caption, also when a line holds several boxes. Several labels and controls on one line, with or without tab stops, share one row. For untagged controls a caption can supply the visible object name, while the data binding stays independent.
- A control inside a sentence that wraps becomes a floating field: the sentence stays one text object and shows the merged or default value in place. Users cannot type into it on screen. Clear **Keep sentences with controls together**, or use `Converter.convert(file, {inlineFields: 'fillable'})`, to give each control its own line instead.
- The converter keeps native table rows and columns. A cell that holds text or one control is that text or field, without a wrapper. Several paragraphs in one cell share one object. A tall or centred cell merged down the first column sits beside a nested table with the rows it spans. It attaches a hard break to a suitable existing group or keeps a dedicated break when the next object cannot carry it.

### Text object size

**Details & tools → Maximum paragraphs per text object** defaults to **5**. Choose a value from 1 to 5 before converting. A value of 1 gives each body paragraph its own object while keeping the named groups and field captions. The JavaScript equivalent is `Converter.convert(file, {maxParagraphsPerBlock: 1})`.

FormSync starts another object before combining paragraphs would exceed 3,000 UTF-16 code units (including one separator between paragraphs) or 48 text runs. These are editing defaults, not measured Workbench performance thresholds. A single long or heavily formatted Word paragraph stays intact. The hierarchy summary flags those paragraphs. To make one smaller, add paragraph breaks in Word and reconvert.

### Workbench naming convention

Generated names start with the object type followed by its purpose in PascalCase. Text is named after its opening words, fields after their Word tag, alias or label, and rows of a form table after their first cell. Numbering such as `Part C:` is left out. For example, the application fixture places the full name field at `sfApplication.sfBody.sfPersonalDetails.fldFullName`. Its XML binding stays `$record.FullName`.

| Object | Example |
| --- | --- |
| Subform or repeat | `sfPersonalDetails`, `sfLines` |
| Heading or static text | `txtPersonalDetailsHeading`, `txtEligibilityRequirements` |
| Text field | `fldFullName` |
| Checkbox | `chkAcceptDeclaration` |
| Dropdown or combo | `ddlEmploymentStatus` |
| Date field | `dtDateOfBirth` |
| Table | `tblEmploymentHistory` |
| Header row, data row or labelled row | `rowEmploymentHeader`, `rowEmploymentRecord`, `rowEmailAddress` |
| Cell, including a direct text cell | `cellEmployerName` |
| Image, shape or highlight | `imgCompanyLogo`, `drawSignatureLine`, `drawPriorityCaseHighlight` |
| Row of labels and controls | `sfStartDateAndEndDateRow` |
| Sentence with floating fields | `sfDeclarationSentence` |
| Floating object | `sfOfficeUseOnlyBoxPosition` |
| Header, footer or break | `sfHeaderDefault`, `sfFooterEven`, `sfPageBreak` |
| Page number and its hidden field | `txtPageNumber`, `fldCurrentPage` |
| Master page or content area | `mpDefault`, `caBodyDefault` |
| Decorative line or border | `drawNotesSeparator`, `drawPageBorder` |

- Use descriptive Word headings, bookmarks and control tags. Generic tags such as `Text1` can fall back to an alias, caption, nearby label or table column. FormSync never uses an input's current value to name the input.
- Give tables captions and mark their header rows. FormSync also recognises simple English column headings such as Year and Job title. This inference only supplies names. Word's repeat-header setting controls whether a row repeats. For pictures, set the title or alt text in Word.
- When the source lacks a clear description, FormSync uses the surrounding section, a role such as `fldTextEntry`, a column number or a paragraph range such as `txtBodyParagraphs296To300`. Review these names when the original has few labels. English text hints and ASCII identifiers can miss topics in other languages.
- Names are unique within each parent. Siblings with the same purpose receive `_2`, `_3` and so on. The same column name can appear in every row. Matched names from a saved profile take priority, including names from older versions.

### Reviewing names and bindings

After conversion, open **Details & tools → Hierarchy & names**. Search by path, caption or binding. Select an object to inspect or rename it, and save a naming profile to reuse on the next conversion. **Save structure** lists the original Word paths for each combined block. Naming profiles from earlier exports can keep individually named paragraphs separate. Check the unmatched count when changing modes or block sizes. A saved block name is skipped if the new block has different content.

The XDP includes a data description: the names and repeats of the XML that its fields read, but no data. Designer and developers can build matching data from it.

The template contains no tracing data. **Save structure** has the full source map, and `Converter.convert(file, {embedSourceInfo: true})` writes it into the objects as before.

**Upgrading from 9.2 or earlier** changes automatically generated object paths in both modes. To preserve previous body object names for external scripts, load the saved naming profile with the same grouping and block size. Review unmatched objects and references to master pages and content areas. To keep separate paragraphs and wrappers, clear **Optimise for Workbench** or use `Converter.convert(file, {workbench: false})`. Choosing `textEncoding: 'native-only'` also disables paragraph consolidation and stops export when rich text is required.

### Regression examples

| Generated DOCX | Previous structure | Workbench structure |
| --- | ---: | ---: |
| Application with three sections, three fields and a table | 38 objects | 23 objects |
| Questionnaire with 20 short labels and inputs | 62 objects | 22 objects |
| 300 short compatible paragraphs | 300 text draws | 60 rich-text draws of 5 paragraphs each |

The first two rows count all XFA subforms, fields and draws. The last row counts text draws only. These checks inspect the generated template. They do not measure rendered page counts.

## Preparing a form in Word

Use Word content controls. Set a unique **Tag** in each control’s properties, for example `CustomerName`. For data binding, FormSync uses the tag, then the alias, then Word's own control id. An untagged date field can therefore appear as `dtStartDate` while retaining a data key such as `$record.Field_4711`. Give the control a unique Word tag to choose a readable data key. A tag that is unsafe as an XFA name is converted into a safe identifier. Inspect the binding in the object details or downloaded structure report. Renaming an object in FormSync preserves its binding.

| Word source | XFA output | Initial value |
| --- | --- | --- |
| Plain text, or rich text with one uniform paragraph | textEdit | Current text. A placeholder leaves the value empty and shows Word's prompt through a `null{…}` display pattern. |
| Checkbox | checkButton with Word's cross or check mark | 1 for checked, 0 for unchecked |
| Dropdown or combo | choiceList | Saved item value, with separate display labels. A combo also accepts typed text. |
| Date picker | dateTimeEdit with Word's display format and language | ISO date from the Word fullDate attribute |
| Legacy text, checkbox and dropdown fields | textEdit, checkButton, choiceList | Current value |
| Repeating section around blocks or one table row, with one template item | Flowed subform or row with unlimited occurrences | A data group per instance |

For example, a field tagged `CustomerName` binds to `$record.CustomerName`. A repeat tagged `Lines` binds to `$record.Lines[*]`. Inside that repeat, `SKU` is relative to each instance. These are generated XFA bindings. The converter does not translate Word custom XML XPath expressions. Repetition is driven by merged data. No add/remove buttons are generated.

Use one paragraph per block input. Labels and rows are measured with the fonts installed on your computer, so convert on a machine that has the fonts of the document. Rich text controls with several paragraphs or mixed formatting stay static text and are reported.

## Layout that follows Word

Fields take the height, alignment and font of their Word line. Pictures, letterhead lines, framed paragraphs, text boxes, shapes, text frames, drawing groups and floating tables keep their position. Space at page tops, gaps between paragraphs and the outer edge of tables depend on the Word compatibility mode of the file.

XFA has no equivalent for some Word features. All of these except the justified lines appear in the conversion notes:

- Footnotes appear at the end of their section, not at the foot of the page.
- Word 2013 and later squeeze the spaces of a justified line to fit one more word. XFA does not, so justified lines can break one word earlier. The number of lines rarely changes.
- Text beside a floating object is narrowed by whole paragraphs. It does not wrap line by line.
- Highlighted words get a coloured band only when their paragraph fits on one line.
- Short sections with columns share a page with the text around them and split between paragraphs. Longer ones start a new page.
- Rotated cell text is converted in ordinary cells and in cells merged down the first column. Other merged cells stay horizontal. A row with rotated text and no set height becomes as tall as its longest rotated line.
- Right-to-left text, equations, charts and SmartArt are not converted.

## Strict export and drafts

- **Complete, layout differs** means that all text was converted, but the form looks different from Word in the places that the notes list.
- Two controls share a value only if they have the same Word tag and hold the same text or date, or if Word maps both to the same XML. Different tags that lead to the same data name, such as `Option-A` and `Option A`, block strict export. So do two tick boxes or lists with one tag.
- The saved name of a combined text block is reused while at least half of its paragraphs are unchanged.
- A naming profile records the document it came from. The page asks before it uses the names for another document.
- After conversion, FormSync reads the Word file again and compares its words with the form. Missing text blocks strict export, even if the converter itself did not notice the loss.
- Duplicate bindings, invalid dates, ambiguous controls and unsupported repeat structures require review. Use a single template item, with a separate data record for each instance.
- Normal vertical merges use matching cells below the start cell. A populated continuation blocks strict export. A draft appends its content to the starting cell.
- Multi-section facing pages use separate duplex page sets in drafts. Section parity may differ from Word, so strict export remains blocked. Verify the first, odd and even pages of each section.
- Draft mode keeps the generated XML, field, paragraph and script checks enabled. A successful check does not certify Adobe rendering or full schema compliance.

## Regression tests

From the repository root, run the following local server and open [the test page](http://127.0.0.1:8000/tests/). The test runner needs the application and test page under the same origin.

```sh
python -m http.server 8000 --bind 127.0.0.1
```

Tests generate DOCX packages in memory, run the public converter and check geometry, line heights, object names, saved profiles, bindings, values, page scripts, table references and strict failures. `tests/fixtures/complex.docx` is a five-page form that mixes these features. The page sets `document.body.dataset.result` to `passed` or `failed` for automation. Save the ZIP to get matching DOCX and XDP examples. The merge and facing-page examples deliberately use draft mode.

## Adobe acceptance checks

1. Convert `tests/fixtures/complex.docx`, export it from Word and from Adobe as PDF, and compare the two with the utility below. Then open application.xdp and check that the `sfPersonalDetails` group holds the heading, one instructions object and two fields. Edit a caption, then lengthen the instructions. In long.xdp, open and edit the first, middle and last text blocks. Check response time, text order and page overflow. Save reference PDFs from Word with matching fonts and page settings. Open the XDPs in Designer, inspect bindings, preview the dynamic form, save a copy and reopen it.
2. Check that the checkbox toggles, the dropdown shows Plus and submits P, the date is 2026-01-15, the placeholder starts empty and the locked field stays read-only. Verify the mixed example retains a working page counter.
3. In AEM Forms, render the repeat example with two Lines records containing different SKU values. Verify two independent instances. Check even-page headers and footers using enough content to overflow each section.
4. Print or export **static, flattened PDFs** of the Adobe results. Compare each to its Word reference with the optional local utility.

```sh
python -m pip install PyMuPDF Pillow
python tests/compare_pdf.py word.pdf adobe.pdf comparison
```

Words come first: a missing, added or changed word always fails, and so does a word that moves more than `--max-shift` points (default 2). The pixel comparison at 144 dpi is a second check. It writes report.json and marks differing pixels in red on each changed page. Use `--tolerance 8 --limit 0.02` to allow up to 2% changed pixels after ignoring differences of at most eight levels per RGB channel. The utility exits with code 1 when a check fails. Record thresholds with the results. Review expected differences such as interactive widgets separately. The utility does not render dynamic XFA or test field behaviour.
