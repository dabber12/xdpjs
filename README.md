# FormSync 9.2

Open **FormSync.html** in a modern browser, choose a DOCX, convert it and save the XDP. The converter runs locally. The HTML file contains the application and its ZIP reader. The separate docx-compare.html tool compares Word documents.

## Editing in Workbench

**Optimise for Workbench** is on by default. Structure the Word file with heading styles and give its content controls unique tags. FormSync creates a flowing body under the document root. Each Word section keeps its page master and overflow rules. An automatically wrapped line or an automatically generated page does not start a new object.

- A heading with content creates a named subform such as `sfPersonalDetails`. The heading itself remains editable. Nested heading levels define nested groups.
- Consecutive body paragraphs with compatible formatting share small, editable rich-text objects. Each source paragraph remains a separate XHTML paragraph. Hard breaks, bookmarks, lists, blank lines, controls, paragraph keep rules and changes in paragraph style separate blocks. Where a blank line becomes spacing, its source remains in the structure report.
- Put a short label and one control in the same Word paragraph to get a native caption. A checkbox can also have its caption on the right. Complex labels and multiple controls keep their separate runs. For untagged controls a caption can supply the visible object name, while the data binding stays independent.
- The converter keeps native table rows and columns. Simple text cells use one draw each. Spanning merges, complex cells and repeated data retain containers where needed. It attaches a hard break to a suitable existing group or keeps a dedicated break when the next object cannot carry it.

### Text object size

**Details & tools → Maximum paragraphs per text object** defaults to **5**. Choose a value from 1 to 5 before converting. A value of 1 gives each body paragraph its own object while keeping the named groups and field captions. The JavaScript equivalent is `Converter.convert(file, {maxParagraphsPerBlock: 1})`.

FormSync starts another object before combining paragraphs would exceed 3,000 UTF-16 code units (including one separator between paragraphs) or 48 text runs. These are editing defaults, not measured Workbench performance thresholds. A single long or heavily formatted Word paragraph stays intact. The hierarchy summary flags those paragraphs. To make one smaller, add paragraph breaks in Word and reconvert.

### Workbench naming convention

Generated names start with the object type followed by its purpose in PascalCase. For example, the application fixture places the full name field at `sfApplication.sfBody.sfPersonalDetails.fldFullName`. Its XML binding stays `$record.FullName`.

| Object | Example |
| --- | --- |
| Subform or repeat | `sfPersonalDetails`, `sfLines` |
| Heading or static text | `txtPersonalDetailsHeading`, `txtEligibilityRequirements` |
| Text field | `fldFullName` |
| Checkbox | `chkAcceptDeclaration` |
| Dropdown or combo | `ddlEmploymentStatus` |
| Date field | `dtDateOfBirth` |
| Table | `tblEmploymentHistory` |
| Header row or data row | `rowEmploymentHeader`, `rowEmploymentRecord` |
| Cell, including a direct text cell | `cellEmployerName` |
| Image | `imgCompanyLogo` |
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

**Upgrading from 9.1** changes automatically generated object paths in both modes. To preserve previous body object names for external scripts, load the saved naming profile with the same grouping and block size. Review unmatched objects and references to master pages and content areas. To keep separate paragraphs and wrappers, clear **Optimise for Workbench** or use `Converter.convert(file, {workbench: false})`. Choosing `textEncoding: 'native-only'` also disables paragraph consolidation and stops export when rich text is required.

### Regression examples

| Generated DOCX | Previous structure | Workbench structure |
| --- | ---: | ---: |
| Application with three sections, three fields and a table | 38 objects | 23 objects |
| Questionnaire with 20 short labels and inputs | 62 objects | 22 objects |
| 300 short compatible paragraphs | 300 text draws | 60 rich-text draws of 5 paragraphs each |

The first two rows count all XFA subforms, fields and draws. The last row counts text draws only. These checks inspect the generated template. They do not measure rendered page counts.

## Preparing a form in Word

Use Word content controls. Set a unique **Tag** in each control’s properties, for example `CustomerName`. For data binding, FormSync uses the tag, then the alias, then a generated source identifier. An untagged date field can therefore appear as `dtStartDate` while retaining a data key such as `$record.Field_B_…`. Give the control a unique Word tag to choose a readable data key. A tag that is unsafe as an XFA name is converted into a safe identifier. Inspect the binding in the object details or downloaded structure report. Renaming an object in FormSync preserves its binding.

| Word source | XFA output | Initial value |
| --- | --- | --- |
| Plain text | textEdit | Current text, or empty for a placeholder |
| Checkbox | checkButton | 1 for checked, 0 for unchecked |
| Dropdown or combo | choiceList | Saved item value, with separate display labels. A combo also accepts typed text. |
| Date picker | dateTimeEdit | ISO date from the Word fullDate attribute |
| Block repeating section with one template item | Flowed subform with unlimited occurrences | A data group per instance |

For example, a field tagged `CustomerName` binds to `$record.CustomerName`. A repeat tagged `Lines` binds to `$record.Lines[*]`. Inside that repeat, `SKU` is relative to each instance. These are generated XFA bindings. The converter does not translate Word custom XML XPath expressions. Repetition is driven by merged data. No add/remove buttons are generated.

Use one paragraph per block input. Caption widths are estimates. Check complex wrapping, font availability and page breaks in the target renderer. Legacy Word form fields and generic rich-text groups are outside this input mapping.

## Strict export and drafts

- Duplicate bindings, invalid dates, ambiguous controls and unsupported repeat structures require review. Use a single template item, with a separate data record for each instance.
- Normal vertical merges use matching cells below the start cell. A populated continuation blocks strict export. A draft appends its content to the starting cell.
- Multi-section facing pages use separate duplex page sets in drafts. Section parity may differ from Word, so strict export remains blocked. Verify the first, odd and even pages of each section.
- Draft mode keeps the generated XML, field, paragraph and script checks enabled. A successful check does not certify Adobe rendering or full schema compliance.

## Regression tests

From the repository root, run the following local server and open [the test page](http://127.0.0.1:8000/tests/). The test runner needs the application and test page under the same origin.

```sh
python -m http.server 8000 --bind 127.0.0.1
```

Tests generate DOCX packages in memory, run the public converter and check object names, saved profiles, bindings, values, page scripts, table references and strict failures. The image naming check uses sample Word picture metadata without decoding an image. The page sets `document.body.dataset.result` to `passed` or `failed` for automation. Save the ZIP to get matching DOCX and XDP examples. The merge and facing-page examples deliberately use draft mode.

## Adobe acceptance checks

1. Open application.xdp and check that the `sfPersonalDetails` group holds the heading, one instructions object and two fields. Edit a caption, then lengthen the instructions. In long.xdp, open and edit the first, middle and last text blocks. Check response time, text order and page overflow. Save reference PDFs from Word with matching fonts and page settings. Open the XDPs in Designer, inspect bindings, preview the dynamic form, save a copy and reopen it.
2. Check that the checkbox toggles, the dropdown shows Plus and submits P, the date is 2026-01-15, the placeholder starts empty and the locked field stays read-only. Verify the mixed example retains a working page counter.
3. In AEM Forms, render the repeat example with two Lines records containing different SKU values. Verify two independent instances. Check even-page headers and footers using enough content to overflow each section.
4. Print or export **static, flattened PDFs** of the Adobe results. Compare each to its Word reference with the optional local utility.

```sh
python -m pip install PyMuPDF Pillow
python tests/compare_pdf.py word.pdf adobe.pdf comparison
```

The default is a pixel-exact comparison at 144 dpi. The utility reports page count and size mismatches, writes report.json and marks differing pixels in red on each changed page. It exits with code 1 when images differ. Use `--tolerance 8 --limit 0.001` to allow up to 0.1% changed pixels after ignoring differences of at most eight levels per RGB channel. Record thresholds with the results. Review expected differences such as interactive widgets separately. The utility does not render dynamic XFA or test field behaviour.
