# FormSync 8.9

Open **FormSync.html** in a modern browser, choose a DOCX, convert it and save the XDP. The converter runs locally. The HTML file contains the application and its ZIP reader. The separate docx-compare.html tool compares Word documents.

## Preparing a form in Word

Use Word content controls. Set a unique **Tag** in each control’s properties, for example `CustomerName`. An alias is used when the tag is empty, then a source identifier. A tag that is unsafe as an XFA name is converted into a safe identifier. Inspect the binding in the object details or downloaded structure report. Renaming an object in FormSync preserves its binding.

| Word source | XFA output | Initial value |
| --- | --- | --- |
| Plain text | textEdit | Current text, or empty for a placeholder |
| Checkbox | checkButton | 1 for checked, 0 for unchecked |
| Dropdown or combo | choiceList | Saved item value, with separate display labels. A combo also accepts typed text. |
| Date picker | dateTimeEdit | ISO date from the Word fullDate attribute |
| Block repeating section with one template item | Flowed subform with unlimited occurrences | A data group per instance |

For example, a field tagged `CustomerName` binds to `$record.CustomerName`. A repeat tagged `Lines` binds to `$record.Lines[*]`. Inside that repeat, `SKU` is relative to each instance. These are generated XFA bindings. The converter does not translate Word custom XML XPath expressions. Repetition is driven by merged data. No add/remove buttons are generated.

Use one paragraph per block input. Short labels share a row with their controls when space permits. Widths are estimates. Check complex wrapping, font availability and page breaks in the target renderer. Legacy Word form fields and generic rich-text groups are outside this input mapping.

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

Tests generate DOCX packages in memory, run the public converter, assert the expected XDP elements and values, and verify strict failures. The page sets `document.body.dataset.result` to `passed` or `failed` for automation. Save the ZIP to get matching DOCX and XDP examples. The merge and facing-page examples deliberately use draft mode.

## Adobe acceptance checks

1. Save reference PDFs from Word with matching fonts and page settings. Open the XDPs in Designer, inspect bindings, preview the dynamic form, save a copy and reopen it.
2. Check that the checkbox toggles, the dropdown shows Plus and submits P, the date is 2026-01-15, the placeholder starts empty and the locked field stays read-only. Verify the mixed example retains a working page counter.
3. In AEM Forms, render the repeat example with two Lines records containing different SKU values. Verify two independent instances. Check even-page headers and footers using enough content to overflow each section.
4. Print or export **static, flattened PDFs** of the Adobe results. Compare each to its Word reference with the optional local utility.

```sh
python -m pip install PyMuPDF Pillow
python tests/compare_pdf.py word.pdf adobe.pdf comparison
```

The default is a pixel-exact comparison at 144 dpi. The utility reports page count and size mismatches, writes report.json and marks differing pixels in red on each changed page. It exits with code 1 when images differ. Use `--tolerance 8 --limit 0.001` to allow up to 0.1% changed pixels after ignoring differences of at most eight levels per RGB channel. Record thresholds with the results. Review expected differences such as interactive widgets separately. The utility does not render dynamic XFA or test field behaviour.
