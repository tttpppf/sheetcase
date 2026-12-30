# SheetCase

Check whether each intended input changes an Excel total. A missing row can go unnoticed when its starting value is zero. SheetCase changes one input at a time in memory and reports which edits disagree with your rule.

## Requirements

Use a local Claude Code session where a trusted SheetCase CLI is already available on PATH. The skill checks availability with `command -v sheetcase`. If the program is missing, it stops before opening a workbook. The plugin has no setup steps, downloads, network calls, hooks, background jobs or settings changes.

## Three checks to try

These examples assume you already have the sample files in your working directory. For your own files, specify the expected behavior independently of the formula you are testing.

1. **Find a missing charge.** “/sheetcase:check Use examples/miss.xlsx, sheet Quote. Add 7 to each cell in B3:B7 separately. B9 should rise by 7 each time.” Only B7 fails.
2. **Verify the correction.** “/sheetcase:check Use examples/ok.xlsx, sheet Quote. Add 7 to each cell in B3:B7 separately. B9 should rise by 7 each time.” All five edits pass.
3. **Compare two exports.** “/sheetcase:check Compare examples/fixed-number.xlsx with the approved reference examples/ok.xlsx. Use sheet Quote, inputs B3:B7, step 7 and output B9.” The starting totals agree, but all five edits fail.

## Data and limits

The skill runs the existing local `sheetcase` command with `--redact` on the named workbook and optional reference. It leaves those files unchanged. The assistant can see your prompt, paths, test parameters, status, counts and failing cell addresses. The redacted report omits amounts and formulas. Your client or organization may retain prompts and logs.

Use only small, trusted XLSX files. The CLI uses Formualizer for a limited set of same-sheet formulas. A pass covers only the specified edits. Confirm production results in Excel.
