# SheetCase

An Excel total can look right when the last charge is zero, even if the formula omits that row. SheetCase changes each intended input separately in memory, recalculates the output and reports which edits disagree with your rule.

## Requirements

Use a local session with Python 3.10 or later and access to the workbooks. SheetCase runs the included `skills/check/scripts/check.py` in isolated mode on request. It uses only Python’s standard library. It has no package dependencies, setup commands, hooks, network calls or background processes.

## Three checks to try

These examples use the sample workbooks in the SheetCase repository. Substitute your own paths and supply the expected behavior independently of the formula you are testing.

1. **Find a missing charge.** “/sheetcase:check Use examples/miss.xlsx, sheet Quote. Add 7 to each cell in B3:B7 separately. B9 should rise by 7 each time.” Only B7 fails.
2. **Verify the correction.** “/sheetcase:check Use examples/ok.xlsx, sheet Quote. Add 7 to each cell in B3:B7 separately. B9 should rise by 7 each time.” All five edits pass.
3. **Compare two exports.** “/sheetcase:check Compare examples/fixed-number.xlsx with the approved reference examples/ok.xlsx. Use sheet Quote, inputs B3:B7, step 7 and output B9.” The starting totals agree. All five edits fail.

## Data and limits

The checker reads the named workbook and optional reference locally. It leaves both files unchanged. The assistant can see your prompt, paths, test parameters, status, counts and failing addresses. Reports omit workbook amounts and formulas. Your client or organization may retain prompts and logs.

Use small, trusted XLSX files up to 5 MB each, with up to 100 numeric inputs and one separate output. The checker supports numeric literals, same-sheet arithmetic and a subset of SUM, MIN, MAX, ROUND and ROUNDUP. It ignores cached totals. Unsupported calculations are inconclusive. A pass covers only the specified edits. Confirm production results in Excel.
