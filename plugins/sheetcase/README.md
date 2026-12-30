# SheetCase

Check how an Excel total changes when you edit one input at a time. SheetCase can find a missing row even when its current value is zero. It can also compare a generated workbook with a known-good reference. Each edit runs in memory and leaves the files unchanged.

## Before you start

Use a local Claude Code session with the SheetCase CLI on its PATH. The skill calls that executable, so a web chat without access to the program and your local files cannot run it. Install the [pinned CLI](https://github.com/tttpppf/sheetcase/tree/v0.1.0#quick-start) with Git and [uv](https://docs.astral.sh/uv/).

```sh
uv tool install --python 3.12 git+https://github.com/tttpppf/sheetcase.git@v0.1.0
sheetcase --version
```

## Example

Open a checkout of [the examples](https://github.com/tttpppf/sheetcase/tree/v0.1.0/examples). From the repository root, ask Claude Code to run this check.

> /sheetcase:check Use examples/miss.xlsx, sheet Quote. Add 7 to each cell in B3:B7 separately. B9 should increase by 7 each time.

Five edits run. Only B7 fails. Repeat with examples/ok.xlsx and all five should pass. Choose the intended inputs from the business rule. Reading only the existing formula can leave out the very row you want to test.

## Limits and privacy

Use small, trusted XLSX files. The CLI supports selected same-sheet formulas and uses Formualizer. Verify production calculations in Excel. A passing result covers only the specified edits.

The skill asks the local CLI for redacted results by default. The assistant can see your prompt, file paths, cell addresses, test parameters, outcome and failing addresses. Detailed output can include amounts and formulas if you request it. The checker does not upload or persist your workbook. Your agent, shell or organization may retain context and logs. Keep sensitive data out of prompts and [public issues](https://github.com/tttpppf/sheetcase/issues).

[MIT license](https://github.com/tttpppf/sheetcase/blob/v0.1.0/LICENSE).
