# Optional SheetCase skill for Claude Code and Codex

Choose Claude to review a formula or results you supply in chat. Choose Codex to test a local XLSX file directly. For either check, supply an independent rule for changing one input at a time from the original starting state.

## Claude Code formula review

From the checkout root, run in a terminal.

```sh
claude plugin marketplace add "$PWD"
claude plugin install sheetcase@sheetcase-tools
```

Alternatively, install the current GitHub marketplace version in Claude Code with `/plugin install sheetcase --marketplace tttpppf/sheetcase`.

Start a new session and try this prompt.

> /sheetcase:check B9 is =SUM(B3:B6). Adding 7 to each numeric input in B3:B7 separately should raise B9 by 7.

The prediction is that only B7 misses the rule. This skill uses the information visible in the conversation. It does not open files or run calculations in Excel. Paste only the relevant formulas or observed changes, using synthetic amounts where possible.

## Codex workbook check

Use a local session with Python 3.10 or later. The bundled script uses only the standard library and requires no separate SheetCase installation.

From the checkout root, run in a terminal.

```sh
codex plugin marketplace add "$PWD"
codex plugin add sheetcase@sheetcase-tools
```

For the GitHub version, replace the first command with `codex plugin marketplace add tttpppf/sheetcase`.

Start a new session in the checkout and try this prompt.

> $sheetcase:check Check the trusted file examples/miss.xlsx on sheet Quote. Increase each cell in B3:B7 separately by 7. I expect B9 to increase by 7 each time.

The example should fail at B7. For a comparison instead, supply a trusted, known-good reference file with the same sheet, addresses and starting inputs.

The Codex checker always returns redacted results. Paths, arguments, status and failing addresses can enter the assistant's context. For detailed amounts or formulas, run the standalone CLI outside the assistant.

See [Claude Code marketplaces](https://code.claude.com/docs/en/plugin-marketplaces) and [Codex plugin packaging](https://developers.openai.com/plugins/build/plugins).
