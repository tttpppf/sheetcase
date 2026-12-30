# Optional SheetCase skill for Claude Code and Codex

The plugins share a self-contained workbook checker. Use a local session with Python 3.10 or later and access to the workbooks. The script runs only on request and uses the Python standard library. It needs no SheetCase CLI, hooks or servers.

## Claude Code

From the checkout root, run in a terminal.

```sh
claude plugin marketplace add "$PWD"
claude plugin install sheetcase@sheetcase-tools
```

Alternatively, install the current GitHub marketplace version in Claude Code with `/plugin install sheetcase --marketplace tttpppf/sheetcase`.

## Codex

From the checkout root, run in a terminal.

```sh
codex plugin marketplace add "$PWD"
codex plugin add sheetcase@sheetcase-tools
```

For the GitHub version, replace the first command with `codex plugin marketplace add tttpppf/sheetcase`.

## Check a workbook

Start a new session in the checkout. Use `/sheetcase:check` in Claude Code or `$sheetcase:check` in Codex, followed by this request.

> Check the trusted file examples/miss.xlsx on sheet Quote. Increase each cell in B3:B7 separately by 7. I expect B9 to increase by 7 each time.

The example should fail at B7. For a comparison instead, supply a trusted, known-good reference file with the same sheet, addresses and starting inputs.

The skill always returns redacted results. Paths, arguments, status and failing addresses can enter the assistant's context. For detailed amounts or formulas, run the standalone CLI outside the assistant.

See [Claude Code marketplaces](https://code.claude.com/docs/en/plugin-marketplaces) and [Codex plugin packaging](https://developers.openai.com/plugins/build/plugins).
