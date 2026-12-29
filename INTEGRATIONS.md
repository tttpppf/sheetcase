# Optional SheetCase skill for Claude Code and Codex

The plugins share one skill that calls the local CLI. They add no hooks or servers. Install the CLI from the root of a trusted v0.1.0 checkout, then choose a plugin below.

```sh
uv tool install --python 3.12 .
sheetcase --version
```

If you have no checkout, the equivalent CLI install from the published tag is `uv tool install --python 3.12 git+https://github.com/tttpppf/sheetcase.git@v0.1.0`. Make sure the assistant's shell can find `sheetcase`.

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

For the GitHub version, replace the first command with `codex plugin marketplace add tttpppf/sheetcase --ref v0.1.0`.

## Check a workbook

Start a new session in the checkout. Use `/sheetcase:check` in Claude Code or `$sheetcase:check` in Codex, followed by this request.

> Check the trusted file examples/miss.xlsx on sheet Quote. Increase each cell in B3:B7 separately by 7. I expect B9 to increase by 7 each time.

The example should fail at B7. For a comparison instead, supply a trusted, known-good reference file with the same sheet, addresses and starting inputs.

The skill defaults to `--redact`. Paths, arguments, status and failing addresses can enter the assistant's context. Detailed output also includes workbook data such as the formula and values. Use the CLI directly outside the assistant for sensitive inputs.

See [Claude Code marketplaces](https://code.claude.com/docs/en/plugin-marketplaces) and [Codex plugin packaging](https://developers.openai.com/plugins/build/plugins).
