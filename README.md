# SheetCase

**Both quotes say $420. Which one drops the next $7?**

[Try it in your browser](https://tttpppf.github.io/sheetcase/) · [Install the agent skill](INTEGRATIONS.md) · [Run in CI](#github-action)

SheetCase tests a number in an XLSX file by changing each intended input separately. Specify what the output should do, or compare it with a trusted reference workbook. The original files stay unchanged. For small trusted workbooks only.

The example quote has five charges in B3 through B7. The last one is zero. A formula that stops at B6 gives the correct starting total. Editing B7 exposes the missing row.

| File | Original total | After B7 changes from 0 to 7 | Failing edits |
|---|---:|---:|---:|
| [Correct sum](examples/ok.xlsx) | 420 | 427 | 0 of 5 |
| [Missing last row](examples/miss.xlsx) | 420 | 420 | 1 of 5 |
| [Pasted total](examples/fixed-number.xlsx) | 420 | 420 | 5 of 5 |

## Quick start

With [uv](https://docs.astral.sh/uv/) and Git, install the CLI and fetch the examples.

```sh
uv tool install --python 3.12 git+https://github.com/tttpppf/sheetcase.git@v0.1.0
git clone --depth 1 --branch v0.1.0 https://github.com/tttpppf/sheetcase.git
cd sheetcase
sheetcase examples/ok.xlsx --sheet Quote --inputs B3:B7 --output B9 --step 7 --expect-change 7
```

Next, run the intentionally broken example. This command should exit 1.

```sh
sheetcase examples/miss.xlsx --sheet Quote --inputs B3:B7 --output B9 --step 7 --expect-change 7 --redact
```

```json
{"status":"fail","edits":5,"failures":[{"input":"B7"}]}
```

To run directly from a checkout without a global install, replace `sheetcase` with `uv run --locked --python 3.12 sheetcase`. The [release page](https://github.com/tttpppf/sheetcase/releases/tag/v0.1.0) also has a Python wheel. The CLI supports Python 3.12 and 3.13.

## Choose an independent rule

- **Expected change.** Give the intended inputs from the business rule, including any cells the formula may have omitted. Each edit starts from the original sheet. A constant error in the starting value can escape a delta check. Check the starting value separately.
- **Reference.** Replace `--expect-change 7` with `--reference examples/ok.xlsx`. The reference and candidate must share a sheet name, addresses and the selected starting inputs. SheetCase compares the baseline and each edited output. An input of `null` in the failures list identifies the baseline. A flawed reference can give misleading results.
- **Tolerance.** The default `--tol 0.0000001` is an absolute tolerance. Specify a nonzero step meaningful for the model. For percentage cells use the underlying decimal.

| Exit | Meaning |
|---|---|
| 0 | All requested checks passed for these inputs and this step. |
| 1 | At least one numeric mismatch. |
| 2 | Invalid arguments, unsupported workbook or inconclusive calculation. |

Parsed checks print a JSON object. CLI usage errors go to stderr. Treat unexpected exits, missing JSON and crashes as inconclusive. Without `--redact`, output can contain sheet names, formulas and values. Redacted results still identify failing addresses and counts. Keep filenames and command arguments appropriate for the environment.

## GitHub Action

After checking out the repository containing your trusted workbook, add this step to a Linux job. Substitute the path and rule for your export. Pin the action to the reviewed release commit in production.

```yaml
- name: Check quote totals
  uses: tttpppf/sheetcase@v0.1.0
  with:
    file: examples/ok.xlsx
    sheet: Quote
    inputs: B3:B7
    output: B9
    step: "7"
    expect-change: "7"
```

Alternatively, supply `reference` instead of `expect-change`. The optional `tolerance` is absolute. The action installs uv and uses the locked Python dependencies. It runs on your runner and prints redacted results. Mismatches and inconclusive checks fail the step. CI logs may expose action inputs. Do not run on files from untrusted submissions.

## Agents and MCP

[Claude Code and Codex installation instructions](INTEGRATIONS.md) cover the shared skill. In Claude Code you can install it with `/plugin install sheetcase --marketplace tttpppf/sheetcase`. Both plugins include a local Python 3.10+ checker that uses only the standard library and always redacts workbook amounts and formulas. It evaluates a numeric subset of the CLI’s supported formulas without Formualizer. No hooks run automatically.

For an MCP client, start the optional local stdio server from this checkout.

```sh
uv run --locked --python 3.12 --extra mcp python -m sheetcase.mcp examples/miss.xlsx --sheet Quote
```

The server reads the selected sheet once at startup. Restart to load edits. The single tool `check_delta` takes `inputs`, `output`, `step`, `expect_change` and optional `tol`. A client can ask about any cells on that sheet. Results omit amounts, but repeated queries can reveal information. Connect only a trusted client and workbook. No network listener is started.

## Limits and privacy

- The browser check handles one worksheet and a numeric total or a single SUM range of numeric literals. It reads files in the tab, has no analytics, and sends no worksheet data to a server. [Find a missing row](https://tttpppf.github.io/sheetcase/guides/missing-row.html) or [detect a hardcoded total](https://tttpppf.github.io/sheetcase/guides/hardcoded-total.html).
- The CLI reads a sheet with [openpyxl](https://openpyxl.readthedocs.io/) and recalculates using [Formualizer](https://pypi.org/project/formualizer/). It supports simple same-sheet arithmetic and a subset of SUM, MAX, MIN, ROUND and ROUNDUP formulas. It ignores cached totals. Any unsupported cell in the selected sheet can block a check. Use Excel to verify production behavior. A pass covers only the cases you ran.
- Use trusted XLSX files of up to 5 MB compressed and 20 MB declared uncompressed. The CLI accepts a sheet bounding box of up to 30,000 cells within A1 through IV10000, up to 100 populated numeric inputs and one separate numeric output. Formula ranges are limited to 10,000 cells each.
- Macros, external links, dates, names, cross-sheet references, arrays and full Excel compatibility are outside scope. Limits and format checks do not isolate untrusted workbooks.
- The CLI processes files locally. A terminal, agent or CI host can retain inputs and output in its own logs. [Share feedback](https://github.com/tttpppf/sheetcase/issues/new?template=usage.md) with invented values only. Issues are public.

## Development

```sh
uv sync --locked --python 3.12.16 --extra mcp
uv run --locked --extra mcp ruff check src tests
uv run --locked --extra mcp ruff format --check src tests
uv run --locked --extra mcp python -m unittest discover -s tests -v
uv build --no-sources
```

[MIT license](LICENSE).
