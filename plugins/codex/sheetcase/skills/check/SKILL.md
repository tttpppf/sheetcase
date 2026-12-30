---
name: check
description: Test how an XLSX total responds to individual input changes when the user specifies an expected change or a trusted reference workbook.
---

Run a check only when requested. Use only the small, trusted local XLSX files the user named. The bundled Python script reads the workbook and returns a redacted report. Keep workbook contents out of the conversation.

1. Ask for any missing parameters. You need the workbook, sheet name, numeric input range, separate output cell, nonzero step and one independent rule. The rule is either the expected output change per edit or a reference workbook with matching sheet, addresses and starting inputs. Never infer it from the formula under test.
2. Run the bundled `scripts/check.py` once with the existing Python 3 interpreter. Issue only the single Python command. Do not append an exit-code probe, pipe or any other shell command. Resolve the script relative to this skill's SKILL.md, never the working directory. Use absolute local paths, uppercase A1 addresses and separate, safely quoted arguments. Substitute the actual script and workbook paths in the example below. To test whether adding 7 to each input independently raises B9 by 7, run

   ```sh
   python3 -I -B -S "/absolute/path/to/this/skill/scripts/check.py" '/path/to/quote.xlsx' --sheet 'Quote' --inputs 'B3:B7' --output 'B9' --step 7 --expect-change 7
   ```

   For a reference test, replace `--expect-change 7` with `--reference '/path/to/approved.xlsx'`. Use `--tol` only for a user-specified absolute tolerance. If the interpreter or script is unavailable, stop and say the check could not run.
3. Report the rule, status, edit count and failing addresses. A null input indicates a baseline mismatch. Use the JSON status. A `pass` covers only the specified edits. A `fail` report with exit 1 is a mismatch. Treat missing JSON and unexpected errors as inconclusive. Do not read the files separately or retry with different parameters.
