# SheetCase

A quote can show the right total while the last charge is zero. What happens when that charge changes? SheetCase traces how each intended input affects a spreadsheet total. It can find a missing row, a double count or a sign error without needing the original amounts.

## Try a check

1. **Missing charge.** “/sheetcase:check B9 is =SUM(B3:B6). Each numeric input in B3:B7 should raise B9 by 7 when I add 7 to that input alone.” B7 contributes zero.
2. **Overlapping ranges.** “/sheetcase:check D8 is =SUM(D2:D4)+SUM(D4:D6). For each numeric input D2:D6, subtracting 3 from that cell alone should reduce D8 by 3.” D4 reduces the total by 6.
3. **Reported results.** “/sheetcase:check I reset after each edit. Adding 5 to C2, C3 and C4 separately should raise C6 by 5 each time. I observed changes of 5, 0 and 5 respectively.” Only C3 misses the rule.

## Scope and privacy

Provide a short formula and any relevant intermediate formulas, or changes you observed. Give the intended inputs independently of the formula. Use synthetic amounts and omit confidential details. Anything you share is visible in the conversation.

This skill works entirely in the conversation. It opens no files, calls no tools and makes no changes. Formula predictions can differ from spreadsheet results. Verify important findings on a copy of the workbook.
