---
name: arabic-xlsx
description: >
  Arabic RTL Excel workbooks done right: per-sheet rightToLeft view,
  readingOrder for Arabic/mixed/number cells, Arabic-capable fonts, western
  digits kept as-is, charts handled in reverse, and a pre-delivery audit
  (XML scan for _xlfn/modern functions and #REF!/#NAME?, recalculation to
  zero errors, visual preview, and opening the file in real Excel). Use for
  any .xlsx with Arabic content, Arabic sheet names, grades/skills analysis,
  or WhatsApp-link formulas.
license: MIT
---

# Arabic RTL Excel

Rules for building and editing Arabic `.xlsx` workbooks that open cleanly in
real Excel (tested against Excel 2021) with correct right-to-left layout.
Combine with your general spreadsheet rules: live formulas, never hardcoded
results, and zero formula errors before delivery. This skill adds the
Arabic/RTL layer.

One warning up front: never diagnose a formula error as "old Excel" before
checking the function era and the `_xlfn.` prefix (see the audit below).
Excel 2021 is not old; programmatically written post-2007 functions are the
usual culprit.

## Sheet direction: one flag per sheet

- RTL is a **per-sheet view flag**, not a workbook setting. In XlsxWriter:
  `ws.right_to_left()`; in openpyxl: `ws.sheet_view.rightToLeft = True`.
  Set it on **every** sheet, including settings/helper/hidden sheets.
  Forgetting the fourth sheet is the classic mistake; loop over all sheets,
  never set them one by one from memory.
- With the flag on, Excel mirrors the grid: column A sits on the **right**,
  and the first logical column appears rightmost. That is the whole point.
- **Never reverse column order by hand** to fake RTL. Flag + reversed data =
  double reversal: the table reads backwards and formulas/lookups break.
  Write data in logical order (first column = A) and let the flag mirror it.
- When editing an existing Arabic file, check each sheet's flag before
  touching layout; a sheet that "looks LTR" usually just lost its flag.
- Print setup follows the view: verify print preview direction in the visual
  check, and set orientation/fit-to-page as the task needs.

## Cell reading order and alignment

- `readingOrder=2` = RTL paragraph order for Arabic text cells;
  `readingOrder=1` = LTR for pure numbers, codes, phone numbers, URLs;
  unset = Excel guesses from the first strong character — fine for plain
  Arabic, risky for mixed text starting with a number or Latin word.
- Set reading order explicitly on mixed Arabic+Latin cells, cells starting
  with digits (e.g. a Hijri year followed by Arabic text), and any cell whose
  visual order was wrong in preview.
- Do not force right alignment on everything to compensate. In an RTL sheet,
  default alignment already starts from the right. Use alignment for real
  layout (centered headers/grades), reading order for text order.
- Numbers, percentages and dates are weak-direction characters: their cell
  reading order and number format decide how `85%` or a date sits next to
  Arabic. Preview mixed rows, do not assume.

## Fonts and digits

- Unlike Word, an `.xlsx` font has **no separate complex-script (cs) font
  slot** — one font name serves Latin and Arabic. Pick a font with good
  Arabic coverage and set it everywhere: Arial is a safe default;
  Traditional Arabic / Sakkal Majalla suit formal documents. A Latin-only
  display font makes Arabic fall back unpredictably.
- Keep the digit system the document already uses. In most Saudi school and
  office files that means western digits (0-9) for grades, percents, phone
  numbers and years — do not silently convert to Arabic-Indic digits
  (٠١٢٣), and do not silently convert the other way either.
- Percent cells: store fractions (`0.85`) with format `0%`/`0.0%`; storing
  `85` renders `8500%`. Check the rendered value in preview, not the raw.
- Phone numbers and IDs are text, not numbers: store as strings so leading
  zeros survive, with LTR reading order.

## Mixed text and formulas that build text

- Concatenated Arabic in formulas (`="الطالب "&A2&" درجته "&B2`) renders in
  logical order; Excel's bidi handling usually displays it correctly, but
  trailing punctuation, `%`, parentheses and Latin words jump sides. Build
  one sample, preview it, then fill the column.
- **WhatsApp links**: never use `ENCODEURL` (post-2007, `#NAME?` risk, see
  audit). URL-encode manually with nested `SUBSTITUTE` (space, newline,
  `%`; Arabic text passes through as UTF-8 in the `https://wa.me/...?text=`
  link). Test one real number and confirm the full Arabic message and the
  `%` sign arrive intact.
- Arabic sheet names in cross-sheet formulas must be quoted:
  `='تحليل المهارات'!B5`. Unquoted Arabic names fail just like spaced names.

## Choosing a writing library: test in real Excel

- Some library/version combinations produce workbooks that LibreOffice opens
  happily but real Excel flags with a repair prompt («واجهنا مشكلة مع بعض
  المحتوى» / "We found a problem with some content"), even for a tiny file
  with no Arabic and no chart. This has been observed in the wild; the exact
  trigger varies by library and version.
- Rule: whatever library writes the file, **open the result in real Excel
  (the version your users run) before trusting it on a deliverable**. A
  LibreOffice preview is not proof. If Excel asks to repair, switch the
  writing library (for new files, XlsxWriter is a solid default; it cannot
  edit existing files) and re-test with a minimal file to isolate the cause.
- For edits to existing workbooks, work on a copy, keep the original
  untouched, and verify the edited copy opens clean before delivery.

## Charts: the reverse rule

- Charts have **no RTL mirror flag**. Category axis order, legend order and
  data labels follow the data as stored, even on an RTL sheet.
- To make a column chart read right-to-left for Arabic categories, reverse
  the category axis (`scaling.orientation = "maxMin"` in openpyxl terms, or
  the equivalent "categories in reverse order" option), keep the category
  axis at the bottom (`crosses="autoZero"` — `crosses="max"` hangs the bars
  from the top), and put the value axis on the right (`axPos="r"`). Do not
  reverse the sheet's data table itself to fix a chart.
- Excel is stricter than LibreOffice about chart XML: text categories must
  be stored as `<cat><strRef>`, not `<numRef>` over text cells, and both
  axes at `axPos="l"` can trigger the repair prompt. Inspect
  `xl/charts/chart*.xml` before delivery, and confirm the chart once in real
  Excel.
- Arabic chart titles/axis titles: set an Arabic-capable font on title,
  legend and tick labels explicitly; defaults may fall back badly.
- If a native chart keeps tripping the repair prompt on your users' Excel,
  ship in-cell data bars / conditional formatting or an embedded chart image
  instead, and say so.

## Pre-delivery audit (mandatory for Arabic files)

Run all of these before calling an Arabic workbook done:

1. **Direction audit**: every sheet has the right-to-left flag set (read the
   file back and assert it per sheet, hidden sheets included).
   `scripts/audit_arabic_xlsx.py` in this repo does this plus step 2.
2. **XML scan**: unzip-scan the workbook XML for `_xlfn`, modern function
   names (`XLOOKUP`, `FILTER`, `TEXTJOIN`, `ENCODEURL`, `IFS`, `MAXIFS`…)
   and literal `#REF!`/`#NAME?`. Post-2007 functions written
   programmatically need the `_xlfn.` prefix in the XML or Excel 2021 shows
   `#NAME?`; prefer pre-2007 equivalents (`INDEX`/`MATCH`, `SUMIFS`,
   `IFERROR`, manual `SUBSTITUTE` encoding) over prefixed modern ones.
3. **Recalculate to zero errors — on a copy**: recalculating through
   LibreOffice re-saves the file, and a LibreOffice-resaved workbook can
   itself trip Excel's repair prompt. Recalc a throwaway copy for the error
   check; deliver the original. Excel computes formulas on open anyway.
   Spot-check 2-3 computed values by hand; recalc proves evaluation, not
   correctness.
4. **Visual preview**: convert to PDF/PNG and look at every sheet: first
   column on the right, headers/grades aligned, mixed Arabic/Latin/number
   rows in the right order, percents sane, no clipped Arabic text, chart
   categories reading the intended way.
5. **Real Excel open test**: open the final file in the Excel version your
   users run. No repair prompt, no `#NAME?`. When in doubt, the older
   function and the simpler file win.
6. **Existing-file edits**: match the file's existing fonts/colors/
   input-cell conventions, and never save a `data_only=True` openpyxl load
   (it destroys every formula permanently).

## Defaults worth keeping

- Settings (thresholds, constants) live in a settings sheet/cells, not
  buried inside formulas.
- Report plainly what was checked (direction, errors, preview, real-Excel
  open) and anything skipped.
