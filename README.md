# ExcelFlow

Merge flat Excel exports into one filterable workbook. ExcelFlow matches columns by header even when different branches export them in a different order. It runs locally with Python 3.10+ and openpyxl. Excel is optional.

[Инструкция на русском](START_RU.md)

## Try the sample

Run from the project directory in a terminal. On Windows you can use `py` in place of `python`.

```sh
python -m pip install -r requirements.txt
python excelflow.py examples/north.xlsx examples/south.xlsx --dedupe -o result.xlsx
```

Open **Data** to see orders A01, A02 and A03. Compare with [the reference workbook](examples/expected.xlsx). **Audit** accounts for each source row after the header.

| Source | Rows read | Blank | Duplicates removed | Kept |
| --- | ---: | ---: | ---: | ---: |
| north.xlsx | 3 | 1 | 0 | 2 |
| south.xlsx | 2 | 0 | 1 | 1 |

## Use your own reports

```sh
python excelflow.py "April sales.xlsx" "May sales.xlsx" --sheet Orders -o spring.xlsx
```

- Supply one or more trusted .xlsx files. The first worksheet is selected unless you specify a common sheet name.
- Row 1 must contain unique text headers. Names are case-sensitive and must match across files after trimming. The first input determines output order.
- Leading and trailing whitespace is removed from all text, including IDs. Blank rows are skipped.
- Repeated rows are kept by default. Use `--dedupe` only when identical rows represent the same event. The first occurrence wins, comparing every cleaned value and its Python type.
- Choose a fresh output name each time. Existing files are never overwritten.

## Limits

Export formula results as values and resolve Excel errors before merging. Formulas and error cells stop the run. Only cell values are copied. Source styles, custom number formats, charts and macros are discarded. Store zero-padded identifiers as text. Hidden rows are included. The output workbook is built in memory and must fit on one Excel data sheet.

## Development

Run `python -m unittest -v` from the repository root. For changes to merge behavior, include a small synthetic example and a regression test. Avoid sharing real customer data in issues.

Released under the [MIT License](LICENSE).
