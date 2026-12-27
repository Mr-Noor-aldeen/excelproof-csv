# CSV that survives Excel

> Part of a set of thirty-six small tools for spreadsheet files: https://mr-noor-aldeen.github.io/csv-tools/

Excel opens a CSV and quietly changes it. ZIP codes lose the leading zero. An 18-digit invoice number turns into `1.23E+18`. `05/01/2026` becomes a date in a format you did not choose. On a machine with a different regional setting, a comma file lands in one column and accented letters turn into question marks.

This page gives the file back in a form Excel reads correctly, without touching the values.

https://mr-noor-aldeen.github.io/excelproof-csv/

Part of a set of thirty-six small tools for spreadsheet files: https://mr-noor-aldeen.github.io/csv-tools/

## What it does

- Reads comma, semicolon, tab and pipe files, including quoted fields with commas and line breaks inside them.
- Looks at every column and works out which ones Excel would damage: leading zeros, numbers longer than Excel's 15 significant digits, phone numbers, date-shaped text, times, values that start with `=` or `@`, and values with stray spaces.
- Writes those cells as `="0123"`, the one form Excel reads back as exactly that text.
- Adds a byte order mark so accented letters stay readable.
- Lets you pick a comma file (US, UK) or a semicolon file (European Excel), or write the file back untouched.
- Shows what it will change before you download, and lets you untick any column.

It does not clean your data. If a value is wrong in the source, it is still wrong here. That is a different job.

## Why `="..."` and not an apostrophe

Excel treats a cell starting with `=` as a formula. `="0123"` evaluates to the text `0123`, which is what a CSV reader would have shown you. An apostrophe also forces text, but the apostrophe is stored in the cell and shows up in every later export, so the value gets dirtier each time it makes a round trip.

## No network calls

One HTML page, two scripts, no dependencies. Open `index.html` from disk and it works with no connection at all. Nothing is uploaded anywhere.

## Checks

```
node test.js
```

Twenty-nine checks over the parser, the column analysis and the writer, including a round trip that protects every cell and reads it back to the original value.
