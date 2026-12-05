# contrib

Extra scripts that work with tse but aren't part of it. They're meant to be run with `:pipe`.

## table2img

Turns a table into a presentable image and copies it to the clipboard. By default the image is an
SVG with the text drawn as vector outlines, so it can be resized without blurring and looks the same
where the font isn't installed. Use `--png` for apps that won't paste SVG. It reads TSV or CSV from
stdin, which is what `:pipe` sends for a selected range:

```
:pipe -s contrib/table2img                # select the range first; -s skips the "press Enter"
:pipe -s contrib/table2img --png --dark   # a 3× PNG, dark theme
```

It also works outside tse: `table2img data.csv -o table.pdf -n`.

Needs `python-cairo`, `python-gobject` and `pango`, plus `wl-clipboard` (Wayland) or `xclip` (X11).

### Marking up the table

Put a column of markers to the left of the table and include it in the selection. Each marker says
what its row is (leave it empty for an ordinary row):

| marker     | row                                                                        |
|------------|----------------------------------------------------------------------------|
| `title`    | the title (its cells are joined)                                           |
| `subtitle` | a smaller line under the title                                             |
| `group`    | labels over groups of columns: a label also covers the empty cells after it, neighbouring cells with the same label merge, and `-` ends a group. Several group rows stack. |
| `header`   | the column headings (without one, the first row is the header)             |
| `section`  | a heading row inside the body                                              |
| `total`    | bold, with a rule above                                                    |
| `bold`     | an emphasised row                                                          |
| `note`     | a line under the table (also `source`, `footnote`)                         |
| `align`    | `l`/`c`/`r` per column, overriding the automatic choice                    |
| `skip`     | not drawn                                                                  |

```
title     Regional sales, 2026
subtitle  Thousands of USD
group               H1              H2              -
header    Region    Q1      Q2      Q3      Q4      Growth
section   Americas
          North     1,204   1,310   1,402   1,588   31.9%
total     Total     4,772   4,176   5,299   4,988   4.5%
note      Source: internal ledger
```

The marker column is recognised when every non-empty cell in it is a marker word; use `--markers` or
`--no-markers` to decide yourself. Numeric columns are right-aligned automatically. See
`table2img --help` for the rest (`--title`, `--zebra`, `--transparent`, `--font`, `--size`,
`-o file.svg|png|pdf`, …).

## xldiff

Shows what changed between two versions of a workbook, cell by cell:

```
:pipe -x contrib/xldiff          # unsaved changes: the workbook in tse against the saved file
:pipe -x contrib/xldiff --git    # the workbook in tse against the last commit (--rev REV for another)
:pipe contrib/xldiff             # the saved file against the last commit
xldiff old.xlsx new.xlsx
xldiff book.xlsx                 # against its last commit
```

```
Data
  + column B  (1 cell)
      B1   "Code"
  ~ C3   30 → 35  (was B3)
  + row 4  (4 cells)
      A4   "Central"
      ...
  - row 5  (4 cells)
      ...
  = 4 formula results changed (--results lists them)

Overview  (renamed from Summary)
  ~ B2   0.05 → 0.06
```

It lines the sheets up first, so an inserted row is reported once rather than as every cell below
it changing, and formulas are compared after following the moves: `=A5` becoming `=A6` because a row
went in above isn't a change, but a range that now covers different cells is. It also reports
inserted, deleted, renamed and reordered sheets and changed defined names. Formula results that
changed only because their inputs did are counted; `-r` lists them. Formatting, comments, tables and
charts aren't compared. `--sheet "$TSE_SHEET"` limits it to the current sheet.

To use it for `git diff` and `git log -p`:

```
git config diff.xlsx.command /path/to/contrib/xldiff
echo '*.xlsx diff=xlsx' >> .gitattributes
```

Needs `python-openpyxl` and tse's `termse` package (found automatically when run from the source
tree). The output goes through `$PAGER` (`less`) when it's a terminal; `--no-pager` turns that off.
