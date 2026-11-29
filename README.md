# tse - terminal spreadsheet editor

tse (terminal spreadsheet editor) is a spreadsheet for the terminal that is
mostly compatible with xlsx files.

```
tse budget.xlsx          # open a workbook
tse new.xlsx             # start a new one (created on first Ctrl+S)
tse data.csv             # CSV/TSV work too
tse --vi budget.xlsx     # vi-style keys
```

## About

- Should be compatible with most excel workbooks
- vi style keybindings (optional).
- Undo-tree style undo
- Runs VBA macros and VBA functions from `.xlsm` files (sandboxed; see [docs/macros.md](docs/macros.md))
- Reasonably fast
- Runs in the terminal

## Screenshot

![Demo image so there is a picture of the app](screenshots/table.webp)

## License

[Mozilla Public License 2.0](LICENSE)
