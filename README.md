<p align="center"><img src="Resources/logo.svg" width="110" alt="localXL logo"></p>

# localXL

A terminal that sits beside Microsoft Excel on a Mac, and a command, `xl`, that reads and changes the workbook you have open. Use it yourself, or let Claude Code use it while you watch the cells change.

## Install

You need a Mac with Excel and Apple's command line tools (`xcode-select --install`). Claude Code is optional.

```sh
make install      # puts localXL in Applications
make install-cli  # optional: makes xl work in every terminal
```

The first time, macOS asks whether localXL may control Microsoft Excel. Click OK. If you missed it, turn it on in System Settings > Privacy & Security > Automation. macOS may ask again after you rebuild the app.

## The app

localXL opens Excel if needed, sits against its right edge and follows it around. If there isn't enough room, it makes Excel narrower.

| | |
|---|---|
| ⌘L | Start Claude, already told how to use `xl`. It can look at the workbook freely, and asks before changing it. |
| ⌘E | Type the address of the cells selected in Excel, for example `Data!B2:D9 in Budget.xlsx` |
| ⌘B, or drag the window | Let go of Excel, or attach again |
| ⌘\ and ⌘W | Split and close terminals |

## The command

```sh
xl status                          # what is open and selected
xl read Data!A1:D20                # add --formulas, --csv or --json
xl write Data!F1 Total 12.5 '=F2*2'
xl write Data!A1 --csv < table.csv
xl fill Data!D2:D50 '=B2*C2'
xl format Data!A1:D1 --bold on --fill D9EAD3
xl chart Data!A1:B20 --type line --title Sales
xl errors                          # every #REF!, #DIV/0! and so on
xl undo                            # takes back the last write, fill or clear
```

`xl help` lists everything. For an assistant other than Claude, tell it to run `xl guide`.

## Good to know

- **Undo:** Excel's own Undo doesn't cover changes made by scripts. `xl undo` takes back the last 20 writes, fills and clears, but not formatting, charts or new sheets. Keep a copy of important workbooks.
- **Saving:** nothing is saved until you press ⌘S in Excel. Excel refuses to save when a script asks.
- **Privacy:** `xl` works entirely on your Mac. Cells that Claude reads are sent to Anthropic, like anything else in a Claude session. The undo history holds the old and new contents of changed cells, in `~/Library/Application Support/localXL/undo`.
- **While you're typing in a cell,** Excel ignores other programs. Press Return first.
- **Not covered:** pivot tables, macros, array formulas, and deleting rows, columns or sheets.

## Development

`make test` runs the quick tests. `make test-excel` tests against the real Excel in throwaway workbooks. Save your work first, because it checks a case that can crash Excel. `make` builds `build/localXL.dmg`.

MIT license. The terminal is [SwiftTerm](https://github.com/migueldeicaza/SwiftTerm), also MIT. Not made or endorsed by Microsoft or Anthropic.
