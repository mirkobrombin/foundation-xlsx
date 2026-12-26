# xlsx

Reads and writes the workbooks of Excel, LibreOffice and other spreadsheets, `.xlsx` and `.xlsm`.

- `Open` opens a workbook, `Names` returns its sheets, and `Sheet` reads one of them.
- `Value` returns what a cell holds by its name, such as `B3`, `At` by its row and column, and `Each` goes through all
  cells. A value is a text, a number, true or false, a moment, a length of time or a fault such as `#DIV/0!`.
- `Formula` returns the formula of a cell. Cells that share one get their own, with the references moved.
- `NewSheet` begins a sheet. `Set` and `Put` fill its cells, `PutFormula` gives one a formula, and `SetStyle` changes how
  cells look: format, bold, italic, colors, alignment and lines.
- `Merge`, `SetWidth`, `Filter`, `FrozenRows` and `FrozenColumns` arrange a sheet.
- `NewBook` puts sheets together, and `Finish` returns the file, or tells what cannot be written.

Whether a number is a date is known only from its format. Moments have no time zone, as in the workbook. Both ways to
count days, from 1900 and from 1904, are read.

Nothing is calculated here: a formula has the value that some program left there, and programs calculate all of them
anew when they open a workbook that was written here.

A sheet that was read and written again keeps its values, formulas, formats of numbers, widths, merged cells and the
frozen part, but no colors, fonts, charts, pictures or macros. Workbooks with a password and old ones with the ending
`.xls` are refused. A sheet with a million cells takes about four seconds here in each direction.

## Use

```
dependency octets ^0.1.5 registry foundation
dependency xlsx ^0.1.0 registry foundation
```

```foundation
import octets
import xlsx

fn invoice() Result<octets.Octets, xlsx.Error> {
    var sheet = xlsx.NewSheet("Invoice")
    sheet.Set("A1", .Text(words = "Coffee"))
    sheet.Set("B1", .Number(value = 12.5))
    sheet.Set("A2", .Text(words = "Milk"))
    sheet.Set("B2", .Number(value = 3.2))
    sheet.Set("B3", .Number(value = 15.7))
    sheet.PutFormula(2, 1, "SUM(B1:B2)")
    var money = xlsx.PlainStyle()
    money.Format = "#,##0.00"
    sheet.SetStyle("B1:B3", money)
    var book = xlsx.NewBook()
    book.Add(sheet)
    book.Finish()
}

// Prints all cells of the first sheet.
fn show(data octets.Octets) Result<void, xlsx.Error> {
    const file = xlsx.Open(data) else reason {
        return .Err(reason)
    }
    const sheet = file.SheetAt(0) else reason {
        return .Err(reason)
    }
    sheet.Each(fn(row usize, column usize, value xlsx.Value) void {
        print(xlsx.NameOf(row, column) + ": " + xlsx.InWords(value))
    })
    .Ok
}
```

It was compared with openpyxl on 104 workbooks from the tests of calamine, with 19,000 values and 1,958 formulas. All
that it wrote is valid by the schemas of ECMA-376. It was not tried with Excel itself.

## License

MIT OR Apache-2.0.
