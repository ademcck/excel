<div align="center">

# excel

**Reads and writes Excel files (.xlsx) in [Kolay](https://github.com/ademcck/kolaylang), without Excel.**

[Example](examples/report.kly) · [For AI tools](docs/llm.md)

</div>

```
import excel

struct Person { first_name: str, age: int?, joined: date.Date }

let people: List<Person> = excel.read("people.xlsx")?
for p in people { print("{p.first_name}: {p.joined.format("%d.%m.%Y")}") }

excel.write("copy.xlsx", people)?
```

The first row has the names of the columns. `First Name`, `first name` and `FIRST-NAME` all fit the field `first_name`, and columns you do not need are left out.

## Install

```sh
kolay add ademcck/excel --allow files
```

It needs `files` to open and save files, and Kolay 0.11 or newer. A server that only works with files in memory (`excel.from_bytes` and `to_bytes`) can leave `--allow files` out.

## Reading

```
let rows: List<List<str>> = excel.read("a.xlsx")?                    // every row, also the first
let prices: List<Map<str, float>> = excel.read("a.xlsx")?            // by the names in the first row
let part: List<Person> = excel.read("a.xlsx", sheet: "2026", range: "B3")?   // a table that starts in B3
let column: List<float> = excel.read("a.xlsx", range: "C2:C")?       // one column

let file = excel.open("shop.xlsx")?                                  // several sheets
print(file.sheets())
let sales: List<Sale> = file.read("Sales")?
```

A field that may be empty has a type with `?`, or a value of its own such as `count: int = 0`. Anything else that does not fit is an error that names the cell:

```
excel: C7 is "abc", not a number
excel: there is no column for 'price'. Row 1 has 'Name', 'Cost'
```

## Writing

```
excel.write("sales.xlsx", sales, titles: ["amount": "Amount (TL)"], formats: ["amount": "#,##0.00"])?

let mut book = excel.book()                                          // several sheets
book.add("Sales", sales)?
book.add("People", people)?
book.save("report.xlsx")?
let data = book.to_bytes()?                                          // or to send it from a server
```

Rows are structs, maps, tuples or lists. Structs and maps get a bold first row that stays in place while scrolling. Dates become real dates.

**A file that is already there is replaced as a whole.** Colors, formulas and charts in it are lost, so save under another name if you want to keep them.

## What you can rely on

- **Nothing is changed silently.** `1.5` does not become the int `1`, an error such as `#N/A` does not become a number, and a formula without a stored result is reported.
- **Long numbers stay complete.** Excel keeps only 15 digits, so an `int` with more of them, such as the number of a card, is written as a text.
- **Texts stay texts.** `=1+1` or `007` from a user is written as a text and never as a formula or a number.
- **Files from strangers.** A damaged file gives an error, and one that would become huge is refused, see `limit`.

It was compared with openpyxl on more than 800 sheets of 370 files from the tests of Apache POI and pandas. Of dates and clock times in Excel no time zone is known, so they are read as UTC and written as the clock shows them.

## What is not there yet

- Old `.xls`, `.xlsb` and `.ods` files, and files with a password
- Changing a file and keeping everything else in it
- Writing formulas, colors, pictures and charts
- Merged cells: the value is in the first one, the others are empty

## Tests

```sh
cd tests
kolay test main.kly
```

## License

[MIT](LICENSE-MIT) or [Apache 2.0](LICENSE-APACHE), as you like.
