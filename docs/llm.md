# The package `excel` for .xlsx files

For AI tools that write Kolay. Read [Kolay's own page](https://github.com/ademcck/kolaylang/blob/main/docs/llm.md) first. Add the package with `kolay add ademcck/excel --allow files`.

```
import excel

struct Sale { city: str, amount: float, note: str?, day: date.Date }

let sales: List<Sale> = excel.read("sales.xlsx")?                      // the type is written on the left
excel.write("report.xlsx", sales, formats: ["amount": "#,##0.00"])?
```

- The first row that is not empty has the names. Case, spaces, signs and accents do not matter: "Amount (TL)" fits `amount_tl`, not `amount`.
- For `List<List<str>>` and `List<(A, B)>` there are no names, every row counts. Use `range: "A2"` to skip a first row with names.
- An empty cell needs `T?` or a field with a default. For `str` it is `""`.
- In `str` a number is written with a point, a date as `2026-12-28` or `2026-12-28 10:30:00`, a clock time as `10:30:00`, a bool as `true`.
- `List<Map<str, json.Value>>` reads a table of unknown form.
- `write` and `save` replace the whole file. A file cannot be changed in place.

## All functions

```
excel.read<T>(path: str, sheet: str = "", range: str = "") -> List<T>!        // range: "B3:F20", "B:F", "B3:F" or "B3" to the end
excel.write<T>(path: str, rows: List<T>, sheet: str = "Sheet1", titles: Map<str, str> = [:], formats: Map<str, str> = [:]) -> void!
excel.open(path: str, limit: int = 1000000000) -> File!
excel.from_bytes(take data: List<byte>, limit: int = 200000000) -> File!     // an upload on a server
excel.book() -> Book
struct excel.File
    .sheets(self) -> List<str>
    .read<T>(self, sheet: str = "", range: str = "") -> List<T>!
struct excel.Book                                                            // let mut book = excel.book()
    .add<T>(mut self, sheet: str, rows: List<T>, titles: Map<str, str> = [:], formats: Map<str, str> = [:]) -> void!
    .to_bytes(self) -> List<byte>!
    .save(self, path: str) -> void!
```
