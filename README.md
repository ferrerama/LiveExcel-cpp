# LiveExcel-cpp

[![CI](https://github.com/ferrerama/LiveExcel-cpp/actions/workflows/CI.yml/badge.svg)](https://github.com/ferrerama/LiveExcel-cpp/actions/workflows/CI.yml)
[![License: PolyForm Noncommercial](https://img.shields.io/badge/License-PolyForm%20Noncommercial-orange.svg)](LICENSE)

Drive a running Excel from C++, with the same syntax as VBA.
C++ does the math and Excel shows the results.
For Julia, see [LiveExcel.jl](https://github.com/ferrerama/LiveExcel.jl).

```cpp
#include "liveexcel.hpp"

int main() {
    auto h = workbook("sales.xlsx").Worksheets(1);      // uses it, opens it or creates it

    h.Range("A1").put(xl::Table{{"Month", "Sales"}, {"January", 1200}, {"February", 1350}});
    h.Range("A1:B1").Font.Bold = true;
    h.Range("B4").Formula = "=SUM(B2:B3)";

    double total = h.Range("B4").Value;                 // 2550
}
```

## Installation

Copy [liveexcel.hpp](liveexcel.hpp) next to your code. There is nothing to build or link.

It needs Windows, desktop Excel and a C++20 compiler: Visual C++ or Clang ([llvm-mingw](https://github.com/mstorsjo/llvm-mingw)).
With Visual C++, compile with `/std:c++20 /EHsc /utf-8`.

## Usage

| To | Write |
|---|---|
| Get the running Excel, or start it | `excel()` |
| Use, open or create a workbook | `workbook("file.xlsx")` |
| Read a cell | `double x = h.Range("A1").Value;` |
| Read a range | `xl::Table t = h.Range("A1:C9").Value;` then `t(row, column)` from 1, as in VBA, or `t[row][column]` from 0 |
| Write a table from a cell | `h.Range("A1").put(table)` |
| Know if a cell is empty | `h.Range("A1").Value.empty()` |
| Compare | `if (h.Range("A1").Value == 3)` |
| Know where a range is | `r.Row()`, `r.Column()`, `r.Address()`, `r.Address(false, false)` |
| Reach any other property | `r["RowHeight"] = 20`, `h["PageSetup"]["Orientation"] = 2` |
| Call any other method | `r.self.call("Merge")` |
| Recalculate when Excel changes | `live(h, "B2:B7,B9:F9", [&] { ... });` with the inputs and what to run |

- Name the type when reading: `auto x = h.Range("A1").Value;` does not compile, on purpose.
- Text is UTF-8. Dates are read as Excel numbers.
- Errors from Excel are thrown as `std::runtime_error`.
- Each access is a call to Excel, so read and write whole ranges instead of cell by cell.
- There are no events: `live` reads the inputs twice a second, waits while one is missing and returns when the workbook is closed.
- Inside `live`, write the results outside the inputs: writing on an input throws and leaves it as it was. It also throws if the results keep changing the inputs through formulas.
- There are no named arguments.

[valuation.cpp](valuation.cpp) is a complete example: a company valuation with the assumptions in Excel.

## Tests

[tests.cpp](tests.cpp) uses [doctest](https://github.com/doctest/doctest), with `doctest.h` in the include path:

```
clang++ -std=c++20 -I. -DDOCTEST_CONFIG_IMPLEMENT_WITH_MAIN tests.cpp -o tests.exe
```

The `workbook` test needs Excel; `tests.exe -tc=values` runs without it.

## License

Free to use, study and modify for any noncommercial purpose (personal use, research, teaching, nonprofits, government). Selling it, or using it in a commercial product or service, is not allowed without a separate license from the author. See the [PolyForm Noncommercial License 1.0.0](LICENSE).
