// Company valuation: Excel holds the assumptions and C++ does the math.
// Opens valuation.xlsx, or creates it. Change the blue numbers and run it again.
#include "liveexcel.hpp"

#include <vector>

// The cash flows at today's value, plus everything that follows the last year.
double enterprise_value(const std::vector<double>& flows, double wacc, double g) {
    double value = 0, discount = 1;
    for (double flow : flows) {
        discount /= 1 + wacc;
        value += flow * discount;
    }
    return value + flows.back() * (1 + g) / (wacc - g) * discount;
}

int main() {
    const auto h = workbook("valuation.xlsx").Worksheets(1);

    if (h.Range("A1").Value.empty()) {      // only the first time
        h.Range("A1").put(xl::Table{
            {"Assumptions", {}},
            {"Cost of equity", 0.1095},
            {"Cost of debt", 0.06},
            {"Tax rate", 0.30},
            {"Growth", 0.02},
            {"Equity", 800000},
            {"Debt", 200000},
        });
        h.Range("A9").put(xl::Table{{"Free cash flow", 120000, 135000, 150000, 160000, 170000}});
        h.Range("A1:F1,A11:F11").Interior.Color = RGB(31, 78, 121);
        h.Range("A1:F1,A11:F11").Font.Color = RGB(255, 255, 255);
        h.Range("B2:B7,B9:F9").Font.Color = RGB(0, 0, 255);
        h.Range("B2:B5,B12").NumberFormat = "0.0%";
        h.Range("B6:B7,B9:F9,B13").NumberFormat = "#,##0";
        h.Range("A:A").ColumnWidth = 22;
        h.Range("B:F").ColumnWidth = 12;
    }

    const xl::Table t = h.Range("B2:B7").Value;
    const double ke = t[0][0], kd = t[1][0], tax = t[2][0], g = t[3][0], equity = t[4][0], debt = t[5][0];
    const xl::Table row = h.Range("B9:F9").Value;
    const std::vector<double> flows(row[0].begin(), row[0].end());

    const double wacc = (equity * ke + debt * kd * (1 - tax)) / (equity + debt);

    h.Range("A11").put(xl::Table{
        {"Result", {}},
        {"WACC", wacc},
        {"Enterprise value", enterprise_value(flows, wacc, g)},
    });
}
