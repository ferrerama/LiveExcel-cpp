// Company valuation: Excel holds the assumptions and C++ does the math, again after every change.
#include "liveexcel.hpp"

int main() {
    const auto h = workbook("valuation.xlsx").Worksheets(1);

    live(h, "B2:B7,B9:F9", [&] {
        const double ke = h.Range("B2").Value;          // cost of equity
        const double kd = h.Range("B3").Value;          // cost of debt
        const double tax = h.Range("B4").Value;
        const double g = h.Range("B5").Value;           // growth
        const double equity = h.Range("B6").Value;
        const double debt = h.Range("B7").Value;

        const double wacc = (equity * ke + debt * kd * (1 - tax)) / (equity + debt);

        double value = 0, flow = 0, discount = 1;
        for (int year = 1; year <= 5; ++year) {
            flow = h.Range("B9:F9").Cells(1, year).Value;
            discount /= 1 + wacc;
            value += flow * discount;
        }
        value += flow * (1 + g) / (wacc - g) * discount;    // everything after the last year

        h.Range("B12").Value = wacc;
        h.Range("B13").Value = value;
    });
}
