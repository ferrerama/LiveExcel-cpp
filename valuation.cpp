#include "liveexcel.hpp"

int main() {
    const auto h = workbook("valuation.xlsx").Worksheets(1);

    live(h, "B2:B7,B9:F9", [&] {
        // Two reads instead of one per cell: each read is a call to Excel
        const xl::Table in = h.Range("B2:B7").Value;
        const xl::Table flows = h.Range("B9:F9").Value;

        const double ke = in(1, 1);                     // cost of equity
        const double kd = in(2, 1);                     // cost of debt
        const double tax = in(3, 1);
        const double g = in(4, 1);                      // growth
        const double equity = in(5, 1);
        const double debt = in(6, 1);

        const double wacc = (equity * ke + debt * kd * (1 - tax)) / (equity + debt);

        double value = 0, flow = 0, discount = 1;
        for (int year = 1; year <= 5; ++year) {
            flow = flows(1, year);
            discount /= 1 + wacc;
            value += flow * discount;
        }
        value += flow * (1 + g) / (wacc - g) * discount;    // everything after the last year

        h.Range("B12").Value = wacc;
        h.Range("B13").Value = value;
    });
}
