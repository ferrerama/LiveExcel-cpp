// Tests with doctest. "values" needs no Excel; "workbook" uses a real one and a temporary file.
#include "liveexcel.hpp"

#include <doctest.h>

#include <limits>
#include <sstream>

TEST_CASE("values") {
    CHECK(xl::Value(true).as<bool>());
    CHECK(xl::Value(5'000'000'000LL).as<long long>() == 5'000'000'000LL);
    CHECK(xl::Value(~0ULL).as<double>() > 1e19);
    CHECK(xl::Value("ñandú €").as<std::string>() == "ñandú €");
    CHECK(xl::Value().as<double>() == 0);
    CHECK(xl::Value(std::numeric_limits<double>::quiet_NaN()).is_error());
    CHECK_THROWS((void)xl::Value("hello").as<double>());
    CHECK((xl::Value(2.5) == 2.5));
    CHECK((xl::Value(2.5) != 2));
    CHECK((xl::Value("ñandú") == "ñandú"));
    CHECK((xl::Value("a") != std::string("b")));
    CHECK((xl::Value(true) == true));
    CHECK_THROWS(xl::Value(xl::Table{{1, 2}, {3}}));

    xl::Table t{{1, 2, 3}, {4, 5, 6}};          // as in VBA, from 1; as in C++, from 0
    CHECK((t(1, 1) == 1));
    CHECK((t(2, 3) == 6));
    CHECK((t(2, 1) == t[1][0].as<double>()));
    t(1, 2) = 9;
    CHECK((t[0][1] == 9));
    const xl::Table& c = t;
    CHECK((c(2, 2) == 5));
    CHECK_THROWS_AS((void)t(0, 1), std::out_of_range);
    CHECK_THROWS_AS((void)t(3, 1), std::out_of_range);
    CHECK_THROWS_AS((void)t(1, 4), std::out_of_range);
    CHECK_THROWS_AS((void)t(-1, 1), std::out_of_range);

    // What live() protects, by any route and in any case
    CHECK(xl::writes_cells("Value", DISPATCH_PROPERTYPUT));
    CHECK(xl::writes_cells("formula", DISPATCH_PROPERTYPUT));
    CHECK(xl::writes_cells("ClearContents", DISPATCH_METHOD | DISPATCH_PROPERTYGET));
    CHECK_FALSE(xl::writes_cells("Value", DISPATCH_METHOD | DISPATCH_PROPERTYGET));
    CHECK_FALSE(xl::writes_cells("RowHeight", DISPATCH_PROPERTYPUT));
    CHECK_FALSE(xl::writes_cells("Intersect", DISPATCH_METHOD | DISPATCH_PROPERTYGET));

    xl::Value spill;
    spill.out()->vt = VT_ERROR;
    spill.out()->scode = static_cast<SCODE>(0x800a0000 + 2045);
    std::ostringstream os;
    os << spill;
    CHECK(os.str() == "#SPILL!");
}

TEST_CASE("workbook") {
    const auto file = std::filesystem::temp_directory_path() / "liveexcel_tests.xlsx";
    std::filesystem::remove(file);
    auto wb = workbook(file.string());
    auto h = wb.Worksheets(1);

    h.Range("A1").Value = "Interés";
    std::string s = h.Range("A1").Value;
    s = h.Range("A1").Value;
    CHECK(s == "Interés");

    h.Range("B1").Value = 2.5;
    h.Range("B2").Formula = "=B1*4";
    double d = h.Range("B2").Value;
    CHECK(d == 10);
    h.Range("B3").Value = h.Range("B2").Value;
    int n = h.Cells(3, 2).Value;
    CHECK(n == 10);

    h.Range("A1").Font.Bold = true;
    CHECK(bool(h.Range("A1").Font.Bold));
    CHECK_FALSE(bool(h.Range("B1").Font.Bold));

    auto r = h.Range("D1").put(xl::Table{{"a", "b", "c"}, {1, true, {}}});
    CHECK((r.Address() == "$D$1:$F$2"));
    CHECK(r.Address(false, false) == "D1:F2");
    auto address = r.Address();
    CHECK((h.Range(r.Address()).Address() == address));
    CHECK(r.Row() + 1 == 2);
    CHECK((r.Column() == 4));
    h.Range("G1").Value = r.Address();
    CHECK((h.Range("G1").Value == "$D$1:$F$2"));

    r["RowHeight"] = 20;
    CHECK((r["RowHeight"] == 20));
    r["Font"]["Italic"] = true;
    CHECK((r.Font.Italic == true));
    xl::Table t = r.Value;
    REQUIRE(t.size() == 2);
    REQUIRE(t[0].size() == 3);
    CHECK(t[0][2].as<std::string>() == "c");
    CHECK(t[1][0].as<int>() == 1);
    CHECK(t[1][2].empty());
    CHECK(t(1, 3).as<std::string>() == "c");
    CHECK((t(2, 1) == 1));
    h.Range("H1").put(std::vector<std::vector<double>>{{1, 2}, {3, 4}});
    CHECK((h.Range("H2").Value == 3));
    CHECK((r.Cells(2, 1).Value == 1));
    CHECK((h.Range("B1").End(xl::xlDown).Row() == 3));

    h.Range("C1").Formula = "=1/0";
    CHECK(h.Range("C1").Value.get().is_error());
    std::ostringstream os;
    os << h.Range("C1").Value;
    CHECK(os.str() == "#DIV/0!");

    CHECK((h.Range("A1,C1:C5").Address() == "$A$1,$C$1:$C$5"));
    CHECK_THROWS(h.self.call("NoSuchMember"));
    CHECK_THROWS((void)h.Range("not a range"));
    CHECK(wb.FullName().ends_with("liveexcel_tests.xlsx"));
    CHECK((workbook(file.string()).Name == "liveexcel_tests.xlsx"));      // already open

    h.Range("J1").Value = 1;
    CHECK_THROWS(live(h, "J1", [&] { h.Range("I1:K1").Value = 2; }));          // on an input
    CHECK_THROWS(live(h, "J1", [&] { h.Range("J1").ClearContents(); }));
    CHECK((h.Range("J1").Value == 1));
    h.Range("J1").Value = 2;                                                    // no longer protected
    CHECK((h.Range("J1").Value == 2));
    CHECK_THROWS(live(h, "J1", [&] { h.Range("J1")["Value"] = 3; }));          // by name
    CHECK_THROWS(live(h, "J1", [&] { h.Range("J1").self.set("formula", "=1"); }));
    CHECK_THROWS(live(h, "J1", [&] { h.Range("J1").self.call("Clear"); }));
    CHECK((h.Range("J1").Value == 2));
    h.Range("J2").Formula = "=J3+1";
    CHECK_THROWS(live(h, "J2", [&] { h.Range("J3").Value = h.Range("J2").Value.get(); }));   // circular

    wb.Close(false);
    std::filesystem::remove(file);
}
