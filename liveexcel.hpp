// Drive Excel from C++ over COM, with the same syntax as VBA:
//     workbook("sales.xlsx").Worksheets(1).Range("A1").Value = 5;
// Windows only. C++20, header-only: include this file and nothing else. PolyForm Noncommercial 1.0.0 license (no commercial use).
#pragma once

#ifndef _WIN32
#error "liveexcel.hpp needs Windows: it talks to desktop Excel over COM"
#endif

#ifndef NOMINMAX
#define NOMINMAX
#endif
#include <windows.h>
#include <ole2.h>
#include <oleacc.h>

#include <algorithm>
#include <cmath>
#include <concepts>
#include <cstddef>
#include <filesystem>
#include <ostream>
#include <stdexcept>
#include <string>
#include <string_view>
#include <utility>
#include <vector>

// Asks the linker for the COM libraries, so that no build options are needed.
#ifdef _MSC_VER
#pragma comment(lib, "ole32")
#pragma comment(lib, "oleaut32")
#pragma comment(lib, "oleacc")
#pragma comment(lib, "uuid")
#pragma comment(lib, "user32")
#else
asm(".section .drectve,\"yni\"\n"
    ".ascii \" /defaultlib:ole32 /defaultlib:oleaut32 /defaultlib:oleacc /defaultlib:uuid \"\n"
    ".text");
#endif

namespace xl {

// ---------------------------------------------------------------- text and errors

// Excel does not answer: a cell is being edited or a dialog is open.
struct Busy : std::runtime_error { using std::runtime_error::runtime_error; };

// C++ uses UTF-8 and COM uses UTF-16.
inline std::wstring wide(const std::string& s) {
    int n = MultiByteToWideChar(CP_UTF8, 0, s.data(), static_cast<int>(s.size()), nullptr, 0);
    std::wstring w(static_cast<std::size_t>(n), L'\0');
    MultiByteToWideChar(CP_UTF8, 0, s.data(), static_cast<int>(s.size()), w.data(), n);
    return w;
}

inline std::string utf8(const wchar_t* w, unsigned len) {
    int n = WideCharToMultiByte(CP_UTF8, 0, w, static_cast<int>(len), nullptr, 0, nullptr, nullptr);
    std::string s(static_cast<std::size_t>(n), '\0');
    WideCharToMultiByte(CP_UTF8, 0, w, static_cast<int>(len), s.data(), n, nullptr, nullptr);
    return s;
}

inline std::string utf8(BSTR b) { return utf8(b, SysStringLen(b)); }

[[noreturn]] inline void fail(HRESULT hr, const std::string& where, std::string text = "") {
    if (text.empty() && static_cast<unsigned>(hr) == 0x800a03ec)
        text = "Excel rejected the operation or its arguments";
    if (text.empty()) {
        wchar_t buf[512];
        DWORD n = FormatMessageW(FORMAT_MESSAGE_FROM_SYSTEM | FORMAT_MESSAGE_IGNORE_INSERTS, nullptr,
                                 static_cast<DWORD>(hr), 0, buf, 512, nullptr);
        while (n > 0 && buf[n - 1] <= L' ') --n;
        text = n > 0 ? utf8(buf, n) : "COM error";
    }
    throw std::runtime_error("Excel: " + where + ": " + text);
}

inline void check(HRESULT hr, const std::string& where) {
    if (FAILED(hr)) fail(hr, where);
}

// ---------------------------------------------------------------- values

class Object;
class Value;

// Rows of cells. t(row, column) counts from 1 and checks the bounds, as in VBA;
// t[row][column] counts from 0, as in C++. Both reach the same cell: t(1, 1) is t[0][0].
struct Table : std::vector<std::vector<Value>> {
    using std::vector<std::vector<Value>>::vector;
    Value& operator()(std::ptrdiff_t row, std::ptrdiff_t column);
    const Value& operator()(std::ptrdiff_t row, std::ptrdiff_t column) const;
};

// What a cell converts to. Not char: it would make `text = cell` ambiguous.
template <class T>
concept CellType = std::same_as<T, Value> || std::same_as<T, std::string> || std::same_as<T, Table> ||
                   (std::is_arithmetic_v<T> && !std::same_as<T, char>);

// What a cell is compared with: r.Value == 3, r.Font.Bold == true.
template <class T>
concept Comparable = (std::is_arithmetic_v<T> && !std::same_as<T, char>) ||
                     std::convertible_to<const T&, std::string_view>;

// What fits in a cell (number, text, bool, empty, error), a table or an object.
class Value {
    VARIANT v{};

    // A copy converted by Windows, with the rules of VBA: empty is 0 or "".
    [[nodiscard]] Value converted(VARTYPE vt) const {
        if (v.vt == VT_ERROR) throw std::runtime_error("Excel: the cell holds the error " + error_text());
        Value r;
        check(VariantChangeTypeEx(&r.v, const_cast<VARIANT*>(&v), 1033, VARIANT_ALPHABOOL, vt), "the cell is not of the requested type");
        return r;
    }

    [[nodiscard]] std::string error_text() const {
        switch (v.scode & 0xffff) {
            case 2000: return "#NULL!";
            case 2007: return "#DIV/0!";
            case 2015: return "#VALUE!";
            case 2023: return "#REF!";
            case 2029: return "#NAME?";
            case 2036: return "#NUM!";
            case 2042: return "#N/A";
            case 2045: return "#SPILL!";
            case 2050: return "#CALC!";
            default: return "#ERROR " + std::to_string(v.scode & 0xffff);
        }
    }

    [[nodiscard]] Table table() const {
        if (!(v.vt & VT_ARRAY)) return {{*this}};
        if (v.vt != (VT_ARRAY | VT_VARIANT) || SafeArrayGetDim(v.parray) != 2)
            throw std::runtime_error("Excel: unsupported array type");
        const std::size_t rows = v.parray->rgsabound[1].cElements;      // COM stores them reversed
        const std::size_t cols = v.parray->rgsabound[0].cElements;
        Table t(rows, std::vector<Value>(cols));
        auto* data = static_cast<VARIANT*>(v.parray->pvData);
        for (std::size_t j = 0; j < cols; ++j)                          // and by columns
            for (std::size_t i = 0; i < rows; ++i)
                check(VariantCopy(&t[i][j].v, &data[j * rows + i]), "reading the range");
        return t;
    }

public:
    Value() = default;
    Value(const Value& o) { check(VariantCopy(&v, const_cast<VARIANT*>(&o.v)), "copying a value"); }
    Value(Value&& o) noexcept : v(std::exchange(o.v, VARIANT{})) {}
    Value& operator=(Value o) noexcept { std::swap(v, o.v); return *this; }
    ~Value() { VariantClear(&v); }

    template <class T> requires std::is_arithmetic_v<T>
    Value(T x) {
        if constexpr (std::same_as<T, bool>) {
            v.vt = VT_BOOL;
            v.boolVal = x ? VARIANT_TRUE : VARIANT_FALSE;
        } else if (std::is_integral_v<T> && std::abs(static_cast<double>(x)) <= 2147483647.0) {
            v.vt = VT_I4;
            v.lVal = static_cast<LONG>(x);
        } else if (std::isfinite(static_cast<double>(x))) {
            v.vt = VT_R8;
            v.dblVal = static_cast<double>(x);
        } else {                                    // NaN and infinity do not fit in a cell: #NUM!
            v.vt = VT_ERROR;
            v.scode = static_cast<SCODE>(0x800a0000 + 2036);
        }
    }
    Value(const std::string& s) {
        const std::wstring w = wide(s);
        v.bstrVal = SysAllocStringLen(w.data(), static_cast<UINT>(w.size()));
        if (!v.bstrVal) throw std::bad_alloc();
        v.vt = VT_BSTR;
    }
    Value(const char* s) : Value(std::string(s)) {}
    Value(const Object& o);

    template <class T>
    Value(const std::vector<std::vector<T>>& t) {
        const std::size_t rows = t.size(), cols = rows ? t[0].size() : 0;
        if (cols == 0) throw std::runtime_error("Excel: the table is empty");
        for (const auto& row : t)
            if (row.size() != cols) throw std::runtime_error("Excel: the rows have different lengths");
        SAFEARRAYBOUND bounds[] = {{static_cast<ULONG>(rows), 1}, {static_cast<ULONG>(cols), 1}};
        v.parray = SafeArrayCreate(VT_VARIANT, 2, bounds);
        if (!v.parray) throw std::bad_alloc();
        v.vt = VT_ARRAY | VT_VARIANT;
        auto* data = static_cast<VARIANT*>(v.parray->pvData);
        for (std::size_t i = 0; i < rows; ++i)
            for (std::size_t j = 0; j < cols; ++j) {
                Value cell = t[i][j];
                std::swap(data[j * rows + i], cell.v);
            }
    }

    [[nodiscard]] bool empty() const { return v.vt == VT_EMPTY || v.vt == VT_NULL; }
    [[nodiscard]] bool is_error() const { return v.vt == VT_ERROR; }
    [[nodiscard]] const VARIANT& raw() const { return v; }
    VARIANT* out() { return &v; }

    template <CellType T> [[nodiscard]] T as() const {
        if constexpr (std::same_as<T, Value>) return *this;
        else if constexpr (std::same_as<T, Table>) return table();
        else if constexpr (std::same_as<T, std::string>) return utf8(converted(VT_BSTR).v.bstrVal);
        else if constexpr (std::same_as<T, bool>) return converted(VT_BOOL).v.boolVal != 0;
        else if constexpr (std::floating_point<T>) return static_cast<T>(converted(VT_R8).v.dblVal);
        else return static_cast<T>(converted(VT_I8).v.llVal);
    }
    template <CellType T> requires (!std::same_as<T, Value>)
    operator T() const { return as<T>(); }          // double x = t[0][1];

    // Numbers are compared as double, so that 2.5 == 2 is false.
    template <Comparable T> friend bool operator==(const Value& a, const T& b) {
        if constexpr (std::same_as<T, bool>) return a.as<bool>() == b;
        else if constexpr (std::is_arithmetic_v<T>) return a.as<double>() == static_cast<double>(b);
        else return a.as<std::string>() == std::string_view(b);
    }

    friend std::ostream& operator<<(std::ostream& os, const Value& x) {
        return os << (x.is_error() ? x.error_text() : x.as<std::string>());
    }
};

inline const Value& Table::operator()(std::ptrdiff_t row, std::ptrdiff_t column) const {
    const auto i = static_cast<std::size_t>(row - 1), j = static_cast<std::size_t>(column - 1);   // 0 wraps
    if (i >= size() || j >= (*this)[i].size())
        throw std::out_of_range("Excel: subscript out of range (" + std::to_string(row) + ", " +
                                std::to_string(column) + ")");
    return (*this)[i][j];
}

inline Value& Table::operator()(std::ptrdiff_t row, std::ptrdiff_t column) {
    return const_cast<Value&>(std::as_const(*this)(row, column));
}

// ---------------------------------------------------------------- objects

// Any Excel object. get, set and call reach everything that is not declared below.
class Member;
class Object;
inline void check_not_input(const Object& range);

// Whether the call changes what cells hold. Names ignore case, as in VBA.
inline bool writes_cells(const std::string& name, WORD kind) {
    static constexpr std::string_view puts[] = {"Value", "Value2", "Formula", "Formula2", "FormulaR1C1",
                                                "Formula2R1C1", "FormulaLocal", "FormulaR1C1Local", "FormulaArray"};
    static constexpr std::string_view methods[] = {"ClearContents", "Clear", "Delete"};
    auto same = [&](std::string_view s) {
        return std::ranges::equal(name, s, [](char a, char b) { return (a | 0x20) == (b | 0x20); });
    };
    return kind == DISPATCH_PROPERTYPUT ? std::ranges::any_of(puts, same)
                                        : (kind & DISPATCH_METHOD) && std::ranges::any_of(methods, same);
}

class Object {
    IDispatch* p = nullptr;

    // Repeats the call while Excel is busy (a cell being edited), for up to 10 seconds.
    template <class F> static HRESULT retry(F f) {
        const ULONGLONG deadline = GetTickCount64() + 10'000;
        while (true) {
            const HRESULT hr = f();
            const auto code = static_cast<unsigned>(hr);
            if (code != 0x80010001 && code != 0x8001010a && code != 0x800ac472) return hr;
            if (GetTickCount64() > deadline)
                throw Busy("Excel is busy: is a cell being edited or a dialog open?");
            Sleep(50);
        }
    }

    Value invoke(const std::string& name, WORD kind, std::vector<Value> args) const {
        if (!p) throw std::runtime_error("Excel: " + name + " on an empty object");
        if (writes_cells(name, kind)) check_not_input(*this);      // inside live()
        std::wstring w = wide(name);
        LPOLESTR text = w.data();
        DISPID id = 0;
        HRESULT hr = retry([&] { return p->GetIDsOfNames(IID_NULL, &text, 1, 1033, &id); });
        if (hr == DISP_E_UNKNOWNNAME) throw std::runtime_error("Excel: the object has no member " + name);
        check(hr, name);

        std::vector<VARIANT> raw;                   // COM wants the arguments reversed
        for (auto a = args.rbegin(); a != args.rend(); ++a) raw.push_back(a->raw());
        DISPID put = DISPID_PROPERTYPUT;
        const bool assign = kind == DISPATCH_PROPERTYPUT;
        DISPPARAMS params{raw.data(), assign ? &put : nullptr, static_cast<UINT>(raw.size()), assign ? 1U : 0U};

        Value result;
        std::string description;
        hr = retry([&] {
            EXCEPINFO ex{};
            HRESULT r = p->Invoke(id, IID_NULL, 1033, kind, &params, assign ? nullptr : result.out(), &ex, nullptr);
            description = ex.bstrDescription ? utf8(ex.bstrDescription) : "";
            SysFreeString(ex.bstrSource);
            SysFreeString(ex.bstrDescription);
            SysFreeString(ex.bstrHelpFile);
            return r == DISP_E_EXCEPTION && FAILED(ex.scode) ? ex.scode : r;
        });
        if (FAILED(hr)) fail(hr, name, description);
        return result;
    }

public:
    Object() = default;
    explicit Object(IDispatch* owned) : p(owned) {}         // takes over the reference
    Object(const Value& v) : p(v.raw().vt == VT_DISPATCH ? v.raw().pdispVal : nullptr) {
        if (!p) throw std::runtime_error("Excel: expected an object and got none");
        p->AddRef();
    }
    Object(const Object& o) : p(o.p) { if (p) p->AddRef(); }
    Object(Object&& o) noexcept : p(std::exchange(o.p, nullptr)) {}
    Object& operator=(Object o) noexcept { std::swap(p, o.p); return *this; }
    ~Object() { if (p) p->Release(); }

    explicit operator bool() const { return p != nullptr; }
    [[nodiscard]] IDispatch* ptr() const { return p; }

    template <class... A> Value call(const std::string& name, const A&... args) const {
        return invoke(name, DISPATCH_METHOD | DISPATCH_PROPERTYGET, {Value(args)...});
    }
    template <class... A> [[nodiscard]] Value get(const std::string& name, const A&... args) const {
        return call(name, args...);
    }
    void set(const std::string& name, const Value& x) const { invoke(name, DISPATCH_PROPERTYPUT, {x}); }
    [[nodiscard]] Member operator[](const char* name) const;        // r["RowHeight"] = 20;
};

inline Value::Value(const Object& o) {
    if (!o) return;
    v.vt = VT_DISPATCH;
    v.pdispVal = o.ptr();
    v.pdispVal->AddRef();
}

// The inputs of live() while it calculates. Writing on them would lose what the user typed.
inline const Object* live_inputs = nullptr;

inline void check_not_input(const Object& range) {
    if (!live_inputs) return;
    Value common;
    try {
        common = Object(range.get("Application")).call("Intersect", range, *live_inputs);
    } catch (const Busy&) {
        throw;
    } catch (const std::runtime_error&) {
        return;                                     // on another sheet
    }
    if (common.raw().vt == VT_DISPATCH && common.raw().pdispVal)
        throw std::runtime_error("live: " + Object(common).get("Address", false, false).as<std::string>() +
                                 " is an input: write the results in other cells");
}

// ---------------------------------------------------------------- properties

// A text as a template parameter: Prop<"Value">.
template <std::size_t N> struct Text {
    char s[N]{};
    consteval Text(const char (&t)[N]) { std::copy_n(t, N, s); }
};

// What all the properties below share. Self has get().
template <class Self> struct Readable {
    [[nodiscard]] bool empty() const { return static_cast<const Self&>(*this).get().empty(); }
    template <Comparable T> friend bool operator==(const Self& a, const T& b) { return a.get() == b; }
    friend std::ostream& operator<<(std::ostream& os, const Self& x) { return os << x.get(); }
};

// A property that is read and assigned as in VBA. Prop<"Font", "Bold"> goes through Font first.
// It lives in a union with the Object of its owner: they share the pointer, at no extra size.
template <Text... Path> class Prop : public Readable<Prop<Path...>> {
    IDispatch* p;

    template <class F> auto with_owner(F f) const {
        p->AddRef();
        Object o(p);
        const char* names[] = {Path.s...};
        for (std::size_t i = 0; i + 1 < sizeof...(Path); ++i) o = Object(o.get(names[i]));
        return f(o, names[sizeof...(Path) - 1]);
    }

public:
    // `auto x = r.Value;` does not compile: name the type, `double x = r.Value;`.
    Prop(const Prop&) = delete;
    void operator=(const Prop& o) const { *this = o.get(); }
    void operator=(const Value& x) const {
        with_owner([&](const Object& o, const char* name) { o.set(name, x); });
    }

    [[nodiscard]] Value get() const {
        return with_owner([](const Object& o, const char* name) { return o.get(name); });
    }
    template <CellType T> operator T() const { return get().template as<T>(); }
};

// Any property by its name: r["RowHeight"] = 20, h["PageSetup"]["Orientation"] = 2.
class Member : public Readable<Member> {
    Object owner;
    std::string name;

public:
    Member(Object o, std::string n) : owner(std::move(o)), name(std::move(n)) {}
    Member(const Member&) = delete;
    void operator=(const Member& o) const { *this = o.get(); }
    void operator=(const Value& x) const { owner.set(name, x); }

    [[nodiscard]] Value get() const { return owner.get(name); }
    template <CellType T> operator T() const { return get().as<T>(); }
    [[nodiscard]] Member operator[](const char* member) const { return Object(get())[member]; }
};

inline Member Object::operator[](const char* name) const { return Member(*this, name); }

// ---------------------------------------------------------------- range, worksheet and workbook

// What can be assigned is written as in VBA, r.Value = 5; what is only read is a function, r.Row().
// Only the most used members. The rest, by name: r["RowHeight"] = 20, r.self.call("Merge").
// The first four functions of each class are the ones C++ requires because of the union.

enum Direction { xlUp = -4162, xlDown = -4121, xlToLeft = -4159, xlToRight = -4161 };

struct Range {
    union {
        Object self;
        Prop<"Value"> Value;
        Prop<"Formula"> Formula;
        Prop<"NumberFormat"> NumberFormat;
        Prop<"ColumnWidth"> ColumnWidth;
        union {
            Prop<"Font", "Bold"> Bold;
            Prop<"Font", "Italic"> Italic;
            Prop<"Font", "Size"> Size;
            Prop<"Font", "Color"> Color;
        } Font;
        union {
            Prop<"Interior", "Color"> Color;
        } Interior;
    };
    Range(Object o) : self(std::move(o)) {}
    Range(const Range& o) : self(o.self) {}
    Range& operator=(const Range& o) { self = o.self; return *this; }
    ~Range() { self.~Object(); }
    [[nodiscard]] Member operator[](const char* name) const { return self[name]; }

    [[nodiscard]] int Row() const { return self.get("Row"); }
    [[nodiscard]] int Column() const { return self.get("Column"); }
    // r.Address() is "$A$1" and r.Address(false, false) is "A1".
    template <class... A> [[nodiscard]] std::string Address(const A&... args) const { return self.get("Address", args...); }
    [[nodiscard]] Range Cells(int row, int col) const { return Object(self.get("Item", row, col)); }
    [[nodiscard]] Range Offset(int rows, int cols) const { return Object(self.get("Offset", rows, cols)); }
    [[nodiscard]] Range Resize(int rows, int cols) const { return Object(self.get("Resize", rows, cols)); }
    [[nodiscard]] Range End(Direction d) const { return Object(self.get("End", static_cast<int>(d))); }
    [[nodiscard]] Range CurrentRegion() const { return Object(self.get("CurrentRegion")); }
    void AutoFit() const { self.call("AutoFit"); }
    void ClearContents() const { self.call("ClearContents"); }

    // Writes the whole table from the first cell and returns the range it filled.
    template <class T> Range put(const std::vector<std::vector<T>>& t) const {
        const xl::Value data(t);
        Range r = Cells(1, 1).Resize(static_cast<int>(t.size()), static_cast<int>(t[0].size()));
        r.Value = data;
        return r;
    }
};

struct Worksheet {
    union {
        Object self;
        Prop<"Name"> Name;
    };
    Worksheet(Object o) : self(std::move(o)) {}
    Worksheet(const Worksheet& o) : self(o.self) {}
    Worksheet& operator=(const Worksheet& o) { self = o.self; return *this; }
    ~Worksheet() { self.~Object(); }
    [[nodiscard]] Member operator[](const char* name) const { return self[name]; }

    // As in VBA, "A1,C1:C5" takes a comma. Over COM, Excel expects the list separator of Windows
    // (";" in many countries), so it is replaced, except inside a 'sheet name'.
    [[nodiscard]] xl::Range Range(std::string address) const {
        if (address.find(',') != std::string::npos) {
            const std::string separator = Object(self.get("Application")).get("International", 5);
            bool quoted = false;
            for (char& c : address) {
                if (c == '\'') quoted = !quoted;
                if (c == ',' && !quoted) c = separator[0];
            }
        }
        return Object(self.get("Range", address));
    }
    [[nodiscard]] xl::Range Cells(int row, int col) const { return Object(Object(self.get("Cells")).get("Item", row, col)); }
};

struct Workbook {
    union {
        Object self;
        Prop<"Name"> Name;
    };
    Workbook(Object o) : self(std::move(o)) {}
    Workbook(const Workbook& o) : self(o.self) {}
    Workbook& operator=(const Workbook& o) { self = o.self; return *this; }
    ~Workbook() { self.~Object(); }
    [[nodiscard]] Member operator[](const char* name) const { return self[name]; }

    // By number, from 1, or by name.
    [[nodiscard]] Worksheet Worksheets(const Value& which) const { return Object(self.get("Worksheets", which)); }
    [[nodiscard]] std::string FullName() const { return self.get("FullName"); }
    void Save() const { self.call("Save"); }
    void Close(bool save) const { self.call("Close", save); }
};

// ---------------------------------------------------------------- finding Excel

// The Excel that is already running, or an empty object.
inline Object running(const CLSID& clsid) {
    IUnknown* u = nullptr;
    if (SUCCEEDED(GetActiveObject(clsid, nullptr, &u))) {
        void* d = nullptr;
        const HRESULT hr = u->QueryInterface(IID_IDispatch, &d);
        u->Release();
        if (SUCCEEDED(hr)) return Object(static_cast<IDispatch*>(d));
    }
    // Just opened, it is not in COM's list until it loses focus: look for its window.
    for (HWND w = nullptr; (w = FindWindowExW(nullptr, w, L"XLMAIN", nullptr));) {
        HWND desk = FindWindowExW(w, nullptr, L"XLDESK", nullptr);
        HWND book = desk ? FindWindowExW(desk, nullptr, L"EXCEL7", nullptr) : nullptr;
        void* d = nullptr;
        if (book && SUCCEEDED(AccessibleObjectFromWindow(book, static_cast<DWORD>(OBJID_NATIVEOM), IID_IDispatch, &d)) && d)
            return Object(static_cast<IDispatch*>(d)).get("Application");
    }
    return {};
}

// The running Excel; if there is none, starts one, visible, that stays open when the program ends.
inline Object excel() {
    const HRESULT hr = CoInitializeEx(nullptr, COINIT_APARTMENTTHREADED);
    if (hr != RPC_E_CHANGED_MODE) check(hr, "starting COM");
    CLSID clsid;
    check(CLSIDFromProgID(L"Excel.Application", &clsid), "Excel is not installed");

    Object app = running(clsid);
    if (app && app.get("Visible").as<bool>()) return app;
    // Hidden and with workbooks, it belongs to another program: leave it alone.
    if (!app || Object(app.get("Workbooks")).get("Count").as<int>() > 0) {
        void* d = nullptr;
        check(CoCreateInstance(clsid, nullptr, CLSCTX_LOCAL_SERVER, IID_IDispatch, &d), "starting Excel");
        app = Object(static_cast<IDispatch*>(d));
    }
    app.set("Visible", true);
    app.set("UserControl", true);
    return app;
}

// The workbook of that file: uses it if already open, opens it if it exists, creates it if not.
inline Workbook workbook(const std::string& file) {
    const std::filesystem::path path = std::filesystem::absolute(wide(file)).make_preferred();
    const std::wstring wanted = path.wstring();
    const std::string full = utf8(wanted.data(), static_cast<unsigned>(wanted.size()));

    const Object books = excel().get("Workbooks");
    const int n = books.get("Count").as<int>();
    for (int i = 1; i <= n; ++i) {
        const Object b = books.get("Item", i);
        const std::wstring name = wide(b.get("FullName").as<std::string>());
        if (CompareStringOrdinal(name.c_str(), -1, wanted.c_str(), -1, TRUE) == CSTR_EQUAL) return b;
    }
    if (std::filesystem::exists(path)) return Object(books.call("Open", full));
    const Object b = books.call("Add");
    b.call("SaveAs", full, 51);                     // 51 = xlOpenXMLWorkbook, .xlsx
    return b;
}

// ---------------------------------------------------------------- live calculation

// The numbers of a range, "A1:A3,C1" included; none while a cell is empty or is not a number.
inline std::vector<double> numbers(const Range& r) {
    std::vector<double> out;
    const Object areas = r.self.get("Areas");
    const int n = areas.get("Count");
    for (int i = 1; i <= n; ++i) {
        const Table t = Object(areas.get("Item", i)).get("Value2");     // plain, also if it is currency
        for (const auto& row : t)
            for (const auto& cell : row) {
                if (cell.raw().vt != VT_R8) return {};
                out.push_back(cell);
            }
    }
    return out;
}

// Runs f when all the inputs are numbers, and again when one changes, until the workbook is closed.
// Throws if f writes on an input, or if its results keep changing the inputs through formulas.
template <class F> void live(const Worksheet& h, const std::string& inputs, F f) {
    int circular = 0;                               // runs in a row that changed their own inputs
    for (std::vector<double> last;; Sleep(circular ? 50 : 500)) {
        try {
            const Range r = h.Range(inputs);
            const std::vector<double> now = numbers(r);
            if (now.empty() || now == last) { circular = 0; continue; }
            {
                struct Guard { ~Guard() { live_inputs = nullptr; } } guard;
                live_inputs = &r.self;
                f();
            }
            last = now;
            circular = numbers(r) == now ? 0 : circular + 1;
            if (circular == 100)
                throw std::runtime_error("live: the results keep changing the inputs " + inputs);
        } catch (const Busy&) {                     // a cell is being edited: try again
        } catch (const std::runtime_error&) {
            try { (void)h.self.get("Name"); } catch (const std::runtime_error&) { return; }     // closed
            throw;
        }
    }
}

}  // namespace xl

using xl::excel;
using xl::live;
using xl::workbook;
