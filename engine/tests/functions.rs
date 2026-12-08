//! Built-in functions, case by case, from Excel's documented behaviour
//! (most examples are the ones in Microsoft's function reference).

use xlsx_base_engine::eval::Sheet;
use xlsx_base_engine::parse::{add_future_prefixes, parse_ref};
use xlsx_base_engine::workbook::Workbook;

fn book(cells: &[(&str, &str)]) -> Workbook {
    let mut wb = Workbook::new();
    let entries: Vec<(u32, u32, String)> = cells
        .iter()
        .map(|(a1, input)| {
            let r = parse_ref(a1).expect("cell name");
            (r.row, r.col, input.to_string())
        })
        .collect();
    wb.set(0, &entries);
    wb
}

/// What `formula` shows when entered in Z1 of a sheet holding `cells`.
fn on(cells: &[(&str, &str)], formula: &str) -> String {
    let mut all = cells.to_vec();
    all.push(("Z1", formula));
    let wb = book(&all);
    let r = parse_ref("Z1").unwrap();
    wb.value(0, r.row, r.col).display()
}

fn calc(formula: &str) -> String {
    on(&[], formula)
}

#[track_caller]
fn check(cells: &[(&str, &str)], cases: &[(&str, &str)]) {
    for (formula, want) in cases {
        assert_eq!(on(cells, formula), *want, "{formula}");
    }
}

#[test]
fn date_builds_serials_with_overflow() {
    check(
        &[],
        &[
            ("=DATE(2008,1,2)", "39449"),
            // Years below 1900 are added to 1900.
            ("=DATE(108,1,2)", "39449"),
            ("=DATE(2008,14,2)", "39846"),
            ("=DATE(2008,1,35)", "39482"),
            ("=DATE(2008,-3,2)", "39327"),
            ("=DATE(2008,1,-15)", "39432"),
            ("=DATE(2026,11,18)", "46344"),
            ("=DATE(1900,1,1)", "1"),
            // Excel's phantom leap day.
            ("=DATE(1900,2,29)", "60"),
            ("=DATE(1900,3,1)", "61"),
            ("=DATE(2008.9,1.9,2.9)", "39449"),
            ("=DATE(-1,1,1)", "#NUM!"),
            ("=DATE(10000,1,1)", "#NUM!"),
            ("=DATE(1900,1,-1)", "#NUM!"),
            ("=DATE(\"x\",1,1)", "#VALUE!"),
            ("=DATE(\"2008\",1,2)", "39449"),
        ],
    );
}

#[test]
fn year_month_day() {
    check(
        &[("A1", "11/18/2026"), ("A2", "text")],
        &[
            ("=YEAR(46344)", "2026"),
            ("=MONTH(46344)", "11"),
            ("=DAY(46344)", "18"),
            ("=DAY(46344.75)", "18"),
            ("=YEAR(A1)", "2026"),
            ("=MONTH(\"11/18/2026\")", "11"),
            ("=DAY(60)", "29"),
            ("=MONTH(60)", "2"),
            // A blank is serial 0, which Excel shows as 1900-01-00.
            ("=YEAR(B9)", "1900"),
            ("=DAY(B9)", "0"),
            ("=YEAR(-1)", "#NUM!"),
            ("=YEAR(3000000)", "#NUM!"),
            ("=YEAR(A2)", "#VALUE!"),
            ("=YEAR(1/0)", "#DIV/0!"),
        ],
    );
}

#[test]
fn edate_and_eomonth() {
    check(
        &[],
        &[
            ("=EDATE(DATE(2011,1,15),1)=DATE(2011,2,15)", "TRUE"),
            ("=EDATE(DATE(2011,1,15),-1)=DATE(2010,12,15)", "TRUE"),
            ("=EDATE(DATE(2011,1,15),2)=DATE(2011,3,15)", "TRUE"),
            // Clamped to the end of a shorter month.
            ("=EDATE(DATE(2011,1,31),1)=DATE(2011,2,28)", "TRUE"),
            ("=EDATE(DATE(2012,1,31),1)=DATE(2012,2,29)", "TRUE"),
            ("=EDATE(DATE(2011,1,15),1.9)=DATE(2011,2,15)", "TRUE"),
            ("=EDATE(DATE(2011,1,15),24)=DATE(2013,1,15)", "TRUE"),
            ("=EOMONTH(DATE(2011,1,1),1)", "40602"),
            ("=EOMONTH(DATE(2011,1,1),-3)", "40482"),
            ("=EOMONTH(DATE(2024,2,10),0)=DATE(2024,2,29)", "TRUE"),
            ("=EDATE(-1,1)", "#NUM!"),
            ("=EDATE(1,-2)", "#NUM!"),
            ("=EOMONTH(\"x\",1)", "#VALUE!"),
            ("=EDATE(DATE(2011,1,15))", "#VALUE!"),
        ],
    );
}

#[test]
fn weekday_return_types() {
    // 2008-02-14 was a Thursday; 2026-11-18 a Wednesday.
    check(
        &[],
        &[
            ("=WEEKDAY(DATE(2008,2,14))", "5"),
            ("=WEEKDAY(DATE(2008,2,14),1)", "5"),
            ("=WEEKDAY(DATE(2008,2,14),2)", "4"),
            ("=WEEKDAY(DATE(2008,2,14),3)", "3"),
            ("=WEEKDAY(DATE(2026,11,18),11)", "3"),
            ("=WEEKDAY(DATE(2026,11,18),12)", "2"),
            ("=WEEKDAY(DATE(2026,11,18),13)", "1"),
            ("=WEEKDAY(DATE(2026,11,18),16)", "5"),
            ("=WEEKDAY(DATE(2026,11,18),17)", "4"),
            // Serial 1 is a Sunday in Excel's calendar.
            ("=WEEKDAY(1)", "1"),
            ("=WEEKDAY(0)", "7"),
            ("=WEEKDAY(DATE(2026,11,18),4)", "#NUM!"),
            ("=WEEKDAY(-1)", "#NUM!"),
            ("=WEEKDAY(\"x\")", "#VALUE!"),
        ],
    );
}

#[test]
fn datedif_units() {
    check(
        &[("A1", "6/1/2001"), ("A2", "8/15/2002")],
        &[
            ("=DATEDIF(DATE(2001,1,1),DATE(2003,1,1),\"Y\")", "2"),
            ("=DATEDIF(A1,A2,\"D\")", "440"),
            ("=DATEDIF(A1,A2,\"YD\")", "75"),
            ("=DATEDIF(A1,A2,\"M\")", "14"),
            ("=DATEDIF(A1,A2,\"YM\")", "2"),
            ("=DATEDIF(A1,A2,\"MD\")", "14"),
            ("=DATEDIF(A1,A2,\"y\")", "1"),
            // A year not yet complete.
            ("=DATEDIF(DATE(2020,3,15),DATE(2021,3,14),\"Y\")", "0"),
            ("=DATEDIF(DATE(2020,3,15),DATE(2021,3,14),\"M\")", "11"),
            ("=DATEDIF(DATE(2020,1,31),DATE(2020,2,29),\"M\")", "0"),
            ("=DATEDIF(A1,A1,\"D\")", "0"),
            ("=DATEDIF(A2,A1,\"D\")", "#NUM!"),
            ("=DATEDIF(A1,A2,\"W\")", "#NUM!"),
            ("=DATEDIF(\"x\",A2,\"D\")", "#VALUE!"),
        ],
    );
}

#[test]
fn text_formats_like_a_cell() {
    check(
        &[("A1", "abc")],
        &[
            ("=TEXT(1234.567,\"$#,##0.00\")", "$1,234.57"),
            ("=TEXT(0.285,\"0.0%\")", "28.5%"),
            ("=TEXT(DATE(2026,11,18),\"yyyy-mm-dd\")", "2026-11-18"),
            ("=TEXT(DATE(2026,11,18),\"dddd\")", "Wednesday"),
            ("=TEXT(-5,\"0;(0)\")", "(5)"),
            ("=TEXT(1/3,\"General\")", "0.333333333"),
            // Numeric text is formatted as its number; other text passes through.
            ("=TEXT(\"3\",\"0.00\")", "3.00"),
            ("=TEXT(A1,\"0.00\")", "abc"),
            ("=TEXT(B9,\"0.00\")", "0.00"),
            ("=TEXT(1/0,\"0\")", "#DIV/0!"),
            ("=ISTEXT(TEXT(5,\"0\"))", "TRUE"),
        ],
    );
}

#[test]
fn left_right_mid_len() {
    check(
        &[],
        &[
            ("=LEFT(\"Sale Price\",4)", "Sale"),
            ("=LEFT(\"Sweden\")", "S"),
            ("=LEFT(\"abc\",10)", "abc"),
            ("=LEFT(\"abc\",0)", ""),
            ("=LEFT(\"abc\",-1)", "#VALUE!"),
            ("=RIGHT(\"Stock Number\",6)", "Number"),
            ("=RIGHT(\"Price\")", "e"),
            ("=MID(\"Fluid Flow\",1,5)", "Fluid"),
            ("=MID(\"Fluid Flow\",7,20)", "Flow"),
            ("=MID(\"Fluid Flow\",20,5)", ""),
            ("=MID(\"Fluid Flow\",0,5)", "#VALUE!"),
            ("=MID(\"Fluid Flow\",1,-1)", "#VALUE!"),
            ("=LEN(\"Phoenix, AZ\")", "11"),
            ("=LEN(\"\")", "0"),
            ("=LEN(\"     One   \")", "11"),
            ("=LEN(B9)", "0"),
            ("=LEN(TRUE)", "4"),
            ("=LEFT(1234,2)", "12"),
        ],
    );
}

#[test]
fn numbers_become_text_with_15_digits() {
    // Formulas turn numbers into text with 15 significant digits, not the
    // 11 characters a default-width cell shows.
    check(
        &[],
        &[
            ("=1/3&\"\"", "0.333333333333333"),
            ("=LEN(1/3)", "17"),
            ("=0.1+0.2&\"\"", "0.3"),
            ("=123456789012&\"\"", "123456789012"),
            ("=2^50&\"\"", "1.12589990684262E+15"),
            ("=-1.5&\"\"", "-1.5"),
            ("=UPPER(2/3)", "0.666666666666667"),
        ],
    );
}

#[test]
fn trim_upper_lower() {
    check(
        &[],
        &[
            ("=TRIM(\" First Quarter   Earnings \")", "First Quarter Earnings"),
            ("=UPPER(\"total\")", "TOTAL"),
            ("=LOWER(\"E. E. Cummings\")", "e. e. cummings"),
            ("=LOWER(1/0)", "#DIV/0!"),
        ],
    );
}

#[test]
fn substitute() {
    check(
        &[],
        &[
            ("=SUBSTITUTE(\"Sales Data\",\"Sales\",\"Cost\")", "Cost Data"),
            ("=SUBSTITUTE(\"Quarter 1, 2008\",\"1\",\"2\",1)", "Quarter 2, 2008"),
            ("=SUBSTITUTE(\"Quarter 1, 2011\",\"1\",\"2\",3)", "Quarter 1, 2012"),
            ("=SUBSTITUTE(\"aaa\",\"a\",\"b\",9)", "aaa"),
            ("=SUBSTITUTE(\"aaa\",\"a\",\"b\",0)", "#VALUE!"),
            ("=SUBSTITUTE(\"abc\",\"\",\"x\")", "abc"),
            // Case-sensitive.
            ("=SUBSTITUTE(\"Aa\",\"a\",\"x\")", "Ax"),
            ("=SUBSTITUTE(\"a-b-c\",\"-\",\"\")", "abc"),
            ("=SUBSTITUTE(1231,1,9)", "9239"),
        ],
    );
}

#[test]
fn find_is_case_sensitive_search_is_not() {
    check(
        &[],
        &[
            ("=FIND(\"M\",\"Miriam McGovern\")", "1"),
            ("=FIND(\"m\",\"Miriam McGovern\")", "6"),
            ("=FIND(\"M\",\"Miriam McGovern\",3)", "8"),
            ("=FIND(\"z\",\"abc\")", "#VALUE!"),
            ("=FIND(\"a\",\"abc\",0)", "#VALUE!"),
            ("=FIND(\"a\",\"abc\",4)", "#VALUE!"),
            ("=FIND(\"\",\"abc\")", "1"),
            ("=FIND(\"\",\"abc\",3)", "3"),
            // FIND takes * literally.
            ("=FIND(\"*\",\"a*b\")", "2"),
            ("=SEARCH(\"e\",\"Statements\",6)", "7"),
            ("=SEARCH(\"margin\",\"Profit Margin\")", "8"),
            ("=SEARCH(\"p?o\",\"Profit\")", "1"),
            ("=SEARCH(\"i*n\",\"Profit Margin\")", "5"),
            ("=SEARCH(\"~*\",\"a*b\")", "2"),
            ("=SEARCH(\"x\",\"abc\")", "#VALUE!"),
            ("=SEARCH(\"a\",\"abc\",0)", "#VALUE!"),
        ],
    );
}

#[test]
fn value_reads_typed_text() {
    check(
        &[("A1", "'123")],
        &[
            ("=VALUE(\"$1,000\")", "1000"),
            ("=VALUE(\"16:48:00\")-VALUE(\"12:00:00\")", "0.2"),
            ("=VALUE(\" 12 \")", "12"),
            ("=VALUE(\"12%\")", "0.12"),
            ("=VALUE(\"11/18/2026\")", "46344"),
            ("=VALUE(7)", "7"),
            ("=VALUE(\"abc\")", "#VALUE!"),
            ("=VALUE(TRUE)", "#VALUE!"),
            ("=VALUE(1/0)", "#DIV/0!"),
        ],
    );
}

const TABLE: &[(&str, &str)] = &[
    ("A1", "10"),
    ("A2", "20"),
    ("A3", "30"),
    ("A4", "40"),
    ("B1", "a"),
    ("B2", "b"),
    ("B3", "c"),
    ("B4", "d"),
    ("C1", "Apple"),
    ("C2", "Banana"),
    ("C3", "Cherry"),
    ("D1", "40"),
    ("D2", "30"),
    ("D3", "20"),
    ("D4", "10"),
    ("E1", "x"),
    ("E2", "y"),
    ("E3", "x"),
    ("F1", "1"),
    ("F2", "2"),
    ("F3", "3"),
    ("G1", "30"),
    ("G2", "10"),
    ("G3", "20"),
    ("H1", "thirty"),
    ("H2", "ten"),
    ("H3", "twenty"),
    ("A6", "1"),
    ("B6", "2"),
    ("C6", "3"),
    ("A7", "one"),
    ("B7", "two"),
    ("C7", "three"),
];

#[test]
fn index() {
    check(
        TABLE,
        &[
            ("=INDEX(A1:B4,2,2)", "b"),
            ("=INDEX(A1:A4,3)", "30"),
            // One row: the single index is a column.
            ("=INDEX(A6:C6,2)", "2"),
            ("=INDEX(A1:A4,2,0)", "20"),
            ("=INDEX(A1:B4,5,1)", "#REF!"),
            ("=INDEX(A1:B4,1,3)", "#REF!"),
            ("=INDEX(A1:B4,-1,1)", "#VALUE!"),
            ("=INDEX(A1:B4,\"x\",1)", "#VALUE!"),
            ("=INDEX(A1:A4,MATCH(\"c\",B1:B4,0))", "30"),
            // A blank cell shows 0 but is still blank to ISBLANK.
            ("=INDEX(A1:K4,1,11)", "0"),
            ("=ISBLANK(INDEX(A1:K4,1,11))", "TRUE"),
            ("=INDEX(B3,1,1)", "c"),
            ("=SUM(INDEX(A1:A4,1),INDEX(A1:A4,4))", "50"),
        ],
    );
}

#[test]
fn match_types() {
    check(
        TABLE,
        &[
            ("=MATCH(25,A1:A4)", "2"),
            ("=MATCH(39,A1:A4,1)", "3"),
            ("=MATCH(40,A1:A4,0)", "4"),
            ("=MATCH(41,A1:A4,0)", "#N/A"),
            ("=MATCH(5,A1:A4)", "#N/A"),
            ("=MATCH(99,A1:A4)", "4"),
            ("=MATCH(\"banana\",C1:C3,0)", "2"),
            ("=MATCH(\"b*\",C1:C3,0)", "2"),
            ("=MATCH(\"?herry\",C1:C3,0)", "3"),
            ("=MATCH(25,D1:D4,-1)", "2"),
            ("=MATCH(40,D1:D4,-1)", "1"),
            ("=MATCH(50,D1:D4,-1)", "#N/A"),
            ("=MATCH(2,A6:C6,0)", "2"),
            // Two-dimensional lookup arrays aren't allowed.
            ("=MATCH(10,A1:B4,0)", "#N/A"),
            // Types must match: the number 10 isn't the text "10".
            ("=MATCH(\"10\",A1:A4,0)", "#N/A"),
            ("=MATCH(1/0,A1:A4)", "#DIV/0!"),
            ("=MATCH(\"x\",E1:E3,0)", "1"),
        ],
    );
}

#[test]
fn xlookup_modes() {
    check(
        TABLE,
        &[
            ("=XLOOKUP(30,A1:A4,B1:B4)", "c"),
            ("=XLOOKUP(35,A1:A4,B1:B4)", "#N/A"),
            ("=XLOOKUP(35,A1:A4,B1:B4,\"none\")", "none"),
            ("=XLOOKUP(35,A1:A4,B1:B4,,0)", "#N/A"),
            // Exact or next smaller / larger, sorted or not.
            ("=XLOOKUP(25,A1:A4,B1:B4,,-1)", "b"),
            ("=XLOOKUP(25,A1:A4,B1:B4,,1)", "c"),
            ("=XLOOKUP(30,A1:A4,B1:B4,,-1)", "c"),
            ("=XLOOKUP(25,G1:G3,H1:H3,,-1)", "twenty"),
            ("=XLOOKUP(25,G1:G3,H1:H3,,1)", "thirty"),
            ("=XLOOKUP(5,A1:A4,B1:B4,\"low\",-1)", "low"),
            // Wildcards only in match mode 2.
            ("=XLOOKUP(\"b*\",C1:C3,A1:A3,,2)", "20"),
            ("=XLOOKUP(\"b*\",C1:C3,A1:A3)", "#N/A"),
            ("=XLOOKUP(\"CHERRY\",C1:C3,A1:A3)", "30"),
            // Search order picks among duplicates.
            ("=XLOOKUP(\"x\",E1:E3,F1:F3)", "1"),
            ("=XLOOKUP(\"x\",E1:E3,F1:F3,,0,-1)", "3"),
            ("=XLOOKUP(25,A1:A4,B1:B4,,-1,2)", "b"),
            // Across a row.
            ("=XLOOKUP(2,A6:C6,A7:C7)", "two"),
            ("=XLOOKUP(30,A1:A4,B1:B3)", "#VALUE!"),
            ("=XLOOKUP(30,A1:A4,B1:B4,,3)", "#VALUE!"),
            ("=XLOOKUP(30,A1:A4,B1:B4,,0,0)", "#VALUE!"),
            ("=XLOOKUP(1/0,A1:A4,B1:B4)", "#DIV/0!"),
            ("=XLOOKUP(10,A1:A4,K1:K4)", "0"),
        ],
    );
}

#[test]
fn ifna_iferror_and_logic() {
    check(
        &[("A1", "text"), ("A2", "TRUE"), ("A3", "0")],
        &[
            ("=IFNA(NA(),\"x\")", "x"),
            ("=IFNA(1/0,\"x\")", "#DIV/0!"),
            ("=IFNA(5,\"x\")", "5"),
            ("=IFNA(MATCH(9,A3:A3,0),\"missing\")", "missing"),
            ("=IFERROR(1/0,\"x\")", "x"),
            ("=IFERROR(NA(),\"x\")", "x"),
            ("=IFERROR(7,\"x\")", "7"),
            ("=AND(TRUE,1)", "TRUE"),
            ("=AND(TRUE,0)", "FALSE"),
            ("=OR(FALSE,0)", "FALSE"),
            ("=OR(FALSE,2)", "TRUE"),
            // Text in cells is skipped; text given directly is an error.
            ("=AND(A1:A2)", "TRUE"),
            ("=OR(A1:A3)", "TRUE"),
            ("=AND(A1)", "#VALUE!"),
            ("=AND(\"abc\")", "#VALUE!"),
            ("=AND(\"true\",1)", "TRUE"),
            ("=AND(1,1/0)", "#DIV/0!"),
            ("=NOT(0)", "TRUE"),
            ("=NOT(A2)", "FALSE"),
            ("=NOT(\"x\")", "#VALUE!"),
        ],
    );
}

#[test]
fn new_functions_get_the_xlfn_prefix_on_save() {
    assert_eq!(
        add_future_prefixes("IFNA(XLOOKUP(1,A1:A2,B1:B2),0)"),
        "_xlfn.IFNA(_xlfn.XLOOKUP(1,A1:A2,B1:B2),0)"
    );
    // Functions Excel 2007 already had are written as they are.
    let old = "DATEDIF(A1,B1,\"Y\")+INDEX(A1:A2,MATCH(1,B1:B2,0))+EOMONTH(A1,0)&TEXT(A1,\"0\")";
    assert_eq!(add_future_prefixes(old), old);
}

#[test]
fn functions_recalculate_when_inputs_change() {
    let mut wb = book(&[("A1", "10"), ("A2", "20"), ("B1", "a"), ("B2", "b"), ("C1", "=XLOOKUP(20,A1:A2,B1:B2)")]);
    let c1 = parse_ref("C1").unwrap();
    assert_eq!(wb.value(0, c1.row, c1.col).display(), "b");
    wb.set(0, &[(1, 1, "changed".into())]);
    assert_eq!(wb.value(0, c1.row, c1.col).display(), "changed");
    assert_eq!(calc("=XLOOKUP(1,A1:A2)"), "#VALUE!");
}

// ---- Functions added 2026-11-23 (examples from Microsoft's reference) ----

/// SUMIFS' example table: quantity, product, salesperson.
const SALES: &[(&str, &str)] = &[
    ("A2", "5"), ("B2", "Apples"), ("C2", "Tom"),
    ("A3", "4"), ("B3", "Apples"), ("C3", "Sarah"),
    ("A4", "15"), ("B4", "Artichokes"), ("C4", "Tom"),
    ("A5", "3"), ("B5", "Artichokes"), ("C5", "Sarah"),
    ("A6", "22"), ("B6", "Bananas"), ("C6", "Tom"),
    ("A7", "12"), ("B7", "Bananas"), ("C7", "Sarah"),
    ("A8", "10"), ("B8", "Carrots"), ("C8", "Tom"),
    ("A9", "33"), ("B9", "Carrots"), ("C9", "Sarah"),
];

#[test]
fn conditional_sums_and_counts_with_several_conditions() {
    check(SALES, &[
        ("=SUMIFS(A2:A9,B2:B9,\"=A*\",C2:C9,\"Tom\")", "20"),
        ("=SUMIFS(A2:A9,B2:B9,\"<>Bananas\",C2:C9,\"Tom\")", "30"),
        ("=COUNTIFS(B2:B9,\"Apples\",C2:C9,\"Tom\")", "1"),
        ("=COUNTIFS(C2:C9,\"Sarah\")", "4"),
        ("=AVERAGEIFS(A2:A9,C2:C9,\"Sarah\")", "13"),
        ("=AVERAGEIFS(A2:A9,C2:C9,\"Nobody\")", "#DIV/0!"),
        ("=MAXIFS(A2:A9,C2:C9,\"Tom\")", "22"),
        ("=MINIFS(A2:A9,C2:C9,\"Sarah\")", "3"),
        ("=MAXIFS(A2:A9,C2:C9,\"Nobody\")", "0"),
        // Ranges of different shapes don't line up.
        ("=SUMIFS(A2:A9,B2:B8,\"Apples\")", "#VALUE!"),
    ]);
    check(&[("A1", "3"), ("A2", "4"), ("A3", "8"), ("B1", "2"), ("B2", "6"), ("B3", "5"), ("C1", "x")], &[
        ("=SUMPRODUCT(A1:A3,B1:B3)", "70"),
        ("=SUMPRODUCT(A1:A3)", "15"),
        ("=SUMPRODUCT(A1:A3,B1:B2)", "#VALUE!"),
        // Text counts as zero.
        ("=SUMPRODUCT(A1:C1,A1:C1)", "13"),
    ]);
}

#[test]
fn lookups_and_choices() {
    let table = &[
        ("A1", "Axles"), ("B1", "Bearings"), ("C1", "Bolts"),
        ("A2", "4"), ("B2", "4"), ("C2", "9"),
        ("A3", "5"), ("B3", "7"), ("C3", "10"),
        ("A4", "6"), ("B4", "8"), ("C4", "11"),
    ];
    check(table, &[
        ("=HLOOKUP(\"Axles\",A1:C4,2,TRUE)", "4"),
        ("=HLOOKUP(\"Bearings\",A1:C4,3,FALSE)", "7"),
        ("=HLOOKUP(\"B\",A1:C4,3,TRUE)", "5"),
        ("=HLOOKUP(\"Bolts\",A1:C4,4)", "11"),
        ("=HLOOKUP(\"Bolts\",A1:C4,5)", "#REF!"),
        ("=ROWS(A1:C4)", "4"),
        ("=COLUMNS(A1:C4)", "3"),
    ]);
    for (f, want) in [
        ("=CHOOSE(2,\"a\",\"b\",\"c\")", "b"),
        ("=CHOOSE(4,\"a\",\"b\",\"c\")", "#VALUE!"),
        ("=IFS(1>2,\"x\",TRUE,\"y\")", "y"),
        ("=IFS(1>2,\"x\")", "#N/A"),
        ("=SWITCH(2,1,\"one\",2,\"two\",\"other\")", "two"),
        ("=SWITCH(9,1,\"one\",\"other\")", "other"),
        ("=SWITCH(9,1,\"one\")", "#N/A"),
    ] {
        assert_eq!(calc(f), want, "{f}");
    }
}

#[test]
fn statistics() {
    check(&[("A1", "3"), ("A2", "5"), ("A3", "3"), ("A4", "5"), ("A5", "4")], &[
        ("=LARGE(A1:A5,3)", "4"),
        ("=SMALL(A1:A5,4)", "5"),
        ("=SMALL(A1:A5,6)", "#NUM!"),
        ("=MEDIAN(A1:A5)", "4"),
    ]);
    assert_eq!(calc("=MEDIAN(1,2,3,4,5,6)"), "3.5");
    let strength: Vec<(String, String)> = [1345, 1301, 1368, 1322, 1310, 1370, 1318, 1350, 1303, 1299]
        .iter()
        .enumerate()
        .map(|(i, v)| (format!("A{}", i + 1), v.to_string()))
        .collect();
    let cells: Vec<(&str, &str)> = strength.iter().map(|(a, b)| (a.as_str(), b.as_str())).collect();
    check(&cells, &[
        ("=ROUND(STDEV(A1:A10),4)", "27.4639"),
        ("=ROUND(STDEV.S(A1:A10),4)", "27.4639"),
        ("=ROUND(STDEVP(A1:A10),4)", "26.0546"),
        ("=ROUND(VAR(A1:A10),4)", "754.2667"),
        ("=ROUND(VAR.P(A1:A10),2)", "678.84"),
    ]);
    check(&[("A2", "7"), ("A3", "3.5"), ("A4", "3.5"), ("A5", "1"), ("A6", "2")], &[
        ("=RANK(A3,A2:A6,1)", "3"),
        ("=RANK(A2,A2:A6)", "1"),
        ("=RANK.EQ(A4,A2:A6)", "2"),
        ("=RANK(9,A2:A6)", "#N/A"),
    ]);
}

#[test]
fn rounding_and_arithmetic() {
    for (f, want) in [
        ("=CEILING(2.5,1)", "3"),
        ("=CEILING(-2.5,-2)", "-4"),
        ("=CEILING(-2.5,2)", "-2"),
        ("=CEILING(1.5,0.1)", "1.5"),
        ("=CEILING(0.234,0.01)", "0.24"),
        ("=CEILING(2.5,-2)", "#NUM!"),
        ("=FLOOR(3.7,2)", "2"),
        ("=FLOOR(-2.5,-2)", "-2"),
        ("=FLOOR(2.5,-2)", "#NUM!"),
        ("=FLOOR(1.58,0.1)", "1.5"),
        ("=FLOOR(0.234,0.01)", "0.23"),
        ("=CEILING.MATH(24.3,5)", "25"),
        ("=CEILING.MATH(6.7)", "7"),
        ("=CEILING.MATH(-8.1,2)", "-8"),
        ("=CEILING.MATH(-5.5,2,-1)", "-6"),
        ("=FLOOR.MATH(24.3,5)", "20"),
        ("=FLOOR.MATH(6.7)", "6"),
        ("=FLOOR.MATH(-8.1,2)", "-10"),
        ("=FLOOR.MATH(-5.5,2,-1)", "-4"),
        ("=MROUND(10,3)", "9"),
        ("=MROUND(-10,-3)", "-9"),
        ("=MROUND(1.3,0.2)", "1.4"),
        ("=MROUND(5,-2)", "#NUM!"),
        ("=TRUNC(8.9)", "8"),
        ("=TRUNC(-8.9)", "-8"),
        ("=TRUNC(0.45,1)", "0.4"),
        ("=SIGN(-0.00001)", "-1"),
        ("=ROUND(LN(86),4)", "4.4543"),
        ("=LOG(8,2)", "3"),
        ("=LOG(100)", "2"),
        ("=ROUND(LOG10(86),4)", "1.9345"),
        ("=LN(0)", "#NUM!"),
        ("=ROUND(EXP(1),6)", "2.718282"),
        ("=EVEN(1.5)", "2"),
        ("=EVEN(3)", "4"),
        ("=EVEN(-1)", "-2"),
        ("=ODD(1.5)", "3"),
        ("=ODD(2)", "3"),
        ("=ODD(-1)", "-1"),
        ("=ODD(-2)", "-3"),
        ("=QUOTIENT(-10,3)", "-3"),
        ("=QUOTIENT(1,0)", "#DIV/0!"),
    ] {
        assert_eq!(calc(f), want, "{f}");
    }
}

#[test]
fn text_and_information() {
    for (f, want) in [
        ("=FIND(\"M\",\"Miriam McGovern\")", "1"),
        ("=FIND(\"m\",\"Miriam McGovern\")", "6"),
        ("=FIND(\"M\",\"Miriam McGovern\",3)", "8"),
        ("=FIND(\"z\",\"abc\")", "#VALUE!"),
        ("=REPT(\"*-\",3)", "*-*-*-"),
        ("=PROPER(\"this is a TITLE\")", "This Is A Title"),
        ("=PROPER(\"2-way street\")", "2-Way Street"),
        ("=PROPER(\"76BudGet\")", "76Budget"),
        ("=EXACT(\"word\",\"Word\")", "FALSE"),
        ("=CHAR(65)", "A"),
        ("=CODE(\"A\")", "65"),
        ("=CLEAN(CHAR(9)&\"x\")", "x"),
        ("=ISERR(NA())", "FALSE"),
        ("=ISERR(1/0)", "TRUE"),
        ("=ISLOGICAL(TRUE)", "TRUE"),
        ("=ISNONTEXT(1)", "TRUE"),
        ("=ISEVEN(-1)", "FALSE"),
        ("=ISODD(5)", "TRUE"),
        ("=N(TRUE)", "1"),
        ("=N(\"7\")", "0"),
        ("=XOR(TRUE,TRUE)", "FALSE"),
        ("=XOR(1>0,2<1)", "TRUE"),
    ] {
        assert_eq!(calc(f), want, "{f}");
    }
    check(&[("A1", "a"), ("A3", "c")], &[
        ("=TEXTJOIN(\", \",TRUE,A1:A3)", "a, c"),
        ("=TEXTJOIN(\", \",FALSE,A1:A3)", "a, , c"),
    ]);
}

#[test]
fn working_days() {
    for (f, want) in [
        ("=DAYS(DATE(2021,3,15),DATE(2021,2,1))", "42"),
        ("=NETWORKDAYS(DATE(2012,10,1),DATE(2013,3,1))", "110"),
        ("=NETWORKDAYS(DATE(2013,3,1),DATE(2012,10,1))", "-110"),
        ("=WORKDAY(DATE(2008,10,1),151)", "39933"),
        ("=WORKDAY(DATE(2008,10,6),-1)", "39724"),
    ] {
        assert_eq!(calc(f), want, "{f}");
    }
    let hol = &[("B1", "=DATE(2008,11,26)"), ("B2", "=DATE(2008,12,4)"), ("B3", "=DATE(2009,1,21)"), ("C1", "=DATE(2012,11,22)")];
    check(hol, &[
        ("=WORKDAY(DATE(2008,10,1),151,B1:B3)", "39938"), // 5 May 2009
        ("=NETWORKDAYS(DATE(2012,10,1),DATE(2013,3,1),C1)", "109"),
    ]);
}

#[test]
fn finance() {
    for (f, want) in [
        ("=ROUND(PMT(0.08/12,10,10000),2)", "-1037.03"),
        ("=ROUND(PMT(0.08/12,10,10000,0,1),2)", "-1030.16"),
        ("=PMT(0,10,1000)", "-100"),
        ("=ROUND(FV(0.06/12,10,-200,-500,1),2)", "2581.4"),
        ("=ROUND(FV(0.11/12,35,-2000,,1),2)", "82846.25"),
        ("=ROUND(PV(0.08/12,12*20,500),2)", "-59777.15"),
        ("=ROUND(NPV(0.1,-10000,3000,4200,6800),2)", "1188.44"),
    ] {
        assert_eq!(calc(f), want, "{f}");
    }
    let flows = &[("A1", "-70000"), ("A2", "12000"), ("A3", "15000"), ("A4", "18000"), ("A5", "21000"), ("A6", "26000")];
    check(flows, &[("=ROUND(IRR(A1:A6),4)", "0.0866"), ("=ROUND(IRR(A1:A5),4)", "-0.0212"), ("=IRR(A2:A3)", "#NUM!")]);
}

#[test]
fn newer_functions_get_their_file_prefix() {
    assert_eq!(add_future_prefixes("RANK.EQ(A1,A1:A5)+MAXIFS(A1:A5,B1:B5,1)"), "_xlfn.RANK.EQ(A1,A1:A5)+_xlfn.MAXIFS(A1:A5,B1:B5,1)");
}

fn name(n: &str, formula: &str, sheet: Option<u32>) -> xlsx_base_engine::validation::Name {
    xlsx_base_engine::validation::Name { name: n.into(), sheet, formula: formula.into() }
}

#[test]
fn a_new_workbooks_names_are_written_to_its_file() {
    let mut wb = book(&[("A1", "2"), ("B1", "=Rate*10")]);
    let _ = wb.set_defined_names(vec![name("Rate", "Sheet1!$A$1", None), name("Local", "Sheet1!$B$1", Some(0))]);
    let out = xlsx_base_engine::xlsx_write::export(None, &wb).unwrap();
    let xml = String::from_utf8(xlsx_base_engine::zip::Zip::open(&out).unwrap().read("xl/workbook.xml").unwrap()).unwrap();
    assert!(
        xml.contains(r#"</sheets><definedNames><definedName name="Rate">Sheet1!$A$1</definedName><definedName name="Local" localSheetId="0">Sheet1!$B$1</definedName></definedNames>"#),
        "{xml}"
    );
    // And they read back, so the formula still calculates.
    let back = xlsx_base_engine::xlsx::import(&out).unwrap().load();
    assert_eq!(back.value(0, 0, 1).display(), "20");
}

#[test]
fn defined_names_calculate_and_follow_their_cells() {
    let mut wb = book(&[("A1", "2"), ("B1", "10"), ("B2", "20"), ("B3", "30"), ("C1", "=Rate*10"), ("C2", "=SUM(Sales)"), ("C3", "=Tax*C2"), ("C4", "=Missing+1")]);
    // Before the names exist the formulas can't calculate…
    assert_eq!(wb.value(0, 0, 2).display(), "#NAME?");
    // …and once they're defined (a cell, a range, a constant), they do.
    let _ = wb.set_defined_names(vec![name("Rate", "Sheet1!$A$1", None), name("Sales", "Sheet1!$B$1:$B$3", None), name("Tax", "0.2", None)]);
    assert_eq!(wb.value(0, 0, 2).display(), "20");
    assert_eq!(wb.value(0, 1, 2).display(), "60");
    assert_eq!(wb.value(0, 2, 2).display(), "12");
    assert_eq!(wb.value(0, 3, 2).display(), "#NAME?");
    // Editing what a name refers to recalculates.
    wb.set(0, &[(0, 0, "3".into()), (1, 1, "25".into())]);
    assert_eq!(wb.value(0, 0, 2).display(), "30");
    assert_eq!(wb.value(0, 1, 2).display(), "65");
    // A row inserted inside the named range grows it, as in Excel; the formulas follow.
    wb.insert_rows(0, 1, 1).unwrap();
    wb.set(0, &[(1, 1, "5".into())]);
    assert_eq!(wb.value(0, 2, 2).display(), "70"); // SUM(Sales), now in C3
    assert_eq!(wb.value(0, 0, 2).display(), "30");
    // A name scoped to a sheet wins there over the workbook's.
    let _ = wb.set_defined_names(vec![name("Rate", "Sheet1!$A$1", None), name("Rate", "7", Some(0))]);
    assert_eq!(wb.value(0, 0, 2).display(), "70");
}

/// With XLSX_BASE_EXPORT_DIR set, writes `functions_check.xlsx`: the new
/// functions and a defined name over small data, with xlsx-base's results in
/// column C, for comparing with Excel's own (it recalculates on opening).
#[test]
fn new_functions_for_an_excel_check() {
    let Ok(dir) = std::env::var("XLSX_BASE_EXPORT_DIR") else { return };
    let mut wb = Workbook::new();
    let mut cells: Vec<(u32, u32, String)> = vec![];
    for (i, (q, p, who)) in [(5, "Apples", "Tom"), (4, "Apples", "Sarah"), (15, "Pears", "Tom"), (3, "Pears", "Sarah"), (22, "Plums", "Tom")].iter().enumerate() {
        let r = i as u32;
        cells.push((r, 4, q.to_string()));
        cells.push((r, 5, p.to_string()));
        cells.push((r, 6, who.to_string()));
    }
    let formulas = [
        "=SUMPRODUCT(E1:E5,E1:E5)", "=SUMIFS(E1:E5,F1:F5,\"P*\",G1:G5,\"Tom\")", "=COUNTIFS(G1:G5,\"Tom\")",
        "=AVERAGEIFS(E1:E5,G1:G5,\"Sarah\")", "=MAXIFS(E1:E5,G1:G5,\"Tom\")", "=MINIFS(E1:E5,G1:G5,\"Tom\")",
        "=HLOOKUP(\"Pears\",F3:F4,2,FALSE)", "=CHOOSE(2,\"a\",\"b\")", "=IFS(E1>10,\"big\",TRUE,\"small\")",
        "=SWITCH(F2,\"Apples\",1,\"Pears\",2,0)", "=LARGE(E1:E5,2)", "=SMALL(E1:E5,2)", "=MEDIAN(E1:E5)",
        "=STDEV.S(E1:E5)", "=VAR.P(E1:E5)", "=RANK.EQ(E3,E1:E5)", "=CEILING(2.5,-2)", "=FLOOR.MATH(-5.5,2,-1)",
        "=MROUND(1.3,0.2)", "=FIND(\"e\",F3)", "=PROPER(\"hello world\")", "=TEXTJOIN(\"-\",TRUE,F1:F3)",
        "=NETWORKDAYS(DATE(2026,1,1),DATE(2026,3,31))", "=WORKDAY(DATE(2026,11,23),10)", "=PMT(0.05/12,36,10000)",
        "=FV(0.04/12,60,-200)", "=NPV(0.08,E1:E5)", "=IRR(H1:H4)", "=Total*2", "=SUM(Quantities)",
    ];
    for (i, f) in formulas.iter().enumerate() {
        cells.push((i as u32, 0, f[1..].to_string()));
        cells.push((i as u32, 1, f.to_string()));
    }
    for (i, v) in ["-1000", "300", "400", "500"].iter().enumerate() {
        cells.push((i as u32, 7, v.to_string()));
    }
    wb.set(0, &cells);
    let _ = wb.set_defined_names(vec![name("Quantities", "Sheet1!$E$1:$E$5", None), name("Total", "Sheet1!$E$5", None)]);
    let out = xlsx_base_engine::xlsx_write::export(None, &wb).unwrap();
    std::fs::create_dir_all(&dir).unwrap();
    std::fs::write(format!("{dir}/functions_check.xlsx"), out).unwrap();
    let shown: Vec<String> = (0..formulas.len() as u32).map(|r| format!("{}\t{}", formulas[r as usize], wb.value(0, r, 1).display())).collect();
    std::fs::write(format!("{dir}/functions_check.txt"), shown.join("\n")).unwrap();
}

#[test]
fn references_worked_out_while_calculating() {
    let data: &[(&str, &str)] = &[("A1", "1"), ("A2", "2"), ("A3", "3"), ("A4", "4"), ("A5", "5"), ("B1", "A2")];
    check(data, &[
        ("=SUM(OFFSET(A1,1,0,3,1))", "9"),
        ("=OFFSET(A1,2,0)", "3"),
        ("=OFFSET(A1,-1,0)", "#REF!"),
        ("=OFFSET(A1,0,0,2,1)", "#VALUE!"),
        ("=INDIRECT(B1)", "2"),
        ("=SUM(INDIRECT(\"A1:A3\"))", "6"),
        ("=INDIRECT(\"R3C1\",FALSE)", "3"),
        ("=INDIRECT(\"Sheet1!A4\")", "4"),
        ("=INDIRECT(\"nonsense\")", "#REF!"),
        ("=ROWS(OFFSET(A1,0,0,4,2))", "4"),
        ("=MATCH(4,OFFSET(A1,0,0,5,1),0)", "4"),
        ("=ROW()", "1"),
        ("=COLUMN()", "26"),
        ("=ROW(C5)", "5"),
    ]);
    // They follow cells they don't name: changing A3 updates OFFSET(A1,2,0).
    let mut wb = book(&[("A1", "1"), ("A3", "3"), ("C1", "=OFFSET(A1,2,0)"), ("D1", "=C1*2")]);
    wb.set(0, &[(2, 0, "30".into())]);
    assert_eq!(wb.value(0, 0, 2).display(), "30");
    assert_eq!(wb.value(0, 0, 3).display(), "60");
}

#[test]
fn today_and_now_read_the_clock() {
    let mut wb = book(&[("A1", "=TODAY()"), ("A2", "=NOW()"), ("A3", "=A1+1")]);
    let changed = wb.set_clock(46349.75);
    assert_eq!(wb.value(0, 0, 0).display(), "46349");
    assert_eq!(wb.value(0, 1, 0).display(), "46349.75");
    assert_eq!(wb.value(0, 2, 0).display(), "46350");
    assert_eq!(changed.len(), 3);
}

#[test]
fn subtotal_leaves_out_subtotals_and_hidden_rows() {
    let mut wb = book(&[("A1", "1"), ("A2", "2"), ("A3", "3"), ("A4", "4"), ("A5", "=SUBTOTAL(9,A1:A4)"), ("B1", "=SUBTOTAL(9,A1:A5)"), ("B2", "=SUBTOTAL(109,A1:A4)"), ("B3", "=SUBTOTAL(1,A1:A4)"), ("B4", "=SUBTOTAL(3,A1:A5)")]);
    assert_eq!(wb.value(0, 4, 0).display(), "10");
    assert_eq!(wb.value(0, 0, 1).display(), "10"); // A5, a subtotal, is left out
    assert_eq!(wb.value(0, 2, 1).display(), "2.5");
    assert_eq!(wb.value(0, 3, 1).display(), "4");
    // Hiding row 2: 109 leaves it out, 9 still counts it.
    let ops = xlsx_base_engine::ops::Op::SetHidden { sheet: 0, axis: xlsx_base_engine::parse::Axis::Rows, lines: vec![(1, true)] };
    wb.apply(&ops).unwrap();
    assert_eq!(wb.value(0, 1, 1).display(), "8");
    assert_eq!(wb.value(0, 0, 1).display(), "10");
}

#[test]
fn arrays_inside_aggregates_and_lookups() {
    let data: &[(&str, &str)] = &[
        ("A1", "East"), ("A2", "West"), ("A3", "East"), ("A4", "North"),
        ("B1", "Apples"), ("B2", "Apples"), ("B3", "Pears"), ("B4", "Pears"),
        ("C1", "10"), ("C2", "20"), ("C3", "30"), ("C4", "40"),
    ];
    check(data, &[
        ("=SUMPRODUCT((A1:A4=\"East\")*C1:C4)", "40"),
        ("=SUMPRODUCT((A1:A4=\"East\")*(B1:B4=\"Pears\"),C1:C4)", "30"),
        ("=SUM(C1:C4*2)", "200"),
        ("=SUM(IF(A1:A4=\"East\",C1:C4,0))", "40"),
        ("=MAX(IF(B1:B4=\"Pears\",C1:C4))", "40"),
        ("=INDEX(C1:C4,MATCH(1,(A1:A4=\"North\")*(B1:B4=\"Pears\"),0))", "40"),
        ("=SUM(LEN(A1:A4))", "17"),
        ("=COUNT(IF(ISNUMBER(C1:C4),1))", "4"),
        ("=SUM(A1:A2*C1:C3)", "#N/A"),
    ]);
}

#[test]
fn edge_cases_found_in_real_files() {
    let cells = [("A1", "=1/0"), ("A2", "=NA()"), ("A3", "=1/0"), ("A4", "x"), ("B1", "text")];
    check(
        &cells,
        &[
            // An error as a condition counts that error only.
            ("=COUNTIF(A1:A4,1/0)", "2"),
            ("=COUNTIF(A1:A4,\"#N/A\")", "1"),
            ("=COUNTIF(A1:A4,\"<>#N/A\")", "3"),
            // No numbers at all: 0, not the empty product.
            ("=PRODUCT(B1)", "0"),
            ("=PRODUCT(B1,2)", "2"),
            ("=FLOOR(1,0)", "#DIV/0!"),
            ("=FLOOR(0,0)", "0"),
            ("=CEILING(1,0)", "0"),
            ("=LOG(0,1)", "#NUM!"),
            ("=LOG(5,1)", "#DIV/0!"),
            ("=TEXT(TRUE,\";;;-@-\")", "-TRUE-"),
            ("=TEXT(5,\"\")", ""),
        ],
    );
}

#[test]
fn xlookup_binary_search_and_several_result_columns() {
    // Ascending, with text where numbers belong: Excel's binary search
    // treats text as greater than any number, so it lands on B3.
    let up = [("B2", "0.1"), ("B3", "0.22"), ("B4", "0.24"), ("B5", "0.32"), ("C2", "9700"), ("C3", "abc"), ("C4", "abc"), ("C5", "160726")];
    check(&up, &[("=XLOOKUP(46523,C2:C5,B2:B5,0,1,2)", "0.22"), ("=XLOOKUP(46523,C2:C5,B2:B5,0,1,1)", "0.32")]);
    let down = [("B2", "0.37"), ("B3", "0.24"), ("B4", "0.22"), ("C2", "510300"), ("C3", "84200"), ("C4", "39475")];
    check(&down, &[("=XLOOKUP(46523,C2:C4,B2:B4,0,1,-2)", "0.24"), ("=XLOOKUP(46523,C2:C4,B2:B4,0,-1,-2)", "0.22"), ("=XLOOKUP(84200,C2:C4,B2:B4,0,0,-2)", "0.24")]);
    // A whole row of results would spill; the cell shows the first.
    check(&[("A1", "k"), ("B1", "first"), ("C1", "second")], &[("=XLOOKUP(\"k\",A1:A1,B1:C1)", "first")]);
}

#[test]
fn dates_in_a_workbook_that_counts_from_1904() {
    let mut wb = book(&[("A1", "=DATE(1904,1,1)"), ("A2", "=TEXT(1462,\"yyyy-mm-dd ddd\")"), ("A3", "=WEEKDAY(0)"), ("A4", "=YEAR(35000)")]);
    let at = |wb: &Workbook, a1: &str| {
        let r = parse_ref(a1).unwrap();
        wb.value(0, r.row, r.col).display()
    };
    assert_eq!(at(&wb, "A2"), "1904-01-01 Fri");
    wb.set_date1904(true);
    let shown = [at(&wb, "A1"), at(&wb, "A2"), at(&wb, "A3"), at(&wb, "A4")];
    wb.set_date1904(false);
    assert_eq!(shown, ["0", "1908-01-02 Thu", "6", "1999"]);
    assert_eq!(at(&wb, "A1"), "1462");
}
