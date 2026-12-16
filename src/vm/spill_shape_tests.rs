//! The rectangle each dynamic-array function spills into, from a sheet
//! with A1:A6 = 3,1,4,2,0,3 and B1:B6 = 2,4,...,12 and the formula in D1.

use super::*;

const CASES: &[(&str, u32, u32)] = &[
    ("=SEQUENCE(3)", 3, 1),
    ("=SEQUENCE(2,3)", 2, 3),
    ("=SEQUENCE(A1+1,B1)", 4, 2),
    ("=RANDARRAY(2,2)", 2, 2),
    ("=TRANSPOSE(A1:B3)", 2, 3),
    ("=TRANSPOSE({1,2,3})", 3, 1),
    ("=FREQUENCY(A1:A6,{1,3})", 3, 1),
    ("=FREQUENCY(A1:A6,SEQUENCE(2))", 3, 1),
    ("=LINEST(B1:B6,A1:A6)", 1, 2),
    ("=LINEST(B1:B6,A1:A6,TRUE,TRUE)", 5, 2),
    ("=LINEST(B1:B6,A1:B6)", 1, 3),
    ("=LINEST(B1:B6,SEQUENCE(6,2))", 1, 1),
    ("=LINEST(B1:B6)", 1, 2),
    ("=LOGEST(B1:B6,A1:A6,TRUE,TRUE)", 5, 2),
    ("=TREND(B1:B6,A1:A6)", 6, 1),
    ("=TREND(B1:B6,A1:A6,{7;8})", 2, 1),
    ("=TREND(B1:B6,A1:A6,SEQUENCE(3))", 3, 1),
    ("=GROWTH(B1:B6,A1:A6,A1:A2)", 2, 1),
    ("=GROWTH(B1:B6)", 6, 1),
    ("=MODE.MULT(A1:A6)", 1, 1),
    ("=MODE.MULT({1,1,2,2})", 2, 1),
    ("=FILTER(A1:B6,A1:A6>1)", 4, 2),
    ("=FILTER(A1:B6,{1,0})", 1, 1),
    (r#"=FILTER(A1:A6,A1:A6>10,"none")"#, 1, 1),
    ("=INDEX(A1:B6,0,1)", 6, 1),
    ("=INDEX(A1:B6,2,0)", 1, 2),
    ("=INDEX(A1:B6,0,0)", 6, 2),
    ("=INDEX(A1:B6,A1,0)", 1, 2),
    (r#"=INDEX(A1:B6,"x",0)"#, 1, 1),
    ("=SORT(A1:B6)", 6, 2),
    ("=SORT(A1:B6,2,-1,FALSE)", 6, 2),
    ("=SORT({3,1,2},1,1,TRUE)", 1, 3),
    ("=SORTBY(A1:A6,B1:B6,-1)", 6, 1),
    ("=UNIQUE(A1:A6)", 5, 1),
    ("=UNIQUE(A1:B6,TRUE)", 6, 2),
    ("=UNIQUE(A1:A6,FALSE,TRUE)", 4, 1),
    ("=UNIQUE({1,2,2,3},TRUE)", 1, 3),
    ("=TAKE(A1:B6,2)", 2, 2),
    ("=TAKE(A1:B6,-2,1)", 2, 1),
    ("=TAKE(SEQUENCE(5),3)", 3, 1),
    ("=DROP(A1:B6,2)", 4, 2),
    ("=DROP(A1:B6,-1,1)", 5, 1),
    ("=DROP(SEQUENCE(4,3),1,1)", 3, 2),
    ("=MAKEARRAY(2,3,LAMBDA(r,c,r*c))", 2, 3),
    ("=MAKEARRAY(A1,2,LAMBDA(r,c,r))", 3, 2),
    ("=SEQUENCE(-1)", 1, 1),
    ("=TAKE(A1:B6,0)", 1, 1),
    ("=A1:A3*B1:B3", 3, 1),
    ("=IF(A1:A3>1,1,0)", 3, 1),
    ("=MAP(A1:A3,LAMBDA(x,x*2))", 3, 1),
    ("=BYROW(A1:B6,LAMBDA(r,SUM(r)))", 6, 1),
    ("=BYCOL(A1:B6,LAMBDA(c,SUM(c)))", 1, 2),
    ("=SCAN(0,A1:A6,LAMBDA(a,b,a+b))", 6, 1),
    ("=LET(x,A1:A3,x*2)", 3, 1),
    ("=LET(x,A1:B2,y,2,x*y)", 2, 2),
    ("=GROUPBY(A1:A6,B1:B6,SUM)", 6, 2),
    ("=GROUPBY(A1:A6,B1:B6,SUM,,0)", 5, 2),
    ("=PIVOTBY(A1:A6,B1:B6,B1:B6,SUM)", 7, 8),
    ("=SEQUENCE(,3)", 1, 3),
    ("=RANDARRAY(,2)", 1, 2),
    ("=TAKE(A1:B6,,1)", 6, 1),
    ("=DROP(A1:B6,,-1)", 6, 1),
    ("=CHOOSECOLS(A1:B6,1,2,1)", 6, 3),
    ("=CHOOSEROWS(A1:B6,1,3)", 2, 2),
    (r#"=TEXTSPLIT("a,b;c,d",",",";")"#, 2, 2),
    ("=TOCOL(A1:B6)", 12, 1),
    ("=TOROW(A1:B6)", 1, 12),
    ("=WRAPCOLS(A1:A6,4)", 4, 2),
    ("=WRAPROWS(SEQUENCE(5),2,0)", 3, 2),
    ("=VSTACK(A1:B2,A3:A4)", 4, 2),
    ("=HSTACK(A1:A3,B1:B2)", 3, 2),
    ("=FREQUENCY(A1:A6,5)", 2, 1),
    ("=MODE.MULT(A1:B6)", 3, 1),
    ("=TRANSPOSE(SEQUENCE(2,3))", 3, 2),
    ("=FILTER(SEQUENCE(4,2),{1;0;1;1})", 3, 2),
];

#[test]
fn dynamic_arrays_spill_into_excels_rectangle() {
    for &(formula, rows, cols) in CASES {
        let mut vm = Vm::new();
        for r in 1..=6u32 {
            vm.set_cell_value(r, 1, Variant::Integer(r as i64 * 3 % 5))
                .unwrap();
            vm.set_cell_value(r, 2, Variant::Integer(r as i64 * 2))
                .unwrap();
        }
        vm.set_cell_formula(1, 4, formula).unwrap();
        vm.recalculate_all_with_spills().unwrap();
        let cells = vm.get_sheet_cells("sheet1").unwrap();
        let (mut last_row, mut last_col) = (0, 0);
        for (&(r, c), cell) in cells {
            if c >= 4 && cell.value != Variant::Empty {
                last_row = last_row.max(r);
                last_col = last_col.max(c - 3);
            }
        }
        assert_eq!((last_row, last_col), (rows, cols), "{formula}");
    }
}
