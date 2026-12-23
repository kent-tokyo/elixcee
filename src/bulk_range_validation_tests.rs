use super::*;

#[test]
fn validate_range_addr_accepts_a_normal_range() {
    assert_eq!(validate_range_addr("A1:C5").unwrap(), ((1, 1), (5, 3)));
}

#[test]
fn validate_range_addr_accepts_a_bare_single_cell() {
    assert_eq!(validate_range_addr("B2").unwrap(), ((2, 2), (2, 2)));
}

#[test]
fn validate_range_addr_strips_dollar_signs() {
    assert_eq!(validate_range_addr("$A$1:$C$5").unwrap(), ((1, 1), (5, 3)));
}

#[test]
fn validate_range_addr_rejects_multi_area() {
    let err = validate_range_addr("A1:B2,D1:E2").unwrap_err();
    assert!(err.contains("multi-area"), "{err:?}");
}

#[test]
fn validate_range_addr_rejects_malformed_input() {
    assert!(validate_range_addr("!!").is_err());
    assert!(validate_range_addr("").is_err());
}

#[test]
fn validate_range_addr_rejects_a_reversed_range() {
    let err = validate_range_addr("C3:A1").unwrap_err();
    assert!(err.contains("reversed"), "{err:?}");
}

#[test]
fn validate_range_addr_rejects_row_or_col_zero() {
    assert!(validate_range_addr("A0").is_err());
    assert!(validate_range_addr("A0:B1").is_err());
}

#[test]
fn check_grid_shape_accepts_an_exact_match() {
    check_grid_shape((2, 3), &[3, 3]).unwrap();
}

#[test]
fn check_grid_shape_rejects_ragged_input() {
    let err = check_grid_shape((2, 3), &[3, 2]).unwrap_err();
    assert!(err.contains("ragged"), "{err:?}");
}

#[test]
fn check_grid_shape_rejects_a_shape_mismatch() {
    let err = check_grid_shape((2, 3), &[2, 2]).unwrap_err();
    assert!(err.contains("2x3"), "{err:?}");
    assert!(err.contains("2x2"), "{err:?}");
}

#[test]
fn check_grid_shape_on_empty_input_does_not_panic() {
    let err = check_grid_shape((2, 3), &[]).unwrap_err();
    assert!(err.contains("0x0"), "{err:?}");
}
