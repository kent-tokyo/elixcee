use super::normalize_range_span;

#[test]
fn reversed_spans_are_put_in_order() {
    assert_eq!(normalize_range_span("D2:B1"), "B1:D2");
    assert_eq!(normalize_range_span("B2:D1"), "B1:D2");
    assert_eq!(normalize_range_span("$D$2:$B$1"), "B1:D2");
    assert_eq!(normalize_range_span("3:1"), "1:3");
    assert_eq!(normalize_range_span("C:A"), "A:C");
    assert_eq!(normalize_range_span("AA:Z"), "Z:AA");
    assert_eq!(normalize_range_span("Data!C3:A1,E2:E1"), "Data!A1:C3,E1:E2");
}

#[test]
fn ordered_or_unparsed_addresses_are_unchanged() {
    for addr in [
        "A1",
        "A1:B2",
        "$A$1:$B$2",
        "1:3",
        "A:C",
        "Z:AA",
        "Sales[Amount]",
        "x:1",
    ] {
        assert_eq!(normalize_range_span(addr), addr);
    }
}
