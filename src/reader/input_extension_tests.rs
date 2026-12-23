use super::read_workbook;

#[test]
fn read_workbook_rejects_unsupported_extension_before_opening() {
    let error = match read_workbook("/definitely/not/there.numbers") {
        Ok(_) => panic!("unsupported extension should be rejected"),
        Err(error) => error,
    };
    assert_eq!(error, super::unsupported_input_extension());
}

#[test]
fn read_workbook_rejects_missing_extension_before_opening() {
    let error = match read_workbook("/definitely/not/there") {
        Ok(_) => panic!("missing extension should be rejected"),
        Err(error) => error,
    };
    assert_eq!(error, super::unsupported_input_extension());
}
