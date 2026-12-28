"""Password-protected workbooks, from the installed package."""

import pathlib

import elixcee

FIXTURES = pathlib.Path(__file__).resolve().parents[1] / "fixtures"
plain = (FIXTURES / "binary" / "styled.xlsx").read_bytes()

for name, password in [("agile", "pa55 パス"), ("standard", "secret")]:
    data = (FIXTURES / "encrypted" / f"{name}.xlsx").read_bytes()
    assert elixcee.decrypt_workbook(data, password) == plain, name
    try:
        elixcee.decrypt_workbook(data, "nope")
    except ValueError as error:
        assert str(error) == "wrong password", error
    else:
        raise AssertionError("a wrong password was accepted")

print("ok")
