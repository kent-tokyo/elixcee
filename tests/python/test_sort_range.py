"""Vm.sort_range: one key, several keys, left-to-right, case and Excel's type order."""

from __future__ import annotations

import elixcee


def column(vm: elixcee.Vm, addr: str) -> list[object]:
    return [row[0] for row in vm.get_range(addr)]


def table() -> elixcee.Vm:
    vm = elixcee.Vm()
    vm.set_range(
        "A1:C6",
        [
            ["Name", "Dept", "Score"],
            ["Ito", "Sales", 70],
            ["Abe", "Dev", 90],
            ["Kato", "Sales", 85],
            ["Sato", "Dev", 60],
            ["Ueda", "Sales", 70],
        ],
    )
    return vm


def main() -> None:
    # The original single-key form still works, by position and by name.
    vm = table()
    vm.sort_range("A1:C6", 3, True, True)
    assert column(vm, "C1:C6") == ["Score", 90, 85, 70, 70, 60], vm.get_range("A1:C6")
    vm = table()
    vm.sort_range("A2:C6", key_col=1)
    assert column(vm, "A2:A6") == ["Abe", "Ito", "Kato", "Sato", "Ueda"]

    # Several keys: department ascending, then score descending.
    vm = table()
    vm.sort_range("A1:C6", keys=[2, (3, True)], header=True)
    assert column(vm, "A2:A6") == ["Abe", "Sato", "Kato", "Ito", "Ueda"], vm.get_range("A1:C6")

    # Left to right: the columns move, keyed on row 1; the header column stays.
    vm = elixcee.Vm()
    vm.set_range("A1:D2", [["key", 9, 4, 6], ["val", "x", "y", "z"]])
    vm.sort_range("A1:D2", keys=[1], header=True, left_to_right=True)
    assert vm.get_range("A1:D2") == [["key", 4, 6, 9], ["val", "y", "z", "x"]], vm.get_range("A1:D2")

    # Case and Excel's type order (numbers, text, logicals; blanks last).
    vm = elixcee.Vm()
    vm.set_range("A1:A4", [["B"], ["a"], ["A"], ["b"]])
    vm.sort_range("A1:A4", 1, match_case=True)
    assert column(vm, "A1:A4") == ["a", "A", "b", "B"], column(vm, "A1:A4")
    vm = elixcee.Vm()
    vm.set_range("A1:A5", [[True], ["x"], [None], [3], [1]])
    vm.sort_range("A1:A5", 1)
    assert column(vm, "A1:A5") == [1, 3, "x", True, None], column(vm, "A1:A5")

    # Bad input is a ValueError.
    for kwargs in (
        {"key_col": 4},
        {"keys": [1, 4]},
        {},
        {"key_col": 1, "keys": [1]},
        {"keys": ["A"]},
        {"keys": [7], "left_to_right": True},
    ):
        try:
            table().sort_range("A1:C6", **kwargs)
        except ValueError:
            pass
        else:
            raise AssertionError(f"expected ValueError for {kwargs}")

    print("sort_range: ok")


if __name__ == "__main__":
    main()
