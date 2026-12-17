"""Statements elixcee does not model are reported, never silently dropped."""

import elixcee

SRC = """Sub Main()
    Range("A1").Value = 1
    For i = 1 To 3
        Beep
    Next
    Range("A1:B2").Comment.Visible = True
    Range("A2").Value = 2
End Sub
"""


def test_skipped_lists_unmodeled_statements():
    vm = elixcee.Vm()
    vm.run(SRC, "Main")
    skipped = vm.skipped
    assert [s["line"] for s in skipped] == [4, 6], skipped
    assert skipped[0]["code"] == "I1002"
    assert "beep" in skipped[0]["reason"]
    assert skipped[0]["count"] == 3
    assert skipped[1]["count"] == 1
    assert vm.get_cell(2, 1) == 2

    vm.run("Sub Main()\n    x = 1\nEnd Sub\n", "Main")
    assert vm.skipped == []


def test_fail_on_unsupported_raises():
    vm = elixcee.Vm()
    assert vm.fail_on_unsupported is False
    vm.fail_on_unsupported = True
    try:
        vm.run(SRC, "Main")
    except RuntimeError as error:
        assert "Unsupported" in str(error), error
    else:
        raise AssertionError("expected RuntimeError")
    assert vm.last_termination_class == "runtime_error"
    assert vm.get_cell(2, 1) is None


def main():
    test_skipped_lists_unmodeled_statements()
    test_fail_on_unsupported_raises()
    print("skipped statement reporting ok")


if __name__ == "__main__":
    main()
