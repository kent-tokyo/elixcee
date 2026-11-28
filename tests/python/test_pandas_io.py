"""elixcee.pandas read_excel/to_excel, checked against pandas' own openpyxl engine.

Skips (and says so) when pandas is not installed.
"""

from __future__ import annotations

import os
import tempfile


def main() -> None:
    try:
        import numpy as np
        import pandas as pd
    except ImportError:
        print("pandas not installed: elixcee.pandas checks skipped")
        return
    import elixcee.pandas as xp

    try:
        import openpyxl  # noqa: F401  (pandas' reference engine)
        have_openpyxl = True
    except ImportError:
        have_openpyxl = False

    df = pd.DataFrame({
        "id": [1, 2, 3],
        "name": ["a", None, "c"],
        "price": [1.5, np.nan, 3.25],
        "when": pd.to_datetime(["2024-01-02 00:00:00", None, "2024-03-04 05:06:07"]),
        "flag": [True, False, True],
    })
    with tempfile.TemporaryDirectory() as tmp:
        path = os.path.join(tmp, "frame.xlsx")
        xp.to_excel(df, path, sheet_name="Data", index=False, freeze_panes=(1, 0))
        ours = xp.read_excel(path, sheet_name="Data")
        pd.testing.assert_frame_equal(ours, df)
        if have_openpyxl:
            pd.testing.assert_frame_equal(pd.read_excel(path, sheet_name="Data"), df)

        # Index, several sheets, usecols/nrows/skiprows/header=None.
        indexed = df.set_index("id")
        two = os.path.join(tmp, "two.xlsx")
        xp.to_excel({"One": indexed, "Two": df.head(1)}, two)
        sheets = xp.read_excel(two, sheet_name=None)
        assert list(sheets) == ["One", "Two"], list(sheets)
        pd.testing.assert_frame_equal(xp.read_excel(two, index_col=0), indexed)
        assert list(xp.read_excel(two, usecols="A:B").columns) == ["id", "name"]
        assert list(xp.read_excel(two, usecols=["price"]).columns) == ["price"]
        assert len(xp.read_excel(two, nrows=2)) == 2
        raw = xp.read_excel(two, header=None)
        assert raw.iloc[0, 0] == "id" and raw.iloc[1, 0] == 1, raw
        assert xp.read_excel(two, skiprows=1, header=None).iloc[0, 0] == 1
        assert list(xp.read_excel(two, sheet_name=1).columns)[0] == "Unnamed: 0"

        if have_openpyxl:
            # Files pandas itself wrote read back identically.
            ref = os.path.join(tmp, "ref.xlsx")
            indexed.to_excel(ref)
            pd.testing.assert_frame_equal(
                xp.read_excel(ref, index_col=0), pd.read_excel(ref, index_col=0)
            )
            pd.testing.assert_frame_equal(
                pd.read_excel(two, sheet_name="One", index_col=0),
                pd.read_excel(ref, index_col=0),
            )

        # Formulas: read_excel returns computed values; recalculate=True
        # computes them when the file has no cached result.
        import elixcee
        vm = elixcee.Vm()
        vm.set_cell(1, 1, "x")
        vm.set_cell(1, 2, "y")
        vm.set_cell(2, 1, 4)
        vm.set_cell_formula(2, 2, "=A2*10")
        formulas = os.path.join(tmp, "formulas.xlsx")
        vm.save_workbook(formulas)
        assert xp.read_excel(formulas, recalculate=True)["y"].tolist() == [40]
    print("elixcee.pandas ok")


if __name__ == "__main__":
    main()
