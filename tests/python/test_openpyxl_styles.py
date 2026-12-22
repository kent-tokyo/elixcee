"""elixcee.openpyxl styles, file objects, validation, formats and tables,
verified by reopening the output with openpyxl."""

from __future__ import annotations

import io
import os
import tempfile

import openpyxl as real

import elixcee.openpyxl as ox
from elixcee.openpyxl.styles import Font, PatternFill, Border, Side, Alignment, Protection
from elixcee.openpyxl.worksheet.datavalidation import DataValidation
from elixcee.openpyxl.worksheet.table import Table, TableStyleInfo
from elixcee.openpyxl.formatting.rule import CellIsRule, FormulaRule, ColorScaleRule, DataBarRule

def main(path: str) -> None:
    wb=ox.Workbook(); ws=wb.active
    ws.append(["a","b"]); ws.append([1,2]); ws.append([3,4])
    c=ws["A1"]; assert c.font==Font(name="Calibri",size=11), c.font
    c.font=Font(bold=True,color="FF0000",size=14); c.fill=PatternFill("solid",fgColor="00FF00")
    c.border=Border(left=Side("thin",color="000000"),bottom=Side("thick")); c.alignment=Alignment(horizontal="center",wrap_text=True)
    c.protection=Protection(locked=False)
    assert c.font.bold and c.fill.fill_type=="solid" and c.border.left.style=="thin" and c.alignment.wrapText
    ws["B1"].font=c.font.copy(italic=True)
    dv=DataValidation(type="list",formula1='"x,y"',allow_blank=True); ws.add_data_validation(dv); dv.add("C1:C5")
    ws.conditional_formatting.add("A2:A3",CellIsRule(operator="greaterThan",formula=["2"],fill=PatternFill("solid",end_color="FFC7CE")))
    ws.conditional_formatting.add("B2:B3",ColorScaleRule(start_type="min",start_color="FFFFFF",end_type="max",end_color="FF0000"))
    ws.conditional_formatting.add("B2:B3",DataBarRule(start_type="min",end_type="max",color="638EC6"))
    ws.add_table(Table(displayName="T1",ref="A1:B3",tableStyleInfo=TableStyleInfo(name="TableStyleMedium9")))
    b=io.BytesIO(); wb.save(b)
    wb.save(path)
    def check(src):
        r=real.load_workbook(src); s=r.active; a=s["A1"]
        assert a.font.b and a.font.sz==14 and a.font.color.rgb.endswith("FF0000"), a.font
        assert a.fill.fgColor.rgb.endswith("00FF00"), a.fill
        assert a.border.left.style=="thin" and a.border.bottom.style=="thick"
        assert a.alignment.horizontal=="center" and a.alignment.wrap_text
        assert a.protection.locked is False
        assert s["B1"].font.i and s["B1"].font.b
        assert [str(d.sqref) for d in s.data_validations.dataValidation]==["C1:C5"]
        assert len(s.conditional_formatting)==2
        assert s.tables["T1"].ref=="A1:B3"
    check(io.BytesIO(b.getvalue())); check(path)
    # load through a file object, read styles back, edit, save twice
    with open(path,"rb") as f: w2=ox.load_workbook(f)
    s=w2.active; a=s["A1"]
    assert a.font.bold and a.font.size==14 and a.font.color.rgb=="FFFF0000", a.font
    assert a.border.bottom.style=="thick" and a.alignment.horizontal=="center" and not a.protection.locked
    assert "T1" in s.tables
    a.font=a.font.copy(bold=False); a.fill=PatternFill(); a.border=Border()
    s["B2"]=99
    out=io.BytesIO(); w2.save(out)
    r=real.load_workbook(io.BytesIO(out.getvalue())).active
    assert not r["A1"].font.b and r["A1"].fill.fill_type is None and r["A1"].border.left.style is None, (r["A1"].font, r["A1"].fill, r["A1"].border)
    assert r["B2"].value==99
    # loaded openpyxl file: theme colors read as None; style read
    p=real.Workbook(); q=p.active; q["A1"]="x"; q["A1"].font=real.styles.Font(u="single",name="Arial")
    q["A1"].border=real.styles.Border(top=real.styles.Side("dashed",color="112233"))
    bb=io.BytesIO(); p.save(bb); bb.seek(0)
    w3=ox.load_workbook(bb); x=w3.active["A1"]
    assert x.font.underline=="single" and x.font.name=="Arial" and x.border.top.color.rgb=="FF112233", (x.font,x.border)
    try: x.font.bold=True; raise SystemExit("mutable")
    except AttributeError: pass
    assert ox.Workbook().active["A1"].fill==PatternFill()
    print("openpyxl styles: ok")


if __name__ == "__main__":
    with tempfile.TemporaryDirectory() as directory:
        main(os.path.join(directory, "out.xlsx"))
