"""Count which openpyxl API snippets a library runs with the same result.

Usage: python -I probe.py MODULE   (openpyxl, wolfxl or elixcee.openpyxl)

openpyxl reads back every saved file, so it must be installed. The snippets
lean on features outside elixcee.openpyxl's documented surface, so the score
is a list of gaps, not a share of all of openpyxl.
"""
import sys, importlib, io, datetime, traceback, tempfile, os, warnings
warnings.simplefilter("ignore")
lib=sys.argv[1]; import openpyxl as O
L=importlib.import_module(lib)
def sub(p):
    try: return importlib.import_module(lib+"."+p)
    except ImportError:
        o=L
        for x in p.split("."): o=getattr(o,x)
        return o
d=tempfile.mkdtemp()
def rt(wb,**k):
    p=os.path.join(d,"a.xlsx"); wb.save(p); return O.load_workbook(p,**k)
def new():
    wb=L.Workbook(); ws=wb.active
    for r in [["a","b","c"],[1,2,"x"],[3,4,"y"],[5,6,"z"]]: ws.append(r)
    return wb,ws
T={}
def t(f): T[f.__name__]=f; return f
def eq(a,b): assert a==b,(a,b)
@t
def read_only_mode():
    wb,ws=new(); p=d+"/r.xlsx"; wb.save(p); w=L.load_workbook(p,read_only=True); eq([r for r in w.active.iter_rows(values_only=True)][1],(1,2,"x")); w.close()
@t
def write_only_mode():
    wb=L.Workbook(write_only=True); ws=wb.create_sheet("S"); ws.append([1,2]); eq(rt(wb)["S"]["B1"].value,2)
@t
def write_only_cell():
    C=sub("cell").WriteOnlyCell; F=sub("styles").Font; wb=L.Workbook(write_only=True); ws=wb.create_sheet("S"); c=C(ws,value=3); c.font=F(bold=True); ws.append([c]); assert rt(wb)["S"]["A1"].font.b
@t
def named_style():
    S=sub("styles"); wb,ws=new(); n=S.NamedStyle(name="hl"); n.font=S.Font(bold=True); wb.add_named_style(n); ws["A1"].style="hl"; w=rt(wb); eq(w.active["A1"].style,"hl"); assert w.active["A1"].font.b
@t
def builtin_style():
    wb,ws=new(); ws["A1"].style="Good"; eq(rt(wb).active["A1"].style,"Good")
@t
def gradient_fill():
    S=sub("styles"); wb,ws=new(); ws["A1"].fill=S.GradientFill(stop=("000000","FFFFFF")); eq(rt(wb).active["A1"].fill.type,"linear")
@t
def pattern_fill_gray():
    S=sub("styles"); wb,ws=new(); ws["A1"].fill=S.PatternFill("gray125"); eq(rt(wb).active["A1"].fill.patternType,"gray125")
@t
def theme_color():
    S=sub("styles"); C=sub("styles.colors").Color; wb,ws=new(); ws["A1"].font=S.Font(color=C(theme=4)); eq(rt(wb).active["A1"].font.color.theme,4)
@t
def color_rgb_read():
    S=sub("styles"); wb,ws=new(); ws["A1"].font=S.Font(color="FF0000"); eq(ws["A1"].font.color.rgb,"00FF0000")
@t
def font_copy():
    from copy import copy; S=sub("styles"); wb,ws=new(); ws["A1"].font=S.Font(bold=True); ws["B1"].font=copy(ws["A1"].font); ws["B1"].fill=copy(ws["A1"].fill); ws["B1"].border=copy(ws["A1"].border); ws["B1"].alignment=copy(ws["A1"].alignment); assert rt(wb).active["B1"].font.b
@t
def _style_copy():
    from copy import copy; S=sub("styles"); wb,ws=new(); ws["A1"].font=S.Font(bold=True); ws["B1"]._style=copy(ws["A1"]._style); assert rt(wb).active["B1"].font.b
@t
def has_style():
    S=sub("styles"); wb,ws=new(); assert not ws["A1"].has_style; ws["A1"].font=S.Font(bold=True); assert ws["A1"].has_style
@t
def rich_border():
    S=sub("styles"); wb,ws=new(); s=S.Side(style="double",color="FF00FF00"); ws["A1"].border=S.Border(left=s,diagonal=s,diagonalUp=True); b=rt(wb).active["A1"].border; eq(b.diagonal.style,"double"); assert b.diagonalUp
@t
def color_scale():
    R=sub("formatting.rule"); wb,ws=new(); ws.conditional_formatting.add("A1:A9",R.ColorScaleRule(start_type="num",start_value=1,start_color="AA0000",end_type="num",end_value=9,end_color="00AA00")); r=rt(wb).active.conditional_formatting; eq([x for c in r for x in c.rules][0].type,"colorScale")
@t
def icon_set():
    R=sub("formatting.rule"); wb,ws=new(); ws.conditional_formatting.add("A1:A9",R.IconSetRule("3Arrows","percent",[0,33,67])); r=rt(wb).active.conditional_formatting; eq([x for c in r for x in c.rules][0].type,"iconSet")
@t
def rule_dxf():
    R=sub("formatting.rule"); S=sub("styles"); DX=sub("styles.differential").DifferentialStyle; wb,ws=new(); ws.conditional_formatting.add("A1:A9",R.Rule(type="duplicateValues",dxf=DX(font=S.Font(bold=True)))); r=rt(wb).active.conditional_formatting; eq([x for c in r for x in c.rules][0].type,"duplicateValues")
@t
def rule_text():
    R=sub("formatting.rule"); S=sub("styles"); DX=sub("styles.differential").DifferentialStyle; wb,ws=new(); ws.conditional_formatting.add("A1:A9",R.Rule(type="containsText",operator="containsText",text="x",formula=['NOT(ISERROR(SEARCH("x",A1)))'],dxf=DX(fill=S.PatternFill(bgColor="FFC7CE")))); eq([x for c in rt(wb).active.conditional_formatting for x in c.rules][0].type,"containsText")
@t
def translator():
    X=sub("formula.translate").Translator; eq(X("=SUM(A1:$B$2)",origin="C1").translate_formula("D2"),"=SUM(B2:$B$2)")
@t
def tokenizer():
    X=sub("formula").Tokenizer; assert len(X("=SUM(A1,2)").items)>=4
@t
def array_formula():
    A=sub("worksheet.formula").ArrayFormula; wb,ws=new(); ws["E1"]=A("E1:E3","=A2:A4*2"); eq(rt(wb).active["E1"].value.ref,"E1:E3")
@t
def data_table_autofilter():
    wb,ws=new(); ws.auto_filter.ref="A1:C4"; ws.auto_filter.add_filter_column(0,["1"]); a=rt(wb).active.auto_filter; eq(a.ref,"A1:C4"); eq(len(a.filterColumn),1)
@t
def sort_condition():
    wb,ws=new(); ws.auto_filter.ref="A1:C4"; ws.auto_filter.add_sort_condition("B2:B4"); assert rt(wb).active.auto_filter.sortState
@t
def utils_misc():
    U=sub("utils"); eq(U.range_boundaries("A1:C3"),(1,1,3,3)); eq(U.quote_sheetname("a b"),"'a b'"); eq(U.absolute_coordinate("A1"),"$A$1"); C=sub("utils.cell"); eq(C.coordinate_to_tuple("B3"),(3,2)); eq(C.coordinate_from_string("B3"),("B",3)); eq(list(C.rows_from_range("A1:B1")),[("A1","B1")]) ; eq(list(U.get_column_interval("A","C")),["A","B","C"])
@t
def utils_dataframe():
    import pandas as pd; f=sub("utils.dataframe").dataframe_to_rows; wb=L.Workbook()
    for r in f(pd.DataFrame({"a":[1,2]}),index=False): wb.active.append(r)
    eq(rt(wb).active["A3"].value,2)
@t
def utils_datetime():
    U=sub("utils.datetime"); eq(U.from_excel(45000),datetime.datetime(2023,3,15)); eq(U.to_excel(datetime.datetime(2023,3,15)),45000)
@t
def exceptions():
    E=sub("utils.exceptions"); 
    p=d+"/bad.xlsx"; open(p,"wb").write(b"no")
    try: L.load_workbook(p)
    except (E.InvalidFileException, __import__("zipfile").BadZipFile): return
@t
def hyperlink_read():
    wb,ws=new(); ws["A1"].hyperlink="https://e.com/"; p=d+"/h.xlsx"; wb.save(p); eq(L.load_workbook(p).active["A1"].hyperlink.target,"https://e.com/")
@t
def table_read():
    M=sub("worksheet.table"); wb,ws=new(); tb=M.Table(displayName="T1",ref="A1:C4"); tb.tableStyleInfo=M.TableStyleInfo(name="TableStyleMedium9",showRowStripes=True,showColumnStripes=True); ws.add_table(tb); w=rt(wb); eq(w.active.tables["T1"].tableStyleInfo.showColumnStripes,True)
@t
def cell_range():
    C=sub("worksheet.cell_range").CellRange; r=C("A1:B2"); r.expand(right=1); eq(r.coord,"A1:C2")
@t
def move_range():
    wb,ws=new(); ws["D1"]="=A2"; ws.move_range("D1:D1",rows=1,cols=0,translate=True); eq(rt(wb).active["D2"].value,"=A3")
@t
def cell_datatype():
    wb,ws=new(); eq(ws["A1"].data_type,"s"); eq(ws["A2"].data_type,"n"); ws["D1"]="=A2"; eq(ws["D1"].data_type,"f")
@t
def delete_cells_item():
    wb,ws=new(); del ws["A1"]; assert rt(wb).active["A1"].value is None
@t
def freeze_pane_obj():
    wb,ws=new(); ws.freeze_panes=ws["B2"]; eq(rt(wb).active.freeze_panes,"B2"); eq(ws.sheet_view.selection is not None,True)
@t
def chartsheet():
    C=sub("chart"); wb,ws=new(); cs=wb.create_chartsheet("Ch"); c=C.BarChart(); c.add_data(C.Reference(ws,min_col=1,min_row=1,max_row=4),titles_from_data=True); cs.add_chart(c); eq(len(rt(wb).chartsheets),1)
def chart(kind,extra=lambda c,C:None):
    C=sub("chart"); wb,ws=new(); c=getattr(C,kind)(); 
    if kind in("ScatterChart","BubbleChart"):
        k=dict(title="s"); 
        if kind=="BubbleChart": k["zvalues"]=C.Reference(ws,min_col=2,min_row=2,max_row=4)
        s=(C.Series if hasattr(C,"Series") else sub("chart.series").SeriesFactory)(C.Reference(ws,min_col=2,min_row=2,max_row=4),C.Reference(ws,min_col=1,min_row=2,max_row=4),**k); c.series.append(s)
    else: c.add_data(C.Reference(ws,min_col=1,max_col=3 if kind=="StockChart" else 2,min_row=1,max_row=4),titles_from_data=True)
    extra(c,C); ws.add_chart(c,"E5"); w=rt(wb); eq(len(w.active._charts),1); return w.active._charts[0]
for k in "BarChart3D LineChart3D PieChart3D AreaChart3D BubbleChart SurfaceChart ProjectedPieChart StockChart".split(): T["chart_"+k]=(lambda k=k: chart(k))
@t
def chart_combo_secondary():
    def x(c,C):
        l=C.LineChart(); l.add_data(C.Reference(c_ws[0],min_col=2,min_row=1,max_row=4),titles_from_data=True); l.y_axis.axId=200; l.y_axis.crosses="max"; c+=l
    C=sub("chart"); wb,ws=new(); c=C.BarChart(); c.add_data(C.Reference(ws,min_col=1,min_row=1,max_row=4),titles_from_data=True); l=C.LineChart(); l.add_data(C.Reference(ws,min_col=2,min_row=1,max_row=4),titles_from_data=True); l.y_axis.axId=200; l.y_axis.crosses="max"; c+=l; ws.add_chart(c,"E5"); eq(len(rt(wb).active._charts[0]._charts),2)
@t
def chart_series_style():
    r=chart("LineChart",lambda c,C:(setattr(c.series[0].graphicalProperties.line,"solidFill","FF0000"),setattr(c.series[0].graphicalProperties.line,"width",20000),setattr(c.series[0],"smooth",True))); f=r.series[0].graphicalProperties.line.solidFill; eq(getattr(f.srgbClr,"val",f.srgbClr),"FF0000")
@t
def chart_marker():
    r=chart("LineChart",lambda c,C:setattr(c.series[0].marker,"symbol","circle")); eq(r.series[0].marker.symbol,"circle")
@t
def chart_datalabels():
    D=sub("chart.label").DataLabelList
    def x(c,C): c.dataLabels=D(); c.dataLabels.showVal=True
    assert chart("BarChart",x).dataLabels.showVal
@t
def chart_axis_scaling():
    def x(c,C): c.y_axis.scaling.min=0; c.y_axis.scaling.max=50; c.y_axis.number_format="0.0"; c.y_axis.majorGridlines=None; c.x_axis.delete=False
    r=chart("BarChart",x); eq(r.y_axis.scaling.max,50); assert r.y_axis.majorGridlines is None
@t
def chart_datapoint():
    P=sub("chart.series").DataPoint
    def x(c,C): p=P(idx=1); p.graphicalProperties.solidFill="00FF00"; c.series[0].dPt.append(p)
    eq(len(chart("PieChart",x).series[0].dPt),1)
@t
def chart_trendline():
    X=sub("chart.trendline").Trendline
    eq(chart("ScatterChart",lambda c,C:setattr(c.series[0],"trendline",X(trendlineType="linear"))).series[0].trendline.trendlineType,"linear")
@t
def chart_loaded_list():
    C=sub("chart"); wb,ws=new(); c=C.BarChart(); c.add_data(C.Reference(ws,min_col=1,min_row=1,max_row=4)); ws.add_chart(c,"E5"); p=d+"/c.xlsx"; wb.save(p); eq(len(L.load_workbook(p).active._charts),1)
def png():
    import base64; return io.BytesIO(base64.b64decode("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg=="))
@t
def image_read():
    wb,ws=new(); ws.add_image(sub("drawing.image").Image(png()),"B2"); p=d+"/i.xlsx"; wb.save(p); eq(len(L.load_workbook(p).active._images),1)
@t
def custom_props():
    M=sub("packaging.custom"); wb,ws=new(); wb.custom_doc_props.append(M.StringProperty(name="k",value="v")); eq(rt(wb).custom_doc_props["k"].value,"v")
@t
def calc_props():
    wb,ws=new(); wb.calculation.fullCalcOnLoad=True; assert rt(wb).calculation.fullCalcOnLoad
@t
def template():
    wb,ws=new(); wb.template=True; wb.save(d+"/t.xltx"); assert O.load_workbook(d+"/t.xltx").template
@t
def scenario_dims():
    D=sub("worksheet.dimensions"); wb,ws=new(); ws.column_dimensions["A"]=D.ColumnDimension(ws,index="A",width=33); eq(rt(wb).active.column_dimensions["A"].width,33)
@t
def col_autosize():
    wb,ws=new(); ws.column_dimensions["A"].bestFit=True; ws.column_dimensions["A"].width=12
@t
def epoch1904():
    M=sub("utils.datetime"); wb,ws=new(); wb.epoch=M.CALENDAR_MAC_1904; ws["A1"]=datetime.datetime(2020,1,1); w=rt(wb); eq(w.active["A1"].value,datetime.datetime(2020,1,1)); eq(w.epoch,M.CALENDAR_MAC_1904)
@t
def iso_dates():
    wb,ws=new(); wb.iso_dates=True
@t
def ws_properties():
    M=sub("worksheet.properties"); wb,ws=new(); ws.sheet_properties=M.WorksheetProperties(filterMode=False); ws.sheet_properties.outlinePr=M.Outline(summaryBelow=False); eq(rt(wb).active.sheet_properties.outlinePr.summaryBelow,False)
@t
def header_first():
    wb,ws=new(); ws.oddHeader.left.text="x"; ws.oddHeader.left.size=14; ws.firstHeader.center.text="f"; ws.HeaderFooter.differentFirst=True; w=rt(wb).active; eq(w.firstHeader.center.text,"f"); eq(w.oddHeader.left.size,14)
@t
def pivots_kept():
    wb,ws=new(); eq(len(ws._pivots),0)
@t
def comments_size():
    C=sub("comments").Comment; wb,ws=new(); c=C("t","a"); c.width=300; c.height=80; ws["A1"].comment=c; eq(rt(wb).active["A1"].comment.text,"t")
@t
def protection_lock():
    S=sub("styles"); wb,ws=new(); ws["A1"].protection=S.Protection(locked=False,hidden=True); assert rt(wb).active["A1"].protection.hidden
@t
def error_values():
    wb,ws=new(); ws["A1"]="#N/A"; eq(rt(wb).active["A1"].data_type,"e")
@t
def illegal_char():
    E=sub("utils.exceptions").IllegalCharacterError; wb,ws=new()
    try: ws["A1"]="\x01"
    except E: return
    assert 0,"no error"
@t
def iter_cells_styles():
    wb,ws=new()
    for row in ws.iter_rows(min_row=1,max_row=1):
        for c in row: c.font=sub("styles").Font(name="Arial",size=9,italic=True,underline="single",strike=True,vertAlign="superscript")
    f=rt(wb).active["C1"].font; eq((f.name,f.sz,f.i,f.u,f.strike,f.vertAlign),("Arial",9,True,"single",True,"superscript"))
@t
def named_range_dest():
    D=sub("workbook.defined_name").DefinedName; wb,ws=new(); wb.defined_names["n"]=D("n",attr_text="Sheet!$A$1:$B$2"); eq(list(wb.defined_names["n"].destinations),[("Sheet","$A$1:$B$2")])
@t
def local_names_loaded():
    D=sub("workbook.defined_name").DefinedName; wb,ws=new(); ws.defined_names["n"]=D("n",attr_text="Sheet!$A$1"); p=d+"/n.xlsx"; wb.save(p); assert "n" in L.load_workbook(p).active.defined_names
@t
def encrypted():
    wb,ws=new(); wb.save(d+"/e.xlsx",password="p")
bad=[]
for n,f in T.items():
    try: f()
    except BaseException as e: bad.append(n+": "+type(e).__name__+" "+str(e)[:90])
print(lib,len(T)-len(bad),"/",len(T)); print("\n".join("  "+b for b in bad))
