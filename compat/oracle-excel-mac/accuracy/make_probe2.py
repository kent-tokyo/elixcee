#!/usr/bin/env python3
"""Writes accuracy-probe2.xlsx, a second set of formulas to compare with Excel.

Column Z of sheet Data holds one formula per row. Odd rows are for fixing
mismatches; even rows are held out, to measure how elixcee does on formulas
nobody has looked at.
"""
import datetime
import itertools
import os
import re
import sys

import openpyxl
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.formula import ArrayFormula
from openpyxl.worksheet.table import Table

F = []


def add(text):
    F.extend(line.strip() for line in text.strip().splitlines() if line.strip())


def each(template, *choices):
    for combo in itertools.product(*choices):
        F.append(template.format(*combo))


NUM = ["0", "1", "-1", "2.5", "-2.5", "1234.5678", "0.000123", "1E+15"]
SMALL = ["0.1", "1", "2.5", "7"]

# Rounding and integer math.
each("ROUND({},{})", ["2.675", "-1.0049999", "12345.6789", "0.5"], ["-2", "0", "2", "3"])
each("ROUNDUP({},{})", ["3.14159", "-3.14159", "1000.0000001"], ["-1", "0", "3"])
each("ROUNDDOWN({},{})", ["3.99999", "-3.99999", "4.35*100"], ["-1", "0", "2"])
each("TRUNC({},{})", ["8.9", "-8.9", "0.57*100"], ["0", "1"])
each("INT({})", ["-0.5", "1.9999999999999999", "0.1*3*10", "-7"])
each("MOD({},{})", ["10", "-10", "5.5", "0.3", "1E+12"], ["3", "-3", "0.1"])
each("QUOTIENT({},{})", ["17", "-17"], ["5", "-5", "0.5"])
each("CEILING({},{})", ["4.1", "-4.1"], ["2", "-2", "0.3"])
each("FLOOR({},{})", ["4.9", "-4.9"], ["2", "-2", "0.3"])
each("CEILING.MATH({},{},{})", ["6.3", "-6.3"], ["2", "-2"], ["0", "1"])
each("FLOOR.MATH({},{},{})", ["6.3", "-6.3"], ["2", "-2"], ["0", "1"])
each("ISO.CEILING({},{})", ["4.3", "-4.3"], ["2", "-2"])
each("EVEN({})", ["0", "1.1", "-1.1", "2"])
each("ODD({})", ["0", "1.1", "-1.1", "3"])
each("MROUND({},{})", ["10", "-10", "1.25", "99.5"], ["3", "0.5"])
each("POWER({},{})", ["2", "-8", "4", "0"], ["0.5", "-2", "3"])
each("LOG({},{})", ["100", "8", "0.5", "-1"], ["10", "2", "1"])
add("""
SQRT(-1)
SQRTPI(2)
EXP(710)
LN(0)
FACT(170)
FACT(171)
FACT(5.9)
FACTDOUBLE(9)
FACTDOUBLE(-1)
GCD(24,36,60)
GCD(A1:A5)
LCM(4,6,10)
COMBIN(50,6)
COMBINA(4,3)
PERMUT(10,3)
MULTINOMIAL(2,3,4)
SUMSQ(A1:A5)
PRODUCT(A1:A4)
SIGN(-0)
ABS(-1E-300)
PI()*1E15
RADIANS(270)
DEGREES(PI()/7)
SIN(PI())
COS(PI()/2)
TAN(PI()/4)
ATAN2(-1,-1)
ATAN2(0,0)
ASIN(2)
ACOS(-1)
SINH(30)
ATANH(0.999999)
ACOSH(0.5)
ROMAN(1999,4)
ROMAN(3999)
ARABIC("MCMXCIX")
BASE(255,2,12)
BASE(1E15,36)
DECIMAL("ZZ",36)
SERIESSUM(2,0,1,D1:D3)
SUBTOTAL(1,A1:A10)
SUBTOTAL(107,A1:A10)
AGGREGATE(4,6,M1:M6)
AGGREGATE(14,6,A1:A10/(A1:A10>3),2)
AGGREGATE(12,7,A1:A10)
""")

# Text.
TEXTS = ['"Hello World"', '""', '"  a  b  "', '"ABCabc123"', '"東京都渋谷区"', "12.50", "TRUE"]
each("LEN({})", TEXTS)
each("UPPER({})", TEXTS[:5])
each("PROPER({})", ['"john o\'neil-smith 3rd"', '"HELLO wORLD"', '"a1b2 c3"'])
each("TRIM({})", ['"  a   b  "', '"a"&CHAR(160)&"b"'])
each("LEFT({},{})", ['"abcdef"', "12345.6"], ["0", "2", "99", "-1"])
each("RIGHT({},{})", ['"abcdef"', "TRUE"], ["0", "3"])
each("MID({},{},{})", ['"abcdef"'], ["0", "1", "4", "10"], ["0", "2", "10"])
each("FIND({},{},{})", ['"a"', '"A"', '""'], ['"banana"'], ["1", "3", "9"])
each("SEARCH({},{})", ['"a?a"', '"*n"', '"~*"', '"NA"'], ['"banana"', '"a*b"'])
each("SUBSTITUTE({},{},{})", ['"aaaa"'], ['"a"', '"aa"'], ['"b"', '""'])
add("""
SUBSTITUTE("banana","a","o",2)
REPLACE("abcdef",2,3,"XY")
REPLACE("abc",10,1,"z")
REPT("ab",3.9)
REPT("a",-1)
EXACT("a","A")
EXACT(12,"12")
CONCATENATE("a",1,TRUE,1/3)
CONCAT(A1:A5)
CONCAT(F1:F5)
TEXTJOIN(",",TRUE,H1:H7)
TEXTJOIN(",",FALSE,H1:H7)
TEXTJOIN("-",TRUE,A1:A3,"x",5)
"a"&A1&B1
1/7&""
100000000000000000000&""
0.0000001&""
-0.000000000000000000001234&""
123456.789012345678&""
(1=1)&""
T("abc")
T(5)
N(TRUE)
VALUE("$1,234.50")
VALUE("(100)")
VALUE("1.5E3")
VALUE("12:34:56")
VALUE("2020/3/4")
VALUE("3/4/2020 6:00")
VALUE("1 1/2")
VALUE(" 42 ")
VALUE("42%")
VALUE("abc")
--"1,000"
"3"*"4"
"1/2"+0
CLEAN("a"&CHAR(10)&"b")
CHAR(65)
CODE("Abc")
UNICODE("€")
UNICHAR(128512)
ASC("ＡＢＣ１２３")
LENB("abc")
NUMBERVALUE("1.234,5",",",".")
NUMBERVALUE("  50 % ")
TEXTBEFORE("a-b-c","-",2)
TEXTAFTER("a-b-c","-",-1)
TEXTBEFORE("abc","z",1,0,0,"none")
""")
each(
    "TEXT({},\"{}\")",
    ["1234.567", "-0.5", "0", "44000.75"],
    ["0", "0.00", "#,##0", "0%", "0.00E+00", "000000", "#.##", "#,##0;(#,##0);-"],
)
each(
    "TEXT({},\"{}\")",
    ["44000.75", "1.5", "0.0007"],
    ["yyyy-mm-dd", "mmm d, yyyy", "dddd", "h:mm AM/PM", "[h]:mm:ss", "mm:ss.00"],
)

# Dates and times.
DATES = ["DATE(2024,2,28)", "DATE(2023,12,31)", "DATE(1900,1,1)", "45000"]
each("YEAR({})", DATES)
each("WEEKDAY({},{})", DATES, ["1", "2", "3", "11", "16"])
each("WEEKNUM({},{})", DATES[:3], ["1", "2", "21"])
each("ISOWEEKNUM({})", DATES)
each("EDATE({},{})", DATES[:2], ["1", "-12", "14"])
each("EOMONTH({},{})", DATES[:2] + ["DATE(2024,1,31)"], ["0", "1", "-1"])
each(
    "DATEDIF(DATE(2019,1,31),{},\"{}\")",
    ["DATE(2020,3,1)", "DATE(2024,2,29)"],
    ["Y", "M", "D", "MD", "YM", "YD"],
)
each("YEARFRAC(DATE(2019,2,28),{},{})", ["DATE(2020,2,29)", "DATE(2024,8,31)"], "01234")
each("DAYS360({},{},{})", ["DATE(2024,1,31)", "DATE(2024,2,29)"], ["DATE(2024,3,31)", "DATE(2025,2,28)"], ["FALSE", "TRUE"])
each("NETWORKDAYS(DATE(2024,1,1),{})", ["DATE(2024,1,31)", "DATE(2023,12,1)", "DATE(2024,1,1)"])
each("WORKDAY(DATE(2024,1,5),{})", ["1", "-1", "10", "0"])
each("NETWORKDAYS.INTL(DATE(2024,1,1),DATE(2024,2,1),{})", ["1", "7", "11", '"0000111"', '"1111111"'])
each("WORKDAY.INTL(DATE(2024,1,1),10,{})", ["2", "17", '"1010101"'])
add("""
DATE(2024,13,1)
DATE(2024,0,0)
DATE(24,1,1)
DATE(10000,1,1)
TIME(25,70,70)
HOUR(1.9999999)
MINUTE(0.5000001)
SECOND("1:02:03.6")
DATEVALUE("March 5, 2024")
DATEVALUE("5-Mar-2024")
DATEVALUE("2024-03-05 13:00")
DATEVALUE("13/13/2024")
TIMEVALUE("11:59 PM")
TIMEVALUE("30:00")
DAYS("2024-03-01","2024-02-01")
MONTH(60)
DAY(60)
WEEKDAY(0)
""")

# Lookup and reference.
each("VLOOKUP({},J1:K10,2,{})", ["5", "10", "55", "100", "1000"], ["TRUE", "FALSE"])
each("MATCH({},J1:J10,{})", ["5", "10", "55", "1000"], ["1", "0", "-1"])
each("XLOOKUP({},J1:J10,K1:K10,\"none\",{},{})", ["35", "40"], ["0", "1", "-1", "2"], ["1", "-1"])
each("XMATCH({},J1:J10,{},{})", ["40", "41"], ["0", "1", "-1"], ["1", "2"])
each("LOOKUP({},{})", ["4", "100"], ["J1:J10,K1:K10", "A1:B10", "{1,5,9},{\"a\",\"b\",\"c\"}"])
add("""
VLOOKUP("?b?",F1:G6,2,FALSE)
VLOOKUP("5",F1:G6,2,FALSE)
VLOOKUP(5,F1:G6,2,FALSE)
MATCH("A*",H1:H7,0)
MATCH("v",I1:I4,0)
MATCH(0.3,R1:R2,0)
MATCH(0.3,R1:R2,1)
XLOOKUP("a*",F1:F5,G1:G5,"none",2)
XLOOKUP(3,A1:A10,B1:C10)
SUM(XLOOKUP(3,A1:A10,B1:C10))
HLOOKUP(6,A1:E3,2,FALSE)
INDEX(A1:C10,3,2)
INDEX(A1:C10,11,1)
INDEX(A1:A10,4)
INDEX(A1:E1,4)
SUM(INDEX(A1:C10,0,2))
SUM(INDEX(A1:C10,2,0))
SUM(A1:INDEX(A1:A10,4))
SUM(INDEX(A1:A10,2):INDEX(A1:A10,5))
SUM(OFFSET(A1,1,1,3,1))
OFFSET(A1,2,0)
SUM(OFFSET(A10,0,0,-3))
ROWS(OFFSET(A1,0,0,4,2))
SUM(INDIRECT("A1:A5"))
INDIRECT("B"&3)
SUM(INDIRECT("Data!A1:A3"))
INDIRECT("R2C1",FALSE)
INDIRECT("zzz")
ROW()
COLUMN()
ROW(A5)
COLUMN(C1)
SUM(ROW(A1:A3))
ROWS(A1:C10)
COLUMNS(A1:C10)
CHOOSE(2,A1,B1,C1)
SUM(CHOOSE(2,A1:A3,B1:B3))
ADDRESS(1,16384)
ADDRESS(5,27,4,TRUE,"a'b")
AREAS(A1:B2)
CELL("col",C3)
CELL("row",C3)
CELL("contents",B2)
""")

# References written as unions, intersections and range operators.
add("""
SUM((A1:A2,B1:B2,C1:C2))
COUNT((A1:A3,A2:A4))
MAX((A1:A3,B5:B7))
LARGE((A1:A5,B1:B5),2)
RANK(6,(A1:A5,A7:A10))
AREAS((A1,B2,C3))
INDEX((A1:B2,D1:E2),2,1,2)
SUM(A1:C3 B2:D4)
SUM(A1:A10 A3:C5)
A1:C1 B1:B3
SUM(A1:A2 B1:B2)
SUM(A1:B2:C3)
SUM((A1:A10):B2)
COUNTA(A:A)
SUM(B:C)
SUM(2:2)
ROWS(A:A)
COLUMNS(1:1)
""")

# Legacy formulas where a range stands for one cell (implicit intersection).
add("""
X1:X2000
X1:X2000*2
X1:X2000&"x"
-Y1:Y2000
Y1:Y2000>5
ABS(X1:X2000)
LEN(W1:W2000)
ROUND(Y1:Y2000,0)
X1:X2000+Y1:Y2000
IF(X1:X2000>3,"big","small")
SQRT(X1:X2000)
UPPER(W1:W2000)
YEAR(X1:X2000)
ISNUMBER(W1:W2000)
FACT(X1:X2000)
A1:A3
P7:Q9^2
A1:C1
INDEX(A1:C10,0,2)
VLOOKUP(X1:X2000,J1:K10,2,TRUE)
SUMIF(A1:A10,X1:X2000)
COUNTIF(A1:A10,">"&X1:X2000)
MAX(IF(A1:A10>3,A1:A10))
SUM(A1:A10*B1:B10)
SUM(LEN(H1:H7))
SUM(ABS(M1:M4))
SUMPRODUCT(A1:A10,B1:B10)
SUMPRODUCT((A1:A10>3)*(B1:B10))
SUMPRODUCT(--(H1:H7="a"),I1:I7)
""")
# The same as array formulas (entered with Ctrl+Shift+Enter).
add("""
{SUM(A1:A10*B1:B10)
{MAX(IF(A1:A10>3,A1:A10))
{SUM(LEN(H1:H7))
{SUM(IF(H1:H7="a",I1:I7,0))
{AVERAGE(ABS(B1:B10-AVERAGE(B1:B10)))
{MIN(IF(A1:A10>100,A1:A10))
{SUM(--ISNUMBER(SEARCH("a",F1:F5)))
{INDEX(MMULT(D1:E3,A1:B2),3,2)
{SUM(MMULT(TRANSPOSE(A1:A3),B1:B3))
{MDETERM(D1:E2)
{SUM(TRANSPOSE(A1:A3)*A1:C1)
{SUM(FREQUENCY(A1:A10,D1:D3))
{INDEX(LINEST(A1:A10,B1:B10),2)
{INDEX(LOGEST(A1:A10,B1:B10),1)
{SUM(TREND(A1:A10,B1:B10,D1:D3))
{SUM(_UNIQUE(H1:H7))
{COUNTA(UNIQUE(H1:H7))
{INDEX(SORT(A1:A10),3)
{INDEX(SORT(A1:B10,2,-1),1,1)
{SUM(FILTER(A1:A10,A1:A10>4))
{INDEX(SORTBY(A1:A10,B1:B10),1)
{SUM(SEQUENCE(4,3,2,5))
{ROWS(FILTER(A1:B10,B1:B10>5))
{INDEX(TEXTSPLIT("a,b;c,d",",",";"),2,2)
{SUM(TAKE(A1:A10,-3))
{SUM(DROP(A1:A10,7))
{INDEX(CHOOSECOLS(A1:C10,3,1),2,1)
{SUM(VSTACK(A1:A3,B1:B3))
{COLUMNS(HSTACK(A1:A3,B1:C3))
{INDEX(TOCOL(A1:B3),4)
{INDEX(WRAPROWS(A1:A6,4,"-"),2,3)
{SUM(MAP(A1:A5,LAMBDA(x,x*x)))
{REDUCE(0,A1:A5,LAMBDA(a,x,a+x*2))
{INDEX(SCAN(0,A1:A5,LAMBDA(a,x,a+x)),4)
{SUM(BYROW(A1:C3,LAMBDA(r,MAX(r))))
{LET(x,A1:A3,y,B1:B3,SUM(x*y))
""")
F[:] = [f for f in F if "_UNIQUE" not in f]

# Names, tables and other sheets.
add("""
SUM(Nums)
Nums
Nums*2
SUM(Nums,Extra)
SUM(Both)
INDEX(Nums,3)
Rate*100
Greeting&"!"
SUM(Local)
NoSuchName
SUM(NoSuchName)
IFERROR(NoSuchName,"x")
ERROR.TYPE(NoSuchName)
ERROR.TYPE(#REF!)
ERROR.TYPE(A1:A2+#N/A)
SUM(#REF!)
INDEX(#REF!,1)
SUM(Stock[Qty])
SUM(Stock[[#Data],[Price]])
Stock[[#Headers],[Item]]
ROWS(Stock[#All])
ROWS(Stock)
COLUMNS(Stock[#Data])
INDEX(Stock[Item],2)
SUMPRODUCT(Stock[Qty],Stock[Price])
SUMIF(Stock[Item],"pear",Stock[Qty])
VLOOKUP("fig",Stock,3,FALSE)
MAX(Stock[[Qty]:[Price]])
SUBTOTAL(109,Stock[Qty])
Other!A1
SUM(Other!A1:B3)
'My Data'!A1&""
SUM('Other:My Data'!A1)
COUNT(Other!A:A)
""")

# Conditional aggregates and statistics on new data.
CRIT = ['">3"', '"<=5"', '"<>6"', "6", '"a*"', '"?"', '""', '"<>"', '"="']
each("COUNTIF(A1:H10,{})", CRIT)
each("SUMIF(A1:A10,{},B1:B10)", CRIT[:4])
each("AVERAGEIF(A1:A10,{})", CRIT[:4])
each("{}(A1:A10,B1:B10,\">3\",A1:A10,\"<9\")", ["SUMIFS", "AVERAGEIFS", "MAXIFS", "MINIFS"])
add('COUNTIFS(H1:H7,"a",I1:I7,">1")')
for fn in ["AVERAGE", "AVERAGEA", "MEDIAN", "MODE.SNGL", "VAR.S", "VARA", "VARPA", "STDEVA", "STDEVPA", "DEVSQ", "COUNTA", "COUNT", "COUNTBLANK", "MAXA", "MINA"]:
    each(fn + "({})", ["F1:F7", "A1:B10"])
each("LARGE(B1:B10,{})", ["1", "2.5", "10", "11", "0"])
each("RANK.AVG({},A1:A10,{})", ["6", "9", "11"], ["0", "1"])
each("PERCENTILE(B1:B10,{})", ["0", "0.37", "1", "1.1"])
each("TRIMMEAN(B1:B10,{})", ["0.3", "0.5"])
each("PERCENTRANK.INC(B1:B10,{},{})", ["0.7", "5", "11.3"], ["1", "5"])

# Distributions.
each("BINOM.DIST({},20,0.35,{})", ["0", "7", "20"], ["TRUE", "FALSE"])
each("POISSON.DIST({},4.5,{})", ["0", "3", "12"], ["TRUE", "FALSE"])
each("NORM.DIST({},10,3,{})", ["-5", "11"], ["TRUE", "FALSE"])
each("WEIBULL.DIST({},2,5,{})", ["0.5", "9"], ["TRUE", "FALSE"])
each("EXPON.DIST({},0.7,{})", ["0.5", "9"], ["TRUE", "FALSE"])
each("CHISQ.DIST({},7,TRUE)", ["0.1", "7", "40"])
each("F.DIST({},5,12,TRUE)", ["0.2", "1", "8"])
each("T.DIST.2T({},9)", ["0.1", "2", "15"])
each("HYPGEOM.DIST({},8,12,40,TRUE)", ["0", "3", "8"])
each("NEGBINOM.DIST({},4,0.4,FALSE)", ["0", "5"])
add("""
BINOM.INV(100,0.3,0.5)
BINOM.DIST.RANGE(60,0.75,45,50)
CHISQ.INV.RT(0.001,3)
F.INV(0.95,4,20)
T.INV.2T(0.01,30)
NORM.INV(1E-12,0,1)
BETA.INV(0.001,2,3)
GAMMA.INV(0.5,0.3,4)
CONFIDENCE.T(0.05,2.5,30)
CONFIDENCE.NORM(0.01,2.5,30)
STANDARDIZE(12,10,3)
FISHER(0.75)
FISHERINV(2)
PROB(G1:G3,E1:E3,1,2)
""")

# Financial.
each("PMT({},{},{},{},{})", ["0.05/12", "0"], ["360", "7.5"], ["200000", "-5000"], ["0", "1000"], ["0", "1"])
each("IPMT(0.08/12,{},36,8000,0,{})", ["1", "2", "36"], ["0", "1"])
each("PPMT(0.08/12,{},36,8000,0,{})", ["1", "36"], ["0", "1"])
each("NPER({},-100,{},0,{})", ["0.01", "0"], ["5000", "20000"], ["0", "1"])
each("RATE(48,-200,{},{},{})", ["8000", "5000"], ["0", "500"], ["0", "1"])
each("PV({},10,-100,-1000,{})", ["0.07", "-0.02", "0"], ["0", "1"])
add("""
CUMIPMT(0.0075,360,125000,13,24,0)
CUMPRINC(0.0075,360,125000,1,1,1)
FV(0.06/12,10,-200,-500,1)
FVSCHEDULE(1,D1:D3)
NPV(0.1,-10000,3000,4200,6800)
NPV(0.08,A1:A10)
IRR({-70000,12000,15000,18000,21000,26000})
IRR({-100,230,-132},0.15)
MIRR({-120000,39000,30000,21000,37000,46000},0.1,0.12)
XNPV(0.09,{-10000,2750,4250},{45000,45100,45400})
XIRR({-1000,500,600},{45000,45180,45365})
SLN(30000,7500,10)
SYD(30000,7500,10,3)
DB(1000000,100000,6,1,7)
DB(1000000,100000,6,7,7)
DDB(2400,300,10,1,2)
DDB(2400,300,10,0.875,1.5)
VDB(2400,300,120,6,18)
AMORLINC(2400,DATE(2008,8,19),DATE(2008,12,31),300,1,0.15,1)
EFFECT(0.0525,4)
NOMINAL(0.053543,4)
DOLLARDE(1.02,16)
DOLLARFR(1.125,16)
ISPMT(0.1/12,1,36,8000000)
RRI(96,10000,11000)
PDURATION(0.025,2000,2200)
""")
SETTLE = ["DATE(2021,2,28)", "DATE(2021,5,31)", "DATE(2021,8,30)"]
MATURE = ["DATE(2029,8,31)", "DATE(2031,2,28)"]
each("PRICE({},{},0.045,0.051,100,2,{})", SETTLE, MATURE, "01234")
each("YIELD({},{},0.045,97.25,100,4,{})", SETTLE, MATURE[:1], "01234")
each("DURATION({},{},0.06,0.07,2,{})", SETTLE[:2], MATURE[:1], "0123")
each("COUPDAYBS({},{},2,{})", SETTLE, MATURE, "0123")
each("COUPDAYSNC({},{},4,{})", SETTLE, MATURE, "023")
each("COUPDAYS({},{},1,{})", SETTLE[:2], MATURE[:1], "0123")
each("{}({},DATE(2029,8,31),2,1)", ["COUPNUM", "COUPNCD", "COUPPCD"], SETTLE)
each("ACCRINT(DATE(2021,1,1),DATE(2021,7,1),DATE(2021,4,15),0.08,1000,2,{})", "01234")
each("ACCRINTM(DATE(2021,1,15),DATE(2021,9,30),0.08,1000,{})", "01234")
each("DISC(DATE(2021,3,15),DATE(2021,11,30),97,100,{})", "01234")
each("INTRATE(DATE(2021,3,15),DATE(2021,11,30),97,100,{})", "01234")
each("RECEIVED(DATE(2021,3,15),DATE(2021,11,30),1000,0.05,{})", "01234")
each("PRICEDISC(DATE(2021,3,15),DATE(2021,11,30),0.05,100,{})", "01234")
each("YIELDDISC(DATE(2021,3,15),DATE(2021,11,30),98,100,{})", "01234")
each("PRICEMAT(DATE(2021,3,15),DATE(2021,11,30),DATE(2020,11,30),0.05,0.04,{})", "01234")
each("TBILLPRICE(DATE(2021,3,15),{},0.05)", ["DATE(2021,6,15)", "DATE(2022,3,15)"])
each("TBILLEQ(DATE(2021,3,15),{},0.05)", ["DATE(2021,6,15)", "DATE(2021,11,30)", "DATE(2022,3,15)"])
each("ODDLPRICE(DATE(2021,4,20),DATE(2021,6,15),DATE(2020,10,15),0.0375,0.0405,100,2,{})", "01234")
each("ODDFPRICE(DATE(2021,3,15),DATE(2031,3,1),DATE(2021,1,15),DATE(2021,9,1),0.06,0.05,100,2,{})", "01234")

# Forecasting.
add("""
FORECAST.ETS(12,B1:B10,G1:G10,0)
FORECAST.ETS(12,A1:A10,G1:G10,1)
FORECAST.ETS(11,J1:J10,G1:G10)
FORECAST.ETS(11,K1:K10,G1:G10)
FORECAST.ETS(12,K1:K10,G1:G10,0)
FORECAST.ETS(11,B1:B10,G1:G10,2)
FORECAST.ETS.CONFINT(11,B1:B10,G1:G10,0.9,0)
FORECAST.ETS.SEASONALITY(B1:B10,G1:G10)
FORECAST.ETS.SEASONALITY(N1:N12,O1:O12)
FORECAST.ETS(13,N1:N12,O1:O12)
FORECAST.ETS(15,N1:N12,O1:O12,4)
FORECAST.ETS.CONFINT(13,N1:N12,O1:O12)
FORECAST.ETS.STAT(N1:N12,O1:O12,1)
FORECAST.ETS.STAT(N1:N12,O1:O12,2)
FORECAST.ETS.STAT(N1:N12,O1:O12,3)
FORECAST.ETS.STAT(N1:N12,O1:O12,8)
TREND(N1:N12,O1:O12,13)
GROWTH(N1:N12,O1:O12,13)
FORECAST.LINEAR(13,N1:N12,O1:O12)
""")

# Information, logic and engineering.
VALUES = ["A1", "F1", "F3", "M2", "P1", '""', "1/0", "A1:A2"]
each("ISBLANK({})", VALUES[:7])
each("ISTEXT({})", VALUES[:7])
each("TYPE({})", VALUES[:7] + ["{1,2}"])
each("ISERR({})", VALUES[3:7])
add("""
ISEVEN(-2.5)
ISODD("3")
ISNONTEXT(P1)
ISLOGICAL(F3)
ISREF(A1)
ISREF(1)
ISFORMULA(R1)
FORMULATEXT(R1)
NA()
IFNA(VLOOKUP(99,J1:K10,2,FALSE),"-")
IFERROR(1/0,)
IF(,1,2)
IF(1>0,,2)
AND(P1:P3,TRUE)
OR(F1:F2)
AND("TRUE","false")
NOT("abc")
XOR(TRUE,TRUE,TRUE)
IFS(FALSE,1)
SWITCH(3,1,"a",2,"b","z")
SWITCH("B","a",1,"b",2)
1>"a"
TRUE>1000
"a"="A"
""=P1
0=P1
FALSE=P1
"10">"9"
CONVERT(1,"mi","km")
CONVERT(68,"F","C")
CONVERT(1,"gal","l")
CONVERT(1,"Mibyte","byte")
CONVERT(1,"m2","ft2")
BIN2DEC("1111111111")
DEC2BIN(-5)
DEC2HEX(255,4)
HEX2DEC("FFFFFFFFFF")
OCT2HEX("777")
DEC2OCT(1E12)
BITAND(13,25)
BITLSHIFT(1,47)
DELTA(5,5)
GESTEP(5,4)
COMPLEX(0,-1)
IMABS("5+12i")
IMSUM("1+i","2-3i","4")
IMPRODUCT("1+2i","3+4i")
IMDIV("-238+240i","10+24i")
IMPOWER("2+3i",3)
IMSQRT("4i")
IMEXP("1+i")
IMLN("3+4i")
IMARGUMENT("-1")
IMSIN("3+4i")
IMCOS("1+i")
""")


# More argument combinations.
NEW = ["-1234.5", "0.00045", "7.125", "99.999", "1E+10", "-0.5"]
each("{}({})", ["SIN", "COS", "TAN", "ATAN", "SINH", "COSH", "TANH", "ASINH", "EXP", "SIGN", "INT", "EVEN", "ODD"], NEW[:4])
each("{}({})", ["SQRT", "LN", "LOG10", "FACT", "SQRTPI"], ["0", "0.5", "17.5", "-2"])
each("{}({})", ["ASIN", "ACOS", "ATANH", "ACOTH", "ACOT"], ["-1", "0.3", "2"])
each("FIXED({},{},{})", ["1234567.891", "-0.005"], ["-3", "1", "4"], ["TRUE", "FALSE"])
each("DOLLARDE({},{})", ["-1.23", "100.5"], ["8", "32", "3"])
each("{}&\"\"", NEW + ["100/3", "-2/7", "1E+21", "1E-21", "1.23456789012345E+19"])
each("VALUE(\"{}\")", ["1,234", "-1,234.5", "1,23", "+5", "5-", "$-3", "1e-3", "2024-13-01", "Mar 5", "5 PM", "25:00:00", "TRUE"])
each("{}(B1:B10,{})", ["LARGE", "SMALL", "PERCENTILE.INC", "QUARTILE.INC", "PERCENTILE.EXC"], ["1", "3", "0.5", "-1"])
each("SUMPRODUCT((A1:A10{}5)*B1:B10)", [">", ">=", "<", "<=", "=", "<>"])
each("COUNTIF(F1:F5,{})", ["TRUE", "5", "\"5\"", "\"*e\"", "\"<>abc\"", "\">a\""])

XL = re.compile(
    r"\b("
    r"(?:NORM|LOGNORM|GAMMA|GAMMALN|BETA|CHISQ|F|T|BINOM|NEGBINOM|HYPGEOM|POISSON|EXPON|WEIBULL|CONFIDENCE|STDEV|VAR|COVARIANCE|PERCENTILE|QUARTILE|PERCENTRANK|RANK|MODE|FORECAST|CEILING|FLOOR)\.[A-Z0-9.]+"
    r"|ACOT|COMBINA|BASE|DECIMAL|ARABIC|RRI|PDURATION|BITAND|BITLSHIFT|IMSEC|ISOWEEKNUM|NUMBERVALUE|UNICODE|UNICHAR|TEXTJOIN|CONCAT|IFS|IFNA|SWITCH|XOR|AGGREGATE|DAYS|ISFORMULA|FORMULATEXT|MAXIFS|MINIFS"
    r"|ACOTH|XLOOKUP|XMATCH|LET|LAMBDA|MAP|REDUCE|SCAN|BYROW|UNIQUE|SORTBY|SEQUENCE|TEXTSPLIT|TEXTBEFORE|TEXTAFTER|TAKE|DROP|CHOOSECOLS|VSTACK|HSTACK|TOCOL|WRAPROWS"
    r")\("
)


def stored(formula):
    """`formula` as an .xlsx file spells it."""
    f = XL.sub(r"_xlfn.\1(", formula)
    f = re.sub(r"\b(SORT|FILTER)\(", r"_xlfn._xlws.\1(", f)
    f = re.sub(r"LAMBDA\(([a-z]),", r"LAMBDA(_xlpm.\1,", f)
    f = re.sub(r"LAMBDA\(_xlpm\.a,x,", "LAMBDA(_xlpm.a,_xlpm.x,", f)
    f = re.sub(r"LET\(x,A1:A3,y,", "LET(_xlpm.x,A1:A3,_xlpm.y,", f)
    f = re.sub(r"(?<![A-Za-z_\".])([xyar])(?=[*+)])", r"_xlpm.\1", f)
    return "=" + f


def build(path):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Data"
    columns = {
        "A": [3, 6, 7, 8, 6, 5, 4, 2, 1, 9],
        "B": [2.3, 5.1, 8.2, 7.7, 6.9, 4.4, 3.3, 2.2, 0.7, 11.3],
        "C": [1000000 + x / 10 for x in range(1, 11)],
        "D": [1, 2, 3],
        "E": [0.2, 0.3, 0.5],
        "F": ["abc", 5, True, "5", "Axe"],
        "G": list(range(1, 11)),
        "H": ["k", "a", "b", "a", None, "k", "a"],
        "I": ["v", 1, 2, 4],
        "J": [10 * i for i in range(1, 11)],
        "K": [i * i for i in range(1, 11)],
        "M": [5, None, "x", -2],
        "N": [12, 18, 25, 9, 14, 21, 29, 11, 16, 24, 33, 13],
        "O": list(range(1, 13)),
    }
    for col, values in columns.items():
        for row, value in enumerate(values, 1):
            if value is not None:
                ws[f"{col}{row}"] = value
    for row in range(1, 2001):
        ws[f"W{row}"] = ["ab", "cd", 3, True][row % 4]
        ws[f"X{row}"] = row % 7 - 2
        ws[f"Y{row}"] = row % 5 + 0.25
    ws["M2"] = "=NA()"
    ws["R1"] = "=0.1+0.2"
    ws["R2"] = 0.3
    for row, record in enumerate(
        [("Item", "Qty", "Price"), ("apple", 4, 1.2), ("pear", 7, 0.8), ("fig", 2, 2.5), ("pear", 1, 0.9)], 1
    ):
        for col, value in zip("TUV", record):
            ws[f"{col}{row}"] = value
    ws.add_table(Table(displayName="Stock", ref="T1:V5"))
    other = wb.create_sheet("Other")
    for row, record in enumerate([(11, 12), (21, 22), (31, 32)], 1):
        other.append(list(record))
    wb.create_sheet("My Data").append([100])
    for name, ref in [
        ("Nums", "Data!$A$1:$A$10"),
        ("Extra", "Data!$B$1:$B$3"),
        ("Both", "Data!$A$1:$A$3,Data!$C$1:$C$3"),
        ("Rate", "0.075"),
        ("Greeting", '"hello"'),
    ]:
        wb.defined_names[name] = DefinedName(name, attr_text=ref)
    ws.defined_names["Local"] = DefinedName("Local", attr_text="Data!$G$1:$G$4")

    formulas = list(dict.fromkeys(F))
    for row, formula in enumerate(formulas, 1):
        cell = f"Z{row}"
        if formula.startswith("{"):
            ws[cell] = ArrayFormula(cell, stored(formula[1:]))
        else:
            ws[cell] = stored(formula)
    wb.save(path)
    return len(formulas)


if __name__ == "__main__":
    out = sys.argv[1] if len(sys.argv) > 1 else os.path.join(os.path.dirname(__file__), "accuracy-probe2.xlsx")
    print(build(out), "formulas ->", out)
