#!/usr/bin/env python3
"""Writes accuracy-probe3.xlsx: more formulas to compare with Excel, on the
data of make_probe2.py, whose helpers and workbook layout it reuses.

Odd rows are for fixing mismatches; even rows are held out.
"""
import os

_source = open(os.path.join(os.path.dirname(os.path.abspath(__file__)), "make_probe2.py")).read()
exec(_source[: _source.index("NUM = [")])

X = ["0", "1", "-1", "0.5", "-0.5", "2.5", "3.7", "-7.25", "12.345", "1234.5678", "-0.000123", "1E+8"]
POS = ["0.001", "0.5", "1", "2", "9.5", "144", "1E+6"]

# Math.
each("{}({})", ["ABS", "INT", "SIGN", "EVEN", "ODD", "TRUNC", "EXP", "ATAN", "SINH", "COSH", "TANH", "ASINH", "RADIANS", "DEGREES"], X)
each("{}({})", ["SQRT", "LN", "LOG10", "LOG", "SQRTPI", "FACT", "FACTDOUBLE", "GAMMA", "GAMMALN"], POS)
each("{}({},{})", ["ROUND", "ROUNDUP", "ROUNDDOWN", "TRUNC"], ["1.005", "-2.675", "1234.5649", "0.000055", "99999.995"], ["-3", "-1", "0", "1", "2", "4"])
each("{}({},{})", ["MOD", "QUOTIENT", "MROUND", "CEILING", "FLOOR"], ["13", "-13", "0.75", "1000.125"], ["4", "-4", "0.25"])
each("{}({},{})", ["POWER", "ATAN2", "LOG"], ["2", "-3", "0.2", "10"], ["3", "-2", "0.5"])
each("COMBIN({},{})", ["0", "7", "30", "60"], ["0", "3", "7"])
each("PERMUT({},{})", ["7", "30"], ["0", "3", "7"])
each("{}({},{},{})", ["GCD", "LCM", "MULTINOMIAL"], ["6", "84"], ["4", "30"], ["9", "1"])
each("{}(B1:B10)", ["SUM", "PRODUCT", "SUMSQ", "AVERAGE", "GEOMEAN", "HARMEAN", "KURT", "SKEW", "SKEW.P", "AVEDEV", "DEVSQ", "MEDIAN", "STDEV.S", "STDEV.P", "VAR.S", "VAR.P"])
each("{}(C1:C10)", ["SUM", "AVERAGE", "STDEV.S", "STDEV.P", "VAR.S", "VAR.P", "DEVSQ", "KURT", "SKEW"])
each("SUBTOTAL({},B1:B10)", [str(n) for n in range(1, 12)])
each("AGGREGATE({},6,B1:B10)", [str(n) for n in range(1, 14)])
each("AGGREGATE({},6,B1:B10,{})", ["14", "15", "16", "17", "18", "19"], ["1", "0.25", "3"])
each("{}(A1:A10,B1:B10)", ["CORREL", "PEARSON", "SLOPE", "INTERCEPT", "RSQ", "STEYX", "COVARIANCE.P", "COVARIANCE.S", "SUMX2MY2", "SUMX2PY2", "SUMXMY2", "SUMPRODUCT"])
each("INDEX(LINEST(B1:B10,A1:A10,{},TRUE),{},{})", ["TRUE", "FALSE"], "12345", "12")
each("INDEX(LOGEST(B1:B10,A1:A10,TRUE,TRUE),{},{})", "12345", "12")
each("ROMAN({},{})", ["4", "499", "1888", "3888"], "01234")
each("BASE({},{})", ["7", "1000", "65535"], ["2", "7", "36"])

# Text.
S = ['"Hello World"', '"  a  b  "', '""', '"abc123"', '"ÄÖü"', '"aBc dEF-ghi"', "H2", "A3", "TRUE", "1234.5"]
each("{}({})", ["LEN", "UPPER", "LOWER", "PROPER", "TRIM", "CLEAN", "T", "N"], S)
each("{}({},{})", ["LEFT", "RIGHT", "REPT"], S[:6], ["0", "1", "4", "99"])
each("MID({},{},{})", S[:6], ["1", "3", "20"], ["0", "2", "99"])
each("{}({},{})", ["FIND", "SEARCH"], ['"a"', '"B"', '" "', '"?c"'], ['"Hello World"', '"abc123"', '"aBc dEF-ghi"'])
each('SUBSTITUTE("aaa-bbb-aaa",{},{},{})', ['"a"', '"aa"'], ['""', '"z"'], ["1", "2", "5"])
each('REPLACE("abcdef",{},{},"XY")', ["1", "3", "9"], ["0", "2", "99"])
each("EXACT({},{})", S[:4], S[:4])
each('TEXT({},"{}")', ["0", "5.5", "-1234.567", "0.04", "1000000"], ["0.0", "#,##0.00", "0.0%", "00-00", "$#,##0", "#,##0,", "0.00;[Red]-0.00", "# ?/?", "@"])
each('TEXT({},"{}")', ["45123.5678", "61", "0.25"], ["d/m/yy", "yyyy", "mmmm", "ddd", "hh:mm:ss", "[m]", "d-mmm", "yyyy/mm/dd hh:mm"])
each("FIXED({},{})", ["0", "2.5", "-1234.567"], ["-2", "0", "2", "5"])
each("{}({})", ["CHAR", "CODE"], ["33", "97", "126"])
each("TEXTJOIN({},{},H1:H7)", ['","', '""', '"-+"'], ["TRUE", "FALSE"])
each("CONCATENATE({},{})", S[:4], S[:4])

# Dates and times.
D = ["DATE(2020,1,1)", "DATE(2021,6,30)", "DATE(2024,2,29)", "DATE(1999,12,31)", "45500.75"]
each("{}({})", ["YEAR", "MONTH", "DAY", "WEEKDAY", "WEEKNUM", "ISOWEEKNUM", "HOUR", "MINUTE", "SECOND"], D)
each("{}({},{})", ["EDATE", "EOMONTH"], D, ["-25", "-1", "0", "7", "48"])
each("DAYS({},{})", D, D[:3])
each('DATEDIF(DATE(2000,2,29),{},"{}")', D, ["Y", "M", "D", "YM", "YD", "MD"])
each("YEARFRAC({},{},{})", D[:3], D[1:4], "01234")
each("DAYS360({},{})", D[:4], D[:4])
each("NETWORKDAYS({},{})", D[:3], D[:3])
each("WORKDAY({},{})", D[:4], ["-30", "-1", "1", "5", "250"])
each("WEEKDAY({},{})", D[:4], ["12", "13", "14", "15", "17"])
each("TIME({},{},{})", ["0", "13", "25"], ["0", "59", "-1"], ["0", "61"])

# Lookup and reference.
each("VLOOKUP({},J1:K10,2,{})", ["1", "10", "15", "99", "101", "-5"], ["TRUE", "FALSE"])
each("MATCH({},A1:A10,{})", ["1", "5", "6.5", "9", "100"], ["1", "0", "-1"])
each("INDEX(A1:C10,{},{})", ["1", "4", "10", "11"], ["1", "2", "3", "4"])
each("SUM(INDEX(A1:C10,{},{}))", ["0", "2"], ["0", "1", "3"])
each("SUM(OFFSET(A1,{},{},{},{}))", ["0", "3"], ["0", "1"], ["1", "4"], ["1", "2"])
each('INDIRECT("{}"&{})', ["A", "B", "H"], ["1", "5"])
each("{}({})", ["ROWS", "COLUMNS"], ["A1:A10", "A1:C3", "B2"])
each("ADDRESS({},{},{})", ["1", "100"], ["1", "26", "27", "703"], ["1", "2", "3", "4"])
each("CHOOSE({},A1,B2,C3)", "01234")
each('HLOOKUP({},A1:E3,{},FALSE)', ["3", "2.3", "99"], ["1", "2", "3", "4"])

# Conditional aggregates.
CRIT = ['">=5"', '"<3"', '"=6"', '"a"', '"K"', "2", '"b*"', '"*"']
each("COUNTIF(A1:K10,{})", CRIT)
each("{}(A1:A10,{},B1:B10)", ["SUMIF", "AVERAGEIF"], CRIT[:6])
each('{}(B1:B10,A1:A10,{},G1:G10,"{}")', ["SUMIFS", "AVERAGEIFS"], CRIT[:3], [">2", "<=8"])
each("{}({},B1:B10)", ["LARGE", "SMALL"], ["1", "4", "10"])
each("{}(B1:B10,{})", ["PERCENTILE.INC", "PERCENTILE.EXC"], ["0.1", "0.25", "0.5", "0.9"])
each("{}(B1:B10,{})", ["QUARTILE.INC", "QUARTILE.EXC"], "1234")
each("RANK.EQ({},B1:B10,{})", ["2.3", "8.2", "11.3"], ["0", "1"])
each("PERCENTRANK.EXC(B1:B10,{})", ["2.2", "5", "8.2"])

# Distributions.
each("NORM.S.DIST({},{})", ["-6", "-1", "0", "0.3", "2.5"], ["TRUE", "FALSE"])
each("NORM.S.INV({})", ["0.0001", "0.025", "0.5", "0.999"])
each("LOGNORM.DIST({},1,0.5,{})", ["0.5", "3", "20"], ["TRUE", "FALSE"])
each("LOGNORM.INV({},1,0.5)", ["0.01", "0.5", "0.99"])
each("GAMMA.DIST({},2.5,1.5,{})", ["0.5", "4", "20"], ["TRUE", "FALSE"])
each("BETA.DIST({},2,5,{})", ["0.05", "0.4", "0.95"], ["TRUE", "FALSE"])
each("BETA.INV({},2,5)", ["0.01", "0.5", "0.99"])
each("T.DIST({},6,{})", ["-3", "0", "1.5"], ["TRUE", "FALSE"])
each("T.INV({},6)", ["0.01", "0.5", "0.9"])
each("CHISQ.INV({},4)", ["0.01", "0.5", "0.99"])
each("F.DIST.RT({},3,9)", ["0.5", "2", "10"])
each("F.INV.RT({},3,9)", ["0.01", "0.5"])
each("BINOM.DIST({},15,0.6,{})", ["2", "9", "15"], ["TRUE", "FALSE"])
each("{}({})", ["ERF", "ERFC"], ["-2", "0", "0.1", "3"])
each("{}({},{})", ["BESSELJ", "BESSELI", "BESSELY", "BESSELK"], ["0.7", "3", "12", "40"], ["0", "1", "4"])

# Financial.
RATE = ["0.001", "0.05/12", "0.1"]
each("PMT({},{},{})", RATE, ["12", "60", "360"], ["1000", "-250000"])
each("FV({},{},{},{},{})", RATE, ["24"], ["-100", "0"], ["0", "-1000"], ["0", "1"])
each("PV({},{},{})", RATE, ["12", "60", "360"], ["-100"])
each("NPER({},{},{})", RATE, ["-200", "-2000"], ["10000"])
each("RATE({},{},{})", ["12", "48"], ["-100", "-500"], ["1000", "8000"])
each("IPMT(0.01,{},24,5000)", ["1", "7", "24"])
each("PPMT(0.01,{},24,5000)", ["1", "7", "24"])
each("CUMIPMT(0.01,24,5000,{},{},{})", ["1", "5"], ["12", "24"], ["0", "1"])
each("DB(50000,5000,8,{},{})", ["1", "4", "8", "9"], ["3", "12"])
each("DDB(50000,5000,8,{},{})", ["1", "4", "8"], ["1.5", "2", "3"])
each("VDB(50000,5000,8,{},{},2,{})", ["0", "1.5"], ["3", "7.5"], ["TRUE", "FALSE"])
each("SYD(50000,5000,8,{})", "1458")
SD = ["DATE(2022,1,31)", "DATE(2022,8,29)"]
MD = ["DATE(2027,2,28)", "DATE(2032,8,31)"]
each("PRICE({},{},0.0325,0.028,100,{},{})", SD, MD, "124", "01234")
each("YIELD({},{},0.0325,101.5,100,{},{})", SD, MD[:1], "124", "014")
each("{}({},{},0.04,0.035,{},{})", ["DURATION", "MDURATION"], SD, MD[:1], "124", "014")
each("{}({},{},{},{})", ["COUPDAYBS", "COUPDAYS", "COUPDAYSNC", "COUPNUM", "COUPNCD", "COUPPCD"], SD, MD, "124", "014")
each("{}(DATE(2022,1,10),DATE(2022,9,20),98.2,100,{})", ["DISC", "INTRATE", "YIELDDISC"], "01234")
each("PRICEMAT(DATE(2022,5,2),{},DATE(2021,11,15),0.045,0.038,{})", ["DATE(2022,11,15)", "DATE(2024,5,15)"], "01234")
each("YIELDMAT(DATE(2022,5,2),{},DATE(2021,11,15),0.045,100.4,{})", ["DATE(2022,11,15)", "DATE(2024,5,15)"], "01234")
each("{}(DATE(2022,1,10),DATE(2022,{},10),0.042)", ["TBILLPRICE", "TBILLEQ"], ["2", "4", "7", "9", "12"])
each("NPV({},D1:D3)", RATE)
each("IRR({{-1000,{},{},600}})", ["100", "400"], ["300", "700"])

# Engineering and information.
each("CONVERT({},\"{}\",\"{}\")", ["1", "12.5"], ["m"], ["ft", "in", "yd", "km", "Nmi", "ang", "ly"])
each('CONVERT({},"C","{}")', ["-40", "0", "37"], ["F", "K", "Rank", "Reau"])
each("{}({})", ["DEC2BIN", "DEC2OCT", "DEC2HEX"], ["0", "7", "-1", "511", "512"])
each("{}({},{})", ["BITAND", "BITOR", "BITXOR"], ["0", "25", "1023"], ["7", "512"])
Z = ['"3+4i"', '"-2i"', '"1.5"', '"-1-i"']
each("{}({})", ["IMABS", "IMARGUMENT", "IMCONJUGATE", "IMEXP", "IMLN", "IMSQRT", "IMSIN", "IMCOS", "IMTAN", "IMSEC", "IMCSC", "IMCOT", "IMSINH", "IMCOSH", "IMSECH", "IMCSCH", "IMLOG10", "IMLOG2"], Z)
each("{}({})", ["ISNUMBER", "ISTEXT", "ISBLANK", "ISERROR", "ISNA", "TYPE", "N"], ["J3", "F1", "F3", "M2", "1/0", "NA()", '"x"'])

# A range where one value is wanted (rows of column Z, so X and Y vary).
each("{}(X1:X2000)", ["ABS", "INT", "LEN", "SIGN", "EXP", "ISODD", "ROUND0", "SUM", "MAX"][:6])
each("X1:X2000{}{}", ["+", "-", "*", "/", "^", "&", "=", "<", ">="], ["0", "2"])
each("{}+Y1:Y2000", ["X1:X2000", "1", "A1:A3", "SUM(X1:X2000)"])
each("{}(A1:A10*2)", ["SUM", "MAX", "MIN", "AVERAGE", "COUNT", "SUMPRODUCT", "MEDIAN", "PRODUCT", "AND", "OR"])

# Wider argument sweeps.
W = ["-99999.99999", "-3", "-1.5", "0.1", "0.9999999999", "6.0000000001", "17.25", "4503599627370496"]
each("{}({})", ["ABS", "INT", "SIGN", "EVEN", "ODD", "SIN", "COS", "ATAN", "TRUNC"], W)
each("{}({},{})", ["ROUND", "CEILING.MATH", "FLOOR.MATH", "FLOOR.PRECISE", "CEILING.PRECISE", "ISO.CEILING"], W, ["1", "3", "10"])
each('TEXT({},"{}")', W[:6], ["General;General", "0;-0;zero", "#,##0.000", "00.00E+0", "?0.??"])
each("{}({},{})", ["MOD", "QUOTIENT"], W, ["0.1", "7", "-2.5"])
each("{}({})", ["DOLLAR", "FIXED", "ROMAN"], ["1", "49", "1234", "3999"])
each("{}&{}", ["1/7", "2^53", "1E+15+1", "0.1*3", "-1E-10", "100*1.1"], ['""', '"x"'])
each("VALUE(TEXT({},\"{}\"))", ["1234.5", "0.75", "45000"], ["0.00", "0%", "#,##0", "yyyy-mm-dd", "h:mm"])
each("{}(A1:A10,{})", ["LARGE", "SMALL"], ["2", "5", "9"])
each("INDEX(FREQUENCY(B1:B10,D1:D3),{})", "1234")
each("INDEX(TREND(B1:B10,A1:A10,D1:D3,{}),{})", ["TRUE", "FALSE"], "123")
each("INDEX(GROWTH(B1:B10,A1:A10,D1:D3),{})", "123")
each("INDEX(MMULT(D1:E3,A1:B2),{},{})", "123", "12")
each("INDEX(MINVERSE(A1:C3),{},{})", "123", "123")
each("MDETERM({})", ["A1:B2", "A1:C3", "B1:C2", "C1:D2", "A2:C4"])
each("{}({},{},{})", ["HYPGEOM.DIST"], ["0", "2"], ["5"], ["6,30,TRUE", "6,30,FALSE", "10,25,TRUE"])
each("WEIBULL.DIST({},0.5,2,{})", ["0.1", "1", "6"], ["TRUE", "FALSE"])
each("POISSON.DIST({},0.3,{})", ["0", "1", "4"], ["TRUE", "FALSE"])
each("NORM.INV({},{},{})", ["0.05", "0.6", "0.9999"], ["-3", "100"], ["0.1", "15"])
each("GAMMA.INV({},{},2)", ["0.05", "0.5", "0.95"], ["0.5", "3", "20"])
each("T.TEST(A1:A10,B1:B10,{},{})", "12", "123")
each("{}(A1:A10,B1:B10)", ["F.TEST", "CHISQ.TEST"])
each("Z.TEST(B1:B10,{})", ["4", "6"])
each("PMT(0.004,{},{},{},1)", ["6", "18", "240"], ["5000", "-800"], ["0", "250"])
each("EFFECT({},{})", ["0.01", "0.08", "0.2"], ["1", "12", "365"])
each("NOMINAL({},{})", ["0.01", "0.08", "0.2"], ["1", "12", "365"])
each("SLN(9000,{},{})", ["0", "500"], ["3", "7"])

# Lookups and criteria over more keys.
each("VLOOKUP({},A1:C10,{},{})", ["1", "4", "6", "8.5"], ["2", "3"], ["TRUE", "FALSE"])
each("MATCH({},B1:B10,{})", ["0.7", "2.3", "5", "20"], ["0", "1", "-1"])
each("COUNTIF(B1:B10,\"{}{}\")", [">", "<", ">=", "<=", "<>", "="], ["2.3", "5", "11.3"])
each("SUMIF(B1:B10,\"{}{}\",A1:A10)", [">", "<="], ["1", "4.4", "8"])
each("LOOKUP({},B1:B3,C1:C3)", ["1", "3", "6", "9"])

# Dates near month ends.
ENDS = ["DATE(2023,1,31)", "DATE(2023,2,28)", "DATE(2024,3,31)", "DATE(2024,4,30)", "DATE(2025,12,31)"]
each("DAYS360({},{},TRUE)", ENDS, ENDS)
each("YEARFRAC({},{},0)", ENDS, ENDS)
each("YEARFRAC({},{},1)", ENDS, ENDS)
each("EDATE({},{})", ENDS, ["1", "-1", "12", "-13"])

# Every function newer than the file format needs its prefix: take the list
# from the library.
_xlfn = open(os.path.join(os.path.dirname(os.path.abspath(__file__)), "../../../src/formula/xlfn.rs")).read()
_names = re.findall(r'"([A-Z0-9.]+)"', _xlfn[_xlfn.index("const XLFN") : _xlfn.index("const XLWS")])
_tail = _source[_source.index("\nXL = re.compile") :].replace("accuracy-probe2.xlsx", "accuracy-probe3.xlsx")
_tail = _tail.replace(
    "def stored(formula):",
    "XL = re.compile(r\"(?<![A-Za-z0-9_.])(\" + \"|\".join(map(re.escape, sorted(_names, key=len, reverse=True))) + r\")\\(\")\n\n\ndef stored(formula):",
)
exec(_tail)
