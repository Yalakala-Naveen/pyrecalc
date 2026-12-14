"""Produce tools/parity_expected.json: Python-side results for the parity battery."""
import json
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent / "src"))
from pyrecalc.evaluator import Evaluator, iter_range  # noqa: E402
from pyrecalc.errors import ExcelError  # noqa: E402
from pyrecalc.parser import parse  # noqa: E402

GRID = {"A1": 10.0, "A2": 20.0, "A3": 30.0, "B1": 4.0, "B2": 5.0, "B3": 6.0,
        "C1": "apple", "C2": "banana", "C3": "apple", "D1": 2.5, "D2": -3.0, "D3": 0.0}

FORMULAS = [
    "A1+B1*2", "SUM(A1:A3)", "AVERAGE(B1:B3)", "MAX(A1:B3)-MIN(A1:B3)",
    "IF(A1>B1,\"big\",\"small\")", "SUMIF(C1:C3,\"apple\",A1:A3)",
    "COUNTIF(C1:C3,\"apple\")", "AVERAGEIF(C1:C3,\"apple\",A1:A3)",
    "SUMPRODUCT(A1:A3,B1:B3)", "ROUND(D1,0)", "ROUNDUP(D1,0)", "ROUNDDOWN(2.9,0)",
    "INT(-1.5)", "MOD(10,3)", "ABS(D2)", "SQRT(16)", "POWER(2,10)",
    "LEFT(C1,3)", "RIGHT(C2,4)", "MID(C1,2,3)", "LEN(C2)", "TRIM(\"  a  b  \")",
    "PROPER(\"hello world\")", "1/0", "IFERROR(1/0,\"caught\")", "COUNT(A1:B3)",
    "COUNTA(C1:C3)", "A1&\" items\"", "\"Apple\"=C1", "AND(A1>B1,B2>0)", "NOT(FALSE)",
    "50%", "SUM(A1:A3)/COUNT(A1:A3)", "NOSUCHFN(1)",
    "VLOOKUP(20,A1:C3,3,FALSE)", "VLOOKUP(25,A1:C3,3)", "VLOOKUP(5,A1:C3,3)",
    "INDEX(A1:C3,2,3)", "INDEX(C1:C3,3)", "MATCH(\"banana\",C1:C3,0)",
    "MATCH(25,A1:A3,1)", "SUMIFS(A1:A3,C1:C3,\"apple\")",
    "COUNTIFS(C1:C3,\"apple\",A1:A3,\">15\")", "AVERAGEIFS(A1:A3,C1:C3,\"apple\")",
    "XLOOKUP(\"banana\",C1:C3,B1:B3)", "XLOOKUP(\"fig\",C1:C3,B1:B3,\"missing\")",
    "XLOOKUP(25,A1:A3,B1:B3,\"\",-1)", "XLOOKUP(25,A1:A3,B1:B3,\"\",1)",
    "XLOOKUP(\"apple\",C1:C3,A1:A3,\"\",0,-1)",
    "MAXIFS(A1:A3,C1:C3,\"apple\")", "MINIFS(A1:A3,C1:C3,\"apple\")",
    "MAXIFS(A1:A3,C1:C3,\"fig\")", "MINIFS(B1:B3,A1:A3,\">15\")",
    "IFNA(VLOOKUP(99,A1:A3,1,FALSE),\"missing\")", "IFNA(1/0,\"missing\")",
    "IFS(A1>15,\"high\",A1>5,\"mid\")", "IFS(A2>15,\"high\",A2>5,\"mid\")",
    "IFS(A1>50,\"high\")", "IFS(TRUE,\"ok\",1/0,\"bad\")",
    "SWITCH(C2,\"apple\",\"A\",\"banana\",\"B\",\"other\")",
    "SWITCH(C1,\"fig\",\"F\",\"other\")", "SWITCH(C1,\"fig\",\"F\")",
    "TEXTJOIN(\"-\",TRUE,C1:C3)", "TEXTJOIN(\",\",FALSE,\"a\",\"\",\"b\")",
    "TEXTJOIN(\",\",TRUE,\"a\",\"\",\"b\")", "COUNTBLANK(A1:E1)",
    "COUNTBLANK(A1:A3)",
    "TEXTBEFORE(C2,\"a\")", "TEXTBEFORE(\"a/b/c\",\"/\",2)",
    "TEXTBEFORE(C1,\"z\")", "TEXTBEFORE(C1,\"z\",1,0,0,\"none\")",
    "TEXTAFTER(C1,\"p\")", "TEXTAFTER(C2,\"n\")",
    "TEXTAFTER(C2,\"z\",1,0,1)", "SUBSTITUTE(C1,\"p\",\"P\")",
    "SUBSTITUTE(C2,\"a\",\"\",2)", "REPLACE(C1,2,3,\"X\")",
    "FIND(\"p\",C1)", "FIND(\"P\",C1)", "FIND(\"a\",C2,3)",
    "FIND(\"\",C1)", "SEARCH(\"P\",C1)", "SEARCH(\"b?nana\",C2)",
    "SEARCH(\"*nan*\",C2)", "SEARCH(\"z*\",C1)", "EXACT(C1,\"apple\")",
    "EXACT(C1,\"Apple\")", "EXACT(A1,10)", "REPT(\"ab\",3)",
    "REPT(C1,0)", "REPT(\"x\",-1)",
    "VALUE(\"1,234.5\")", "VALUE(\"50%\")", "VALUE(\"$1,200\")",
    "VALUE(\"(250)\")", "VALUE(\"abc\")", "VALUE(A1)",
    "TEXT(1234.567,\"0.00\")", "TEXT(D1,\"#,##0\")", "TEXT(0.5,\"0%\")",
    "TEXT(A2,\"$#,##0.00\")", "TEXT(44927,\"yyyy-mm-dd\")",
    "TEXT(44927,\"mmm d, yyyy\")", "TEXT(C1,\"0.00\")",
    "LARGE(A1:A3,1)", "LARGE(A1:A3,2)", "SMALL(A1:A3,2)",
    "LARGE(A1:A3,4)", "SMALL(C1:C3,1)", "LARGE(B1:B3,3)",
    "DATE(2023,1,1)", "DATE(2023,13,32)", "DATE(99,1,1)",
    "DATE(1900,1,-5)", "YEAR(44927)", "MONTH(44927)", "DAY(44927)",
    "YEAR(-1)", "EDATE(44927,1)", "EDATE(DATE(2023,1,31),1)",
    "EDATE(44927,-1)", "EOMONTH(44927,0)", "EOMONTH(44927,1)",
    "WEEKDAY(44927)", "WEEKDAY(44927,2)", "WEEKDAY(44927,3)",
    "WEEKDAY(44927,9)",
    "DATEDIF(DATE(2023,1,1),DATE(2024,3,15),\"Y\")",
    "DATEDIF(DATE(2023,1,1),DATE(2024,3,15),\"M\")",
    "DATEDIF(DATE(2023,1,1),DATE(2024,3,15),\"D\")",
    "DATEDIF(DATE(2023,1,1),DATE(2024,3,15),\"YM\")",
    "DATEDIF(DATE(2023,1,1),DATE(2024,3,15),\"YD\")",
    "DATEDIF(DATE(2023,1,1),DATE(2024,3,15),\"MD\")",
    "DATEDIF(DATE(2024,1,1),DATE(2023,1,1),\"D\")",
    "CHOOSE(2,\"a\",\"b\",\"c\")", "CHOOSE(A1-8,\"x\",\"y\")",
    "CHOOSE(5,\"a\",\"b\")", "CHOOSE(2,1/0,42)", "CHOOSE(1/0,\"a\",\"b\")",
    "CHOOSE(0,\"a\",\"b\")",
    "OFFSET(A1,1,1)", "OFFSET(A2,-1,0)", "OFFSET(A1,0,0)",
    "OFFSET(A1,-1,0)", "SUM(OFFSET(A1,1,0,2,2))",
    "INDEX(OFFSET(A1,0,1,3,1),2)", "OFFSET(A1,0,0,0,1)",
    "SUM(OFFSET(A1:A3,0,1))", "OFFSET(B2,1,-1)",
    "NETWORKDAYS(DATE(2023,1,2),DATE(2023,1,6))",
    "NETWORKDAYS(DATE(2023,1,2),DATE(2023,1,8))",
    "NETWORKDAYS(DATE(2023,1,6),DATE(2023,1,2))",
    "NETWORKDAYS(DATE(2023,1,2),DATE(2023,1,6),DATE(2023,1,4))",
    "WORKDAY(DATE(2023,1,6),1)", "WORKDAY(DATE(2023,1,2),-1)",
    "WORKDAY(DATE(2023,1,6),1,DATE(2023,1,9))",
    "WORKDAY(DATE(2023,1,2),0)",
    "NETWORKDAYS.INTL(DATE(2023,1,2),DATE(2023,1,8),11)",
    "NETWORKDAYS.INTL(DATE(2023,1,2),DATE(2023,1,8),7)",
    "NETWORKDAYS.INTL(DATE(2023,1,2),DATE(2023,1,6),\"0000011\")",
    "NETWORKDAYS.INTL(DATE(2023,1,2),DATE(2023,1,6),\"1000000\")",
    "NETWORKDAYS.INTL(DATE(2023,1,2),DATE(2023,1,6),11,DATE(2023,1,4))",
    "NETWORKDAYS.INTL(DATE(2023,1,2),DATE(2023,1,6),8)",
    "NETWORKDAYS.INTL(DATE(2023,1,2),DATE(2023,1,6),\"1111111\")",
    "WORKDAY.INTL(DATE(2023,1,6),1,11)",
    "WORKDAY.INTL(DATE(2023,1,6),1,\"0000010\")",
    "WORKDAY.INTL(DATE(2023,1,6),1,11,DATE(2023,1,7))",
    "ROW(B2)", "COLUMN(B2)", "ROWS(A1:B3)", "COLUMNS(A1:B3)",
    "SUM(ROW(A1:A3))", "SUM(COLUMN(A1:C1))", "ROW()",
    "TIME(12,0,0)", "TIME(0,90,0)", "TIME(13,30,0)",
    "HOUR(TIME(13,30,15))", "MINUTE(TIME(13,30,15))",
    "SECOND(TIME(13,30,15))", "HOUR(0.75)", "MINUTE(44927.5625)",
    "SECOND(TIME(0,0,90))", "HOUR(TIME(25,0,0))", "HOUR(-1)",
    "TIME(-1,0,0)",
    "DATEVALUE(\"2023-01-01\")", "DATEVALUE(\"1/1/2023\")",
    "DATEVALUE(\"1-Jan-2023\")", "DATEVALUE(\"January 1, 2023\")",
    "DATEVALUE(\"1/1/23\")", "DATEVALUE(\"1/1/30\")",
    "DATEVALUE(\"2023-01-01 13:30\")", "DATEVALUE(\"2023-02-30\")",
    "DATEVALUE(\"hello\")", "DATEVALUE(44927)",
    "TIMEVALUE(\"13:30\")", "TIMEVALUE(\"1:30 PM\")",
    "TIMEVALUE(\"12:00 AM\")", "TIMEVALUE(\"12:00 PM\")",
    "TIMEVALUE(\"13:30:15\")", "TIMEVALUE(\"2023-01-01 13:30\")",
    "TIMEVALUE(\"25:00\")", "TIMEVALUE(\"hello\")",
    "HOUR(TIMEVALUE(\"13:30:15\"))",
    "DAYS360(DATE(2011,1,30),DATE(2011,2,1))",
    "DAYS360(DATE(2011,1,31),DATE(2011,2,1))",
    "DAYS360(DATE(2023,1,1),DATE(2023,7,1))",
    "DAYS360(DATE(2023,2,28),DATE(2023,3,31))",
    "DAYS360(DATE(2023,2,28),DATE(2023,3,31),TRUE)",
    "DAYS360(DATE(2023,1,15),DATE(2023,1,31))",
    "DAYS360(DATE(2023,1,15),DATE(2023,1,31),TRUE)",
    "YEARFRAC(DATE(2023,1,1),DATE(2023,7,1))",
    "YEARFRAC(DATE(2023,1,1),DATE(2023,7,1),4)",
    "YEARFRAC(DATE(2023,1,1),DATE(2024,1,1),0)",
    "YEARFRAC(DATE(2023,7,1),DATE(2023,1,1))",
    "YEARFRAC(DATE(2023,1,1),DATE(2023,7,1),5)",
    "COUPDAYBS(DATE(2007,1,25),DATE(2008,11,15),2,1)",
    "COUPDAYS(DATE(2007,1,25),DATE(2008,11,15),2,1)",
    "COUPDAYSNC(DATE(2007,1,25),DATE(2008,11,15),2,1)",
    "COUPNUM(DATE(2007,1,25),DATE(2008,11,15),2,1)",
    "COUPNCD(DATE(2007,1,25),DATE(2008,11,15),2,1)",
    "COUPPCD(DATE(2007,1,25),DATE(2008,11,15),2,1)",
    "COUPDAYBS(DATE(2007,1,25),DATE(2008,11,15),2,0)",
    "COUPDAYS(DATE(2007,1,25),DATE(2008,11,15),2,0)",
    "COUPDAYSNC(DATE(2007,1,25),DATE(2008,11,15),2,0)",
    "COUPDAYBS(DATE(2007,5,15),DATE(2008,11,15),2,1)",
    "COUPNUM(DATE(2007,5,15),DATE(2008,11,15),2,1)",
    "COUPNUM(DATE(2008,11,15),DATE(2007,1,25),2,1)",
    "WEEKNUM(DATE(2023,1,1))", "WEEKNUM(DATE(2023,1,8))",
    "WEEKNUM(DATE(2023,1,2),2)", "WEEKNUM(DATE(2023,1,1),17)",
    "WEEKNUM(DATE(2023,1,1),21)", "WEEKNUM(DATE(2023,1,1),99)",
    "ISOWEEKNUM(DATE(2023,1,1))", "ISOWEEKNUM(DATE(2020,12,31))",
    "ISOWEEKNUM(DATE(2021,1,1))", "ISOWEEKNUM(DATE(2023,1,2))",
    "DAYS(DATE(2023,1,10),DATE(2023,1,1))",
    "DAYS(DATE(2023,1,1),DATE(2023,1,10))",
    "MEDIAN(A1:A3)", "MEDIAN(A1:B3)", "MEDIAN(C1:C3)",
    "PERCENTILE.INC(A1:A3,0.5)", "PERCENTILE(A1:A3,0.25)",
    "PERCENTILE.INC(A1:A3,0)", "PERCENTILE.INC(A1:A3,1)",
    "PERCENTILE.INC(A1:A3,1.5)", "PERCENTILE.EXC(A1:A3,0.5)",
    "PERCENTILE.EXC(A1:A3,0.25)", "PERCENTILE.EXC(A1:A3,0.1)",
    "QUARTILE.INC(A1:A3,2)", "QUARTILE(A1:A3,1)", "QUARTILE.INC(A1:A3,5)",
    "QUARTILE.EXC(A1:A3,1)", "QUARTILE.EXC(A1:A3,0)",
    "RANK.EQ(20,A1:A3)", "RANK(30,A1:A3)", "RANK.EQ(10,A1:A3,1)",
    "RANK.EQ(25,A1:A3)", "RANK.AVG(20,A1:A3)",
]


def fmt(v):
    if isinstance(v, ExcelError):
        return v.code
    if isinstance(v, bool):
        return "TRUE" if v else "FALSE"
    if v is None:
        return ""
    if isinstance(v, float) and v == int(v):
        return str(int(v))
    return str(v)


def main():
    ev = Evaluator(lambda sheet, ref: GRID.get(ref),
                   lambda sheet, a, b: [GRID.get(r) for r in iter_range(a, b)],
                   "Sheet1")
    out = [{"formula": f, "python": fmt(ev.eval(parse(f)))} for f in FORMULAS]
    dest = Path(__file__).with_name("parity_expected.json")
    dest.write_text(json.dumps(out, indent=1))
    print(f"wrote {len(out)} cases to {dest}")


if __name__ == "__main__":
    main()
