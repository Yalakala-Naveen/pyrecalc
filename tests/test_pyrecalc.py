"""Tests for pyrecalc. Fixtures are generated workbooks built with openpyxl,
including planted cached-value mismatches (written by hand-editing the
cached sheet the way a stale Excel save would leave them)."""

import os
import sys
import tempfile
import unittest

sys.path.insert(0, os.path.join(os.path.dirname(__file__), "..", "src"))

import openpyxl  # noqa: E402

from pyrecalc import Workbook  # noqa: E402
from pyrecalc.__main__ import main  # noqa: E402
from pyrecalc.errors import ExcelError  # noqa: E402


def build(cells, sheet="Sheet", extra_sheets=None):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = sheet
    for ref, val in cells.items():
        ws[ref] = val
    for name, scells in (extra_sheets or {}).items():
        ws2 = wb.create_sheet(name)
        for ref, val in scells.items():
            ws2[ref] = val
    fd, path = tempfile.mkstemp(suffix=".xlsx")
    os.close(fd)
    wb.save(path)
    return path


class EvaluatorTests(unittest.TestCase):
    def val(self, formula, cells=None, sheet="Sheet"):
        all_cells = dict(cells or {})
        all_cells["Z9"] = formula
        path = build(all_cells, sheet=sheet)
        self.addCleanup(os.unlink, path)
        return Workbook(path).value("Z9")

    def test_arithmetic_precedence(self):
        self.assertEqual(self.val("=1+2*3"), 7.0)
        self.assertEqual(self.val("=(1+2)*3"), 9.0)
        self.assertEqual(self.val("=2^3"), 8.0)
        self.assertEqual(self.val("=50%"), 0.5)
        self.assertEqual(self.val("=-3+1"), -2.0)

    def test_cell_refs_and_ranges(self):
        cells = {"A1": 10, "A2": 20, "A3": 30}
        self.assertEqual(self.val("=SUM(A1:A3)", cells), 60.0)
        self.assertEqual(self.val("=AVERAGE(A1:A3)", cells), 20.0)
        self.assertEqual(self.val("=$A$1+A2", cells), 30.0)
        self.assertEqual(self.val("=COUNT(A1:A3)", cells), 3.0)
        self.assertEqual(self.val("=MIN(A1:A3)+MAX(A1:A3)", cells), 40.0)

    def test_if_and_logic(self):
        cells = {"A1": 5}
        self.assertEqual(self.val('=IF(A1>3,"big","small")', cells), "big")
        self.assertEqual(self.val('=IF(A1>30,"big","small")', cells), "small")
        self.assertEqual(self.val("=AND(A1>1,A1<10)", cells), True)
        self.assertEqual(self.val("=NOT(A1>10)", cells), True)

    def test_text_functions(self):
        self.assertEqual(self.val('="a"&"b"'), "ab")
        self.assertEqual(self.val('=CONCAT("x","y")'), "xy")
        self.assertEqual(self.val('=LEN("hello")'), 5.0)
        self.assertEqual(self.val('=UPPER("ab")'), "AB")

    def test_math_functions(self):
        self.assertEqual(self.val("=ROUND(2.5,0)"), 3.0)
        self.assertEqual(self.val("=ROUND(2.567,2)"), 2.57)
        self.assertEqual(self.val("=ABS(-4)"), 4.0)
        self.assertEqual(self.val("=SQRT(9)"), 3.0)
        self.assertEqual(self.val("=POWER(2,10)"), 1024.0)

    def test_criteria_functions(self):
        cells = {"A1": 10, "A2": 20, "A3": 30, "B1": 1, "B2": 2, "B3": 3}
        self.assertEqual(self.val("=SUMIF(A1:A3,\">15\")", cells), 50.0)
        self.assertEqual(self.val("=SUMIF(A1:A3,\">15\",B1:B3)", cells), 5.0)
        self.assertEqual(self.val("=COUNTIF(A1:A3,\">=20\")", cells), 2.0)
        self.assertEqual(self.val("=AVERAGEIF(A1:A3,\"<25\")", cells), 15.0)
        self.assertEqual(self.val("=AVERAGEIF(A1:A3,\">100\")", cells),
                         ExcelError("#DIV/0!"))
        labels = {"A1": "Apple", "A2": "apple", "A3": "Pear", "B1": 4, "B2": 6, "B3": 9}
        self.assertEqual(self.val('=SUMIF(A1:A3,"apple",B1:B3)', labels), 10.0)
        self.assertEqual(self.val('=COUNTIF(A1:A3,"<>apple")', labels), 1.0)

    def test_lookup_functions(self):
        # price table: code, name, price in A1:C3
        cells = {"A1": "a1", "B1": "Apple", "C1": 4,
                 "A2": "b2", "B2": "Pear", "C2": 6,
                 "A3": "c3", "B3": "Fig", "C3": 9}
        self.assertEqual(self.val('=VLOOKUP("b2",A1:C3,3,FALSE)', cells), 6.0)
        self.assertEqual(self.val('=VLOOKUP("B2",A1:C3,2,FALSE)', cells), "Pear")
        self.assertEqual(self.val('=VLOOKUP("zz",A1:C3,2,FALSE)', cells),
                         ExcelError("#N/A"))
        self.assertEqual(self.val('=VLOOKUP("a1",A1:C3,4,FALSE)', cells),
                         ExcelError("#REF!"))
        self.assertEqual(self.val('=INDEX(A1:C3,2,3)', cells), 6.0)
        self.assertEqual(self.val('=INDEX(C1:C3,3)', cells), 9.0)
        self.assertEqual(self.val('=INDEX(A1:C3,9,1)', cells),
                         ExcelError("#REF!"))
        self.assertEqual(self.val('=MATCH("c3",A1:A3,0)', cells), 3.0)
        self.assertEqual(self.val('=MATCH("zz",A1:A3,0)', cells),
                         ExcelError("#N/A"))
        # lookups compose: INDEX+MATCH is the standard VLOOKUP replacement
        self.assertEqual(self.val('=INDEX(B1:B3,MATCH("a1",A1:A3,0))', cells),
                         "Apple")

    def test_xlookup(self):
        cells = {"A1": "a1", "B1": "Apple", "C1": 4,
                 "A2": "b2", "B2": "Pear", "C2": 6,
                 "A3": "c3", "B3": "Fig", "C3": 9}
        self.assertEqual(self.val('=XLOOKUP("b2",A1:A3,C1:C3)', cells), 6.0)
        self.assertEqual(self.val('=XLOOKUP("B2",A1:A3,B1:B3)', cells), "Pear")
        # no match: #N/A by default, if_not_found when supplied
        self.assertEqual(self.val('=XLOOKUP("zz",A1:A3,B1:B3)', cells),
                         ExcelError("#N/A"))
        self.assertEqual(self.val('=XLOOKUP("zz",A1:A3,B1:B3,"missing")', cells),
                         "missing")
        # search_mode -1 finds the last match
        dup = {"A1": "x", "B1": 1, "A2": "y", "B2": 2, "A3": "x", "B3": 3}
        self.assertEqual(self.val('=XLOOKUP("x",A1:A3,B1:B3,"",0,-1)', dup), 3.0)
        self.assertEqual(self.val('=XLOOKUP("x",A1:A3,B1:B3)', dup), 1.0)
        # match_mode -1 / 1: exact-or-next-smaller / larger on sorted keys
        tiers = {"A1": 0, "B1": "free", "A2": 100, "B2": "pro",
                 "A3": 500, "B3": "team"}
        self.assertEqual(self.val('=XLOOKUP(250,A1:A3,B1:B3,"",-1)', tiers), "pro")
        self.assertEqual(self.val('=XLOOKUP(250,A1:A3,B1:B3,"",1)', tiers), "team")
        self.assertEqual(self.val('=XLOOKUP(-1,A1:A3,B1:B3,"none",-1)', tiers),
                         "none")

    def test_maxifs_minifs_ifna(self):
        cells = {"A1": 10, "B1": "apple", "A2": 20, "B2": "fig",
                 "A3": 30, "B3": "apple"}
        self.assertEqual(self.val('=MAXIFS(A1:A3,B1:B3,"apple")', cells), 30.0)
        self.assertEqual(self.val('=MINIFS(A1:A3,B1:B3,"apple")', cells), 10.0)
        # Excel: MAXIFS/MINIFS return 0 when nothing matches (not an error)
        self.assertEqual(self.val('=MAXIFS(A1:A3,B1:B3,"pear")', cells), 0.0)
        self.assertEqual(self.val('=MINIFS(A1:A3,B1:B3,"pear")', cells), 0.0)
        # IFNA catches only #N/A; other errors still propagate
        self.assertEqual(self.val('=IFNA(VLOOKUP(99,A1:A3,1,FALSE),"missing")',
                                  cells), "missing")
        self.assertEqual(self.val('=IFNA(1/0,"missing")', cells),
                         ExcelError("#DIV/0!"))
        self.assertEqual(self.val('=IFNA(5,"missing")', cells), 5.0)

    def test_ifs_switch_textjoin_countblank(self):
        cells = {"A1": 10, "B1": "apple", "A2": 20, "B2": "fig",
                 "A3": 30, "B3": "apple"}
        # IFS: first true condition wins; none true is #N/A, not FALSE
        self.assertEqual(self.val('=IFS(A1>15,"high",A1>5,"mid")', cells), "mid")
        self.assertEqual(self.val('=IFS(A2>15,"high",A2>5,"mid")', cells), "high")
        self.assertEqual(self.val('=IFS(A1>50,"high")', cells),
                         ExcelError("#N/A"))
        # IFS is lazy: a matched branch never touches a later error
        self.assertEqual(self.val('=IFS(TRUE,"ok",1/0,"bad")', cells), "ok")
        # SWITCH: exact match, default, and #N/A without a default
        self.assertEqual(self.val('=SWITCH(B2,"apple","A","fig","F","other")',
                                  cells), "F")
        self.assertEqual(self.val('=SWITCH(B2,"pear","P","other")', cells),
                         "other")
        self.assertEqual(self.val('=SWITCH(B2,"pear","P")', cells),
                         ExcelError("#N/A"))
        # TEXTJOIN over a range and with explicit empty strings
        self.assertEqual(self.val('=TEXTJOIN("-",TRUE,B1:B3)', cells),
                         "apple-fig-apple")
        self.assertEqual(self.val('=TEXTJOIN(",",FALSE,"a","","b")', cells),
                         "a,,b")
        self.assertEqual(self.val('=TEXTJOIN(",",TRUE,"a","","b")', cells),
                         "a,b")
        # COUNTBLANK counts empty cells inside a range (C1 is unset)
        self.assertEqual(self.val('=COUNTBLANK(A1:C1)', cells), 1.0)
        self.assertEqual(self.val('=COUNTBLANK(A1:A3)', cells), 0.0)

    def test_approximate_lookups(self):
        # sorted tier table: threshold, label
        cells = {"A1": 0, "B1": "free", "A2": 100, "B2": "pro",
                 "A3": 500, "B3": "team"}
        self.assertEqual(self.val('=VLOOKUP(250,A1:B3,2)', cells), "pro")
        self.assertEqual(self.val('=VLOOKUP(500,A1:B3,2,TRUE)', cells), "team")
        self.assertEqual(self.val('=VLOOKUP(-1,A1:B3,2)', cells),
                         ExcelError("#N/A"))
        self.assertEqual(self.val('=MATCH(250,A1:A3,1)', cells), 2.0)
        self.assertEqual(self.val('=MATCH(100,A1:A3,1)', cells), 2.0)

    def test_multi_criteria_functions(self):
        cells = {"A1": "East", "B1": "Apple", "C1": 10,
                 "A2": "East", "B2": "Pear", "C2": 20,
                 "A3": "West", "B3": "Apple", "C3": 30}
        self.assertEqual(
            self.val('=SUMIFS(C1:C3,A1:A3,"East",B1:B3,"Apple")', cells), 10.0)
        self.assertEqual(
            self.val('=COUNTIFS(A1:A3,"East",B1:B3,"<>Fig")', cells), 2.0)
        self.assertEqual(
            self.val('=AVERAGEIFS(C1:C3,B1:B3,"Apple")', cells), 20.0)
        self.assertEqual(
            self.val('=AVERAGEIFS(C1:C3,B1:B3,"Fig")', cells),
            ExcelError("#DIV/0!"))
        self.assertEqual(
            self.val('=SUMIFS(C1:C3,A1:A3,">=100")', cells), 0.0)

    def test_sumproduct_and_rounding_family(self):
        cells = {"A1": 2, "A2": 3, "B1": 10, "B2": 20}
        self.assertEqual(self.val("=SUMPRODUCT(A1:A2,B1:B2)", cells), 80.0)
        self.assertEqual(self.val("=ROUNDUP(2.51,0)"), 3.0)
        self.assertEqual(self.val("=ROUNDDOWN(2.99,0)"), 2.0)
        self.assertEqual(self.val("=ROUNDUP(-2.51,0)"), -3.0)
        self.assertEqual(self.val("=INT(-1.5)"), -2.0)
        self.assertEqual(self.val("=MOD(7,3)"), 1.0)
        self.assertEqual(self.val("=MOD(7,0)"), ExcelError("#DIV/0!"))

    def test_more_text_functions(self):
        self.assertEqual(self.val('=LEFT("hello",2)'), "he")
        self.assertEqual(self.val('=RIGHT("hello",2)'), "lo")
        self.assertEqual(self.val('=MID("hello",2,3)'), "ell")
        self.assertEqual(self.val('=TRIM("  a   b ")'), "a b")
        self.assertEqual(self.val('=PROPER("jane doe")'), "Jane Doe")
        self.assertEqual(self.val('=LOWER("AB")'), "ab")

    def test_textbefore_textafter_substitute_replace(self):
        self.assertEqual(self.val('=TEXTBEFORE("a/b/c","/")'), "a")
        self.assertEqual(self.val('=TEXTBEFORE("a/b/c","/",2)'), "a/b")
        self.assertEqual(self.val('=TEXTBEFORE("a/b/c","/",-1)'), "a/b")
        self.assertEqual(self.val('=TEXTBEFORE("abc","x")'), ExcelError("#N/A"))
        self.assertEqual(self.val('=TEXTBEFORE("abc","x",1,0,0,"none")'), "none")
        self.assertEqual(self.val('=TEXTBEFORE("abc","x",1,0,1)'), "abc")
        self.assertEqual(self.val('=TEXTBEFORE("A/B","b",1,1)'), "A/")
        self.assertEqual(self.val('=TEXTAFTER("a/b/c","/")'), "b/c")
        self.assertEqual(self.val('=TEXTAFTER("a/b/c","/",-1)'), "c")
        self.assertEqual(self.val('=TEXTAFTER("user@host","@")'), "host")
        self.assertEqual(self.val('=TEXTAFTER("abc","x",1,0,1)'), "")
        self.assertEqual(self.val('=SUBSTITUTE("aaa","a","b")'), "bbb")
        self.assertEqual(self.val('=SUBSTITUTE("aaa","a","b",2)'), "aba")
        self.assertEqual(self.val('=SUBSTITUTE("a-b-c","-","")'), "abc")
        self.assertEqual(self.val('=SUBSTITUTE("abc","","x")'), "abc")
        self.assertEqual(self.val('=REPLACE("abcdef",2,3,"X")'), "aXef")
        self.assertEqual(self.val('=REPLACE("abc",5,0,"d")'), "abcd")
        self.assertEqual(self.val('=REPLACE("abc",0,1,"x")'), ExcelError("#VALUE!"))

    def test_find_search_exact_rept(self):
        cells = {"A1": 10, "C1": "apple", "C2": "banana"}
        self.assertEqual(self.val('=FIND("p",C1)', cells), 2.0)
        self.assertEqual(self.val('=FIND("P",C1)', cells), ExcelError("#VALUE!"))
        self.assertEqual(self.val('=FIND("a",C2,3)', cells), 4.0)
        self.assertEqual(self.val('=FIND("a",C1,10)', cells), ExcelError("#VALUE!"))
        self.assertEqual(self.val('=FIND("",C1)', cells), 1.0)
        self.assertEqual(self.val('=SEARCH("P",C1)', cells), 2.0)
        self.assertEqual(self.val('=SEARCH("b?nana",C2)', cells), 1.0)
        self.assertEqual(self.val('=SEARCH("*nan*",C2)', cells), 1.0)
        self.assertEqual(self.val('=SEARCH("z*",C1)', cells), ExcelError("#VALUE!"))
        self.assertEqual(self.val('=SEARCH("~*",C1)', cells), ExcelError("#VALUE!"))
        self.assertEqual(self.val('=EXACT(C1,"apple")', cells), True)
        self.assertEqual(self.val('=EXACT(C1,"Apple")', cells), False)
        self.assertEqual(self.val('=EXACT(A1,10)', cells), True)
        self.assertEqual(self.val('=REPT("ab",3)', cells), "ababab")
        self.assertEqual(self.val('=REPT(C1,0)', cells), "")
        self.assertEqual(self.val('=REPT("x",-1)', cells), ExcelError("#VALUE!"))

    def test_value_text_large_small(self):
        cells = {"A1": 10, "A2": 20, "A3": 30, "C1": "apple"}
        self.assertEqual(self.val('=VALUE("1,234.5")', cells), 1234.5)
        self.assertEqual(self.val('=VALUE("50%")', cells), 0.5)
        self.assertEqual(self.val('=VALUE("$1,200")', cells), 1200.0)
        self.assertEqual(self.val('=VALUE("(250)")', cells), -250.0)
        self.assertEqual(self.val('=VALUE("-3.5e2")', cells), -350.0)
        self.assertEqual(self.val('=VALUE("abc")', cells),
                         ExcelError("#VALUE!"))
        self.assertEqual(self.val('=VALUE("")', cells),
                         ExcelError("#VALUE!"))
        self.assertEqual(self.val("=VALUE(A1)", cells), 10.0)
        self.assertEqual(self.val('=TEXT(1234.567,"0.00")', cells), "1234.57")
        self.assertEqual(self.val('=TEXT(1234.5,"#,##0")', cells), "1,235")
        self.assertEqual(self.val('=TEXT(0.5,"0%")', cells), "50%")
        self.assertEqual(self.val('=TEXT(A2,"$#,##0.00")', cells), "$20.00")
        self.assertEqual(self.val('=TEXT(-1234.5,"$#,##0")', cells), "-$1,235")
        self.assertEqual(self.val('=TEXT(44927,"yyyy-mm-dd")', cells),
                         "2023-01-01")
        self.assertEqual(self.val('=TEXT(44927,"mmm d, yyyy")', cells),
                         "Jan 1, 2023")
        self.assertEqual(self.val('=TEXT(C1,"0.00")', cells), "apple")
        self.assertEqual(self.val("=LARGE(A1:A3,1)", cells), 30.0)
        self.assertEqual(self.val("=LARGE(A1:A3,2)", cells), 20.0)
        self.assertEqual(self.val("=SMALL(A1:A3,1)", cells), 10.0)
        self.assertEqual(self.val("=SMALL(A1:A3,3)", cells), 30.0)
        self.assertEqual(self.val("=LARGE(A1:A3,4)", cells),
                         ExcelError("#NUM!"))
        self.assertEqual(self.val("=SMALL(A1:A3,0)", cells),
                         ExcelError("#NUM!"))
        self.assertEqual(self.val("=LARGE(C1:C1,1)", cells),
                         ExcelError("#NUM!"))

    def test_date_serial_functions(self):
        cells = {"A1": 44927}  # 2023-01-01, a Sunday
        self.assertEqual(self.val("=DATE(2023,1,1)", cells), 44927.0)
        self.assertEqual(self.val("=DATE(2023,13,32)", cells),
                         self.val("=DATE(2024,2,1)", cells))
        self.assertEqual(self.val("=DATE(99,1,1)", cells),
                         self.val("=DATE(1999,1,1)", cells))
        # Epoch convention (shared with TEXT): serial 0 = 1899-12-30,
        # so DATE(1900,1,0) is serial 1 here; Excel's own serials agree
        # with this epoch from serial 61 on (see evaluator note).
        self.assertEqual(self.val("=DATE(1900,1,0)", cells), 1.0)
        self.assertEqual(self.val("=DATE(1900,1,-5)", cells),
                         ExcelError("#NUM!"))
        self.assertEqual(self.val("=YEAR(A1)", cells), 2023.0)
        self.assertEqual(self.val("=MONTH(A1)", cells), 1.0)
        self.assertEqual(self.val("=DAY(A1)", cells), 1.0)
        self.assertEqual(self.val("=YEAR(-1)", cells),
                         ExcelError("#NUM!"))
        self.assertEqual(self.val("=EDATE(A1,1)", cells), 44958.0)
        self.assertEqual(self.val("=EDATE(DATE(2023,1,31),1)", cells),
                         self.val("=DATE(2023,2,28)", cells))
        self.assertEqual(self.val("=EDATE(A1,-1)", cells),
                         self.val("=DATE(2022,12,1)", cells))
        self.assertEqual(self.val("=EOMONTH(A1,0)", cells), 44957.0)
        self.assertEqual(self.val("=EOMONTH(A1,1)", cells),
                         self.val("=DATE(2023,2,28)", cells))
        self.assertEqual(self.val("=WEEKDAY(A1)", cells), 1.0)
        self.assertEqual(self.val("=WEEKDAY(A1,2)", cells), 7.0)
        self.assertEqual(self.val("=WEEKDAY(A1,3)", cells), 6.0)
        self.assertEqual(self.val("=WEEKDAY(A1,9)", cells),
                         ExcelError("#VALUE!"))
        self.assertEqual(
            self.val('=DATEDIF(DATE(2023,1,1),DATE(2024,3,15),"Y")', cells),
            1.0)
        self.assertEqual(
            self.val('=DATEDIF(DATE(2023,1,1),DATE(2024,3,15),"M")', cells),
            14.0)
        self.assertEqual(
            self.val('=DATEDIF(DATE(2023,1,1),DATE(2024,3,15),"D")', cells),
            439.0)
        self.assertEqual(
            self.val('=DATEDIF(DATE(2023,1,1),DATE(2024,3,15),"YM")', cells),
            2.0)
        self.assertEqual(
            self.val('=DATEDIF(DATE(2023,1,1),DATE(2024,3,15),"YD")', cells),
            74.0)
        self.assertEqual(
            self.val('=DATEDIF(DATE(2023,1,1),DATE(2024,3,15),"MD")', cells),
            14.0)
        self.assertEqual(
            self.val('=DATEDIF(DATE(2024,1,1),DATE(2023,1,1),"D")', cells),
            ExcelError("#NUM!"))

    def test_days360_and_yearfrac(self):
        cells = {}
        v = lambda f: self.val(f, cells)  # noqa: E731
        # DAYS360 US (NASD) method
        self.assertEqual(v("=DAYS360(DATE(2011,1,30),DATE(2011,2,1))"), 1.0)
        self.assertEqual(v("=DAYS360(DATE(2011,1,31),DATE(2011,2,1))"), 1.0)
        self.assertEqual(v("=DAYS360(DATE(2023,1,1),DATE(2023,7,1))"), 180.0)
        # Feb-last start becomes the 30th; a 31st end follows it to 30
        self.assertEqual(v("=DAYS360(DATE(2023,2,28),DATE(2023,3,31))"), 30.0)
        # European method never moves February's last day
        self.assertEqual(
            v("=DAYS360(DATE(2023,2,28),DATE(2023,3,31),TRUE)"), 32.0)
        # A 31st end with a start before the 30th rolls to the next month
        self.assertEqual(v("=DAYS360(DATE(2023,1,15),DATE(2023,1,31))"), 16.0)
        self.assertEqual(
            v("=DAYS360(DATE(2023,1,15),DATE(2023,1,31),TRUE)"), 15.0)
        # YEARFRAC bases
        self.assertEqual(v("=YEARFRAC(DATE(2023,1,1),DATE(2023,7,1))"), 0.5)
        self.assertEqual(v("=YEARFRAC(DATE(2023,1,1),DATE(2023,7,1),4)"), 0.5)
        self.assertAlmostEqual(
            v("=YEARFRAC(DATE(2023,1,1),DATE(2023,7,1),3)"), 181 / 365)
        self.assertAlmostEqual(
            v("=YEARFRAC(DATE(2023,1,1),DATE(2023,7,1),2)"), 181 / 360)
        self.assertAlmostEqual(
            v("=YEARFRAC(DATE(2023,1,1),DATE(2023,7,1),1)"), 181 / 365)
        self.assertAlmostEqual(
            v("=YEARFRAC(DATE(2024,1,1),DATE(2024,7,1),1)"), 182 / 366)
        self.assertEqual(
            v("=YEARFRAC(DATE(2023,7,1),DATE(2023,1,1))"),
            ExcelError("#NUM!"))
        self.assertEqual(
            v("=YEARFRAC(DATE(2023,1,1),DATE(2023,7,1),5)"),
            ExcelError("#NUM!"))

    def test_coup_family(self):
        cells = {}
        v = lambda f: self.val(f, cells)  # noqa: E731
        s_, m_ = "DATE(2007,1,25)", "DATE(2008,11,15)"
        # Documented Excel example shape: semiannual, basis 1 (actual)
        self.assertEqual(v(f"=COUPDAYBS({s_},{m_},2,1)"), 71.0)
        self.assertEqual(v(f"=COUPDAYS({s_},{m_},2,1)"), 181.0)
        self.assertEqual(v(f"=COUPDAYSNC({s_},{m_},2,1)"), 110.0)
        self.assertEqual(v(f"=COUPNUM({s_},{m_},2,1)"), 4.0)
        self.assertEqual(v(f"=COUPNCD({s_},{m_},2,1)"), 39217.0)
        self.assertEqual(v(f"=COUPPCD({s_},{m_},2,1)"), 39036.0)
        # Basis 0 (30/360 US): period is 360/freq, counts on 30-day months
        self.assertEqual(v(f"=COUPDAYBS({s_},{m_},2,0)"), 70.0)
        self.assertEqual(v(f"=COUPDAYS({s_},{m_},2,0)"), 180.0)
        self.assertEqual(v(f"=COUPDAYSNC({s_},{m_},2,0)"), 110.0)
        # Settlement on a coupon date starts a fresh period
        self.assertEqual(v(f"=COUPDAYBS(DATE(2007,5,15),{m_},2,1)"), 0.0)
        self.assertEqual(v(f"=COUPNUM(DATE(2007,5,15),{m_},2,1)"), 3.0)
        # Settlement at/after maturity, bad frequency, bad basis: #NUM!
        self.assertEqual(v(f"=COUPNUM({m_},{s_},2,1)"), ExcelError("#NUM!"))
        self.assertEqual(v(f"=COUPNUM({s_},{m_},3,1)"), ExcelError("#NUM!"))
        self.assertEqual(v(f"=COUPNUM({s_},{m_},2,5)"), ExcelError("#NUM!"))

    def test_weeknum_isoweeknum_days(self):
        cells = {}
        v = lambda f: self.val(f, cells)  # noqa: E731
        # 2023-01-01 is a Sunday: week 1 under both default systems
        self.assertEqual(v("=WEEKNUM(DATE(2023,1,1))"), 1.0)
        self.assertEqual(v("=WEEKNUM(DATE(2023,1,8))"), 2.0)
        self.assertEqual(v("=WEEKNUM(DATE(2023,1,2),2)"), 2.0)
        self.assertEqual(v("=WEEKNUM(DATE(2023,1,1),17)"), 1.0)
        # Type 21 is the ISO week; 2023-01-01 belongs to ISO 2022-W52
        self.assertEqual(v("=WEEKNUM(DATE(2023,1,1),21)"), 52.0)
        self.assertEqual(v("=ISOWEEKNUM(DATE(2023,1,1))"), 52.0)
        self.assertEqual(v("=ISOWEEKNUM(DATE(2020,12,31))"), 53.0)
        self.assertEqual(v("=ISOWEEKNUM(DATE(2021,1,1))"), 53.0)
        self.assertEqual(v("=ISOWEEKNUM(DATE(2023,1,2))"), 1.0)
        # Invalid return type is #NUM!, never a silent default
        self.assertEqual(v("=WEEKNUM(DATE(2023,1,1),99)"),
                         ExcelError("#NUM!"))
        # DAYS(end, start) is a signed difference
        self.assertEqual(v("=DAYS(DATE(2023,1,10),DATE(2023,1,1))"), 9.0)
        self.assertEqual(v("=DAYS(DATE(2023,1,1),DATE(2023,1,10))"), -9.0)

    def test_median_percentile_quartile_rank(self):
        cells = {"A1": 10, "A2": 20, "A3": 30,
                 "B1": 4, "B2": 5, "B3": 6}
        v = lambda f: self.val(f, cells)  # noqa: E731
        # MEDIAN: middle value, or the mean of the two middle values
        self.assertEqual(v("=MEDIAN(A1:A3)"), 20.0)
        self.assertEqual(v("=MEDIAN(A1:B3)"), 8.0)
        self.assertEqual(v("=MEDIAN(C1:C3)"), ExcelError("#NUM!"))
        # PERCENTILE.INC interpolates on rank k*(n-1); PERCENTILE is its alias
        self.assertEqual(v("=PERCENTILE.INC(A1:A3,0.5)"), 20.0)
        self.assertEqual(v("=PERCENTILE(A1:A3,0.25)"), 15.0)
        self.assertEqual(v("=PERCENTILE.INC(A1:A3,0)"), 10.0)
        self.assertEqual(v("=PERCENTILE.INC(A1:A3,1)"), 30.0)
        self.assertEqual(v("=PERCENTILE.INC(A1:A3,1.5)"), ExcelError("#NUM!"))
        # PERCENTILE.EXC interpolates on rank k*(n+1); outside 1..n is #NUM!
        self.assertEqual(v("=PERCENTILE.EXC(A1:A3,0.5)"), 20.0)
        self.assertEqual(v("=PERCENTILE.EXC(A1:A3,0.25)"), 10.0)
        self.assertEqual(v("=PERCENTILE.EXC(A1:A3,0.1)"), ExcelError("#NUM!"))
        self.assertEqual(v("=PERCENTILE.EXC(A1:A3,1)"), ExcelError("#NUM!"))
        # QUARTILE.INC quart 0..4, QUARTILE.EXC quart 1..3 only
        self.assertEqual(v("=QUARTILE.INC(A1:A3,2)"), 20.0)
        self.assertEqual(v("=QUARTILE(A1:A3,1)"), 15.0)
        self.assertEqual(v("=QUARTILE.INC(A1:A3,5)"), ExcelError("#NUM!"))
        self.assertEqual(v("=QUARTILE.EXC(A1:A3,1)"), 10.0)
        self.assertEqual(v("=QUARTILE.EXC(A1:A3,0)"), ExcelError("#NUM!"))
        # RANK: largest-first by default; ties take the top rank under
        # RANK.EQ and the mean rank under RANK.AVG; ascending on order 1
        self.assertEqual(v("=RANK.EQ(20,A1:A3)"), 2.0)
        self.assertEqual(v("=RANK(30,A1:A3)"), 1.0)
        self.assertEqual(v("=RANK.EQ(10,A1:A3,1)"), 1.0)
        self.assertEqual(v("=RANK.EQ(25,A1:A3)"), ExcelError("#N/A"))
        tie = {"A1": 10, "A2": 20, "A3": 20, "A4": 40}
        vt = lambda f: self.val(f, tie)  # noqa: E731
        self.assertEqual(vt("=RANK.EQ(20,A1:A4)"), 2.0)
        self.assertEqual(vt("=RANK.AVG(20,A1:A4)"), 2.5)

    def test_choose_and_offset(self):
        cells = {"A1": 10, "A2": 20, "A3": 30,
                 "B1": 4, "B2": 5, "B3": 6}
        # CHOOSE picks by 1-based index; only the chosen branch runs.
        self.assertEqual(self.val('=CHOOSE(2,"a","b","c")', cells), "b")
        self.assertEqual(self.val("=CHOOSE(2,1/0,42)", cells), 42.0)
        self.assertEqual(self.val("=CHOOSE(1/0,\"a\",\"b\")", cells),
                         ExcelError("#DIV/0!"))
        self.assertEqual(self.val('=CHOOSE(5,"a","b")', cells),
                         ExcelError("#VALUE!"))
        self.assertEqual(self.val('=CHOOSE(0,"a","b")', cells),
                         ExcelError("#VALUE!"))
        # OFFSET shifts a reference; off-sheet targets are #REF!.
        self.assertEqual(self.val("=OFFSET(A1,1,1)", cells), 5.0)
        self.assertEqual(self.val("=OFFSET(A2,-1,0)", cells), 10.0)
        self.assertEqual(self.val("=OFFSET(A1,-1,0)", cells),
                         ExcelError("#REF!"))
        self.assertEqual(self.val("=OFFSET(A1,0,0,0,1)", cells),
                         ExcelError("#REF!"))
        # Sized / ranged results feed aggregates like a range.
        self.assertEqual(self.val("=SUM(OFFSET(A1,1,0,2,2))", cells), 61.0)
        self.assertEqual(self.val("=SUM(OFFSET(A1:A3,0,1))", cells), 15.0)

    def test_networkdays_intl_workday_intl(self):
        cells = {"E1": 44930.0}
        # .INTL variants: code 11 = Sunday-only weekend, so Saturday
        # counts as a working day; code 7 = Fri/Sat weekend.
        self.assertEqual(
            self.val("=NETWORKDAYS.INTL(DATE(2023,1,2),DATE(2023,1,8),11)",
                     cells), 6.0)
        self.assertEqual(
            self.val("=NETWORKDAYS.INTL(DATE(2023,1,2),DATE(2023,1,8),7)",
                     cells), 5.0)
        # Weekend as a Mon..Sun 0/1 string: Sat/Sun, then Monday-only.
        self.assertEqual(
            self.val('=NETWORKDAYS.INTL(DATE(2023,1,2),DATE(2023,1,6),'
                     '"0000011")', cells), 5.0)
        self.assertEqual(
            self.val('=NETWORKDAYS.INTL(DATE(2023,1,2),DATE(2023,1,6),'
                     '"1000000")', cells), 4.0)
        # Holidays ride in the fourth argument, after the weekend.
        self.assertEqual(
            self.val("=NETWORKDAYS.INTL(DATE(2023,1,2),DATE(2023,1,6),11,"
                     "DATE(2023,1,4))", cells), 4.0)
        # Invalid weekend specs are #VALUE!, never a silent default.
        self.assertEqual(
            self.val("=NETWORKDAYS.INTL(DATE(2023,1,2),DATE(2023,1,6),8)",
                     cells), ExcelError("#VALUE!"))
        self.assertEqual(
            self.val('=NETWORKDAYS.INTL(DATE(2023,1,2),DATE(2023,1,6),'
                     '"1111111")', cells), ExcelError("#VALUE!"))
        # WORKDAY.INTL: with a Sunday-only weekend, Saturday is the
        # next working day after Friday; a Saturday holiday pushes on.
        self.assertEqual(
            self.val("=WORKDAY.INTL(DATE(2023,1,6),1,11)", cells), 44933.0)
        self.assertEqual(
            self.val('=WORKDAY.INTL(DATE(2023,1,6),1,"0000010")', cells),
            44934.0)
        self.assertEqual(
            self.val("=WORKDAY.INTL(DATE(2023,1,6),1,11,DATE(2023,1,7))",
                     cells), 44935.0)

    def test_time_hour_minute_second(self):
        cells = {}
        # TIME is the fraction of the day; overflow rolls forward
        # and the total wraps at 24h, as in Excel.
        self.assertEqual(self.val("=TIME(12,0,0)", cells), 0.5)
        self.assertEqual(self.val("=TIME(0,90,0)", cells), 0.0625)
        self.assertEqual(self.val("=TIME(25,0,0)", cells), 1 / 24)
        # A negative total is #NUM!, never a wrapped time.
        self.assertEqual(self.val("=TIME(-1,0,0)", cells),
                         ExcelError("#NUM!"))
        # HOUR/MINUTE/SECOND read the time part of a serial and
        # discard the date part.
        self.assertEqual(self.val("=HOUR(TIME(13,30,15))", cells), 13.0)
        self.assertEqual(self.val("=MINUTE(TIME(13,30,15))", cells), 30.0)
        self.assertEqual(self.val("=SECOND(TIME(13,30,15))", cells), 15.0)
        self.assertEqual(self.val("=HOUR(44927.75)", cells), 18.0)
        self.assertEqual(self.val("=MINUTE(44927.5625)", cells), 30.0)
        self.assertEqual(self.val("=SECOND(TIME(0,0,90))", cells), 30.0)
        self.assertEqual(self.val("=HOUR(-1)", cells), ExcelError("#NUM!"))

    def test_datevalue_timevalue(self):
        cells = {}
        # DATEVALUE: every accepted shape lands on the same serial
        # DATE(2023,1,1) builds (44927).
        for text in ("2023-01-01", "1/1/2023", "1-1-2023", "1-Jan-2023",
                     "1 Jan 2023", "January 1, 2023", "Jan 1, 2023",
                     "1/1/23"):
            self.assertEqual(
                self.val(f'=DATEVALUE("{text}")', cells), 44927.0, text)
        # Two-digit years 30-99 land in the 1900s (Excel's rule).
        self.assertEqual(self.val('=DATEVALUE("1/1/30")', cells),
                         self.val("=DATE(1930,1,1)", cells))
        # A combined date+time string keeps only its date part.
        self.assertEqual(
            self.val('=DATEVALUE("2023-01-01 13:30")', cells), 44927.0)
        self.assertEqual(
            self.val('=DATEVALUE("January 1, 2023 1:30 PM")', cells),
            44927.0)
        # Invalid dates, missing years, and non-text are #VALUE!.
        for bad in ("2023-02-30", "hello", "1-Jan", "13/1/2023"):
            self.assertEqual(
                self.val(f'=DATEVALUE("{bad}")', cells),
                ExcelError("#VALUE!"), bad)
        self.assertEqual(self.val("=DATEVALUE(44927)", cells),
                         ExcelError("#VALUE!"))
        # TIMEVALUE: the fraction of the day; AM/PM folds into 24h.
        self.assertEqual(self.val('=TIMEVALUE("13:30")', cells), 0.5625)
        self.assertEqual(self.val('=TIMEVALUE("1:30 PM")', cells), 0.5625)
        self.assertEqual(self.val('=TIMEVALUE("12:00 AM")', cells), 0.0)
        self.assertEqual(self.val('=TIMEVALUE("12:00 PM")', cells), 0.5)
        self.assertEqual(self.val('=TIMEVALUE("13:30:15")', cells),
                         48615 / 86400)
        # A combined date+time string keeps only its time part.
        self.assertEqual(
            self.val('=TIMEVALUE("2023-01-01 13:30")', cells), 0.5625)
        # Out-of-range fields and non-text are #VALUE!.
        for bad in ("25:00", "13:60", "hello"):
            self.assertEqual(
                self.val(f'=TIMEVALUE("{bad}")', cells),
                ExcelError("#VALUE!"), bad)
        self.assertEqual(self.val("=TIMEVALUE(0.5)", cells),
                         ExcelError("#VALUE!"))
        # The pair round-trips through the existing readers.
        self.assertEqual(
            self.val('=HOUR(TIMEVALUE("13:30:15"))', cells), 13.0)
        self.assertEqual(
            self.val('=YEAR(DATEVALUE("2023-01-01"))', cells), 2023.0)

    def test_networkdays_workday_and_ref_shape(self):
        cells = {"E1": 44930.0}  # 2023-01-04, a Wednesday holiday below
        # Jan 2–6, 2023 is Mon–Fri; Jan 2–8 adds only the weekend.
        self.assertEqual(
            self.val("=NETWORKDAYS(DATE(2023,1,2),DATE(2023,1,6))", cells),
            5.0)
        self.assertEqual(
            self.val("=NETWORKDAYS(DATE(2023,1,2),DATE(2023,1,8))", cells),
            5.0)
        self.assertEqual(
            self.val("=NETWORKDAYS(DATE(2023,1,6),DATE(2023,1,2))", cells),
            -5.0)
        # A weekday holiday in a range removes one day; the same
        # holiday passed as a scalar works too.
        self.assertEqual(
            self.val("=NETWORKDAYS(DATE(2023,1,2),DATE(2023,1,6),E1:E1)",
                     cells), 4.0)
        self.assertEqual(
            self.val("=NETWORKDAYS(DATE(2023,1,2),DATE(2023,1,6),"
                     "DATE(2023,1,4))", cells), 4.0)
        # WORKDAY skips weekends and holidays; 0 days returns the start.
        self.assertEqual(
            self.val("=WORKDAY(DATE(2023,1,6),1)", cells), 44935.0)
        # (Expectation corrected during the build: 2023-01-01 is
        # serial 44927, so Fri 2022-12-30 is 44925, not 44924.)
        self.assertEqual(
            self.val("=WORKDAY(DATE(2023,1,2),-1)", cells), 44925.0)
        self.assertEqual(
            self.val("=WORKDAY(DATE(2023,1,6),1,DATE(2023,1,9))", cells),
            44936.0)
        self.assertEqual(
            self.val("=WORKDAY(DATE(2023,1,2),0)", cells), 44928.0)
        # Reference shape reads the node, not the (possibly empty) cell.
        self.assertEqual(self.val("=ROW(B2)", cells), 2.0)
        self.assertEqual(self.val("=COLUMN(B2)", cells), 2.0)
        self.assertEqual(self.val("=ROWS(A1:B3)", cells), 3.0)
        self.assertEqual(self.val("=COLUMNS(A1:B3)", cells), 2.0)
        self.assertEqual(self.val("=SUM(ROW(A1:A3))", cells), 6.0)
        self.assertEqual(self.val("=SUM(COLUMN(A1:C1))", cells), 6.0)
        self.assertEqual(self.val("=ROW()", cells), ExcelError("#VALUE!"))

    def test_errors_are_values(self):
        self.assertEqual(self.val("=1/0"), ExcelError("#DIV/0!"))
        self.assertEqual(self.val("=NOSUCHFN(1)"), ExcelError("#NAME?"))
        self.assertEqual(self.val('=IFERROR(1/0,"fallback")'), "fallback")
        # error propagates through a dependent formula
        path = build({"A1": "=1/0", "A2": "=A1+1"})
        self.addCleanup(os.unlink, path)
        self.assertEqual(Workbook(path).value("A2"), ExcelError("#DIV/0!"))

    def test_comparisons(self):
        self.assertEqual(self.val("=1<2"), True)
        self.assertEqual(self.val("=2<>2"), False)
        self.assertEqual(self.val('="a"="A"'), True)  # Excel compares case-insensitively

    def test_cross_sheet_ref(self):
        path = build({"A1": "=Inputs!B3*2"}, extra_sheets={"Inputs": {"B3": 21}})
        self.addCleanup(os.unlink, path)
        wb = Workbook(path)
        self.assertEqual(wb.value("A1"), 42.0)
        wb.set("Inputs!B3", 0.12)
        self.assertEqual(wb.value("A1"), 0.24)

    def test_circular_reference_detected(self):
        path = build({"A1": "=A2+1", "A2": "=A1+1"})
        self.addCleanup(os.unlink, path)
        self.assertEqual(Workbook(path).value("A1"), ExcelError("#CIRC!"))


class VerifyTests(unittest.TestCase):
    def test_verify_clean_and_mismatch(self):
        # openpyxl writes no cached values, so verify() has nothing to
        # contradict: checked counts, no mismatches.
        path = build({"A1": 2, "A2": "=A1*3"})
        self.addCleanup(os.unlink, path)
        report = Workbook(path).verify()
        self.assertEqual(report.checked, 1)
        self.assertTrue(report.ok)

        # a stale cached value (what an out-of-date Excel save leaves
        # behind) that disagrees with the formula must be a mismatch.
        wb = Workbook(path)
        wb._cached[("Sheet", "A2")] = 999
        report = wb.verify()
        self.assertFalse(report.ok)
        self.assertEqual(len(report.mismatches), 1)
        self.assertEqual(report.mismatches[0].computed, 6.0)

    def test_cli_value_and_check(self):
        path = build({"A1": 3, "A2": "=A1*A1"})
        self.addCleanup(os.unlink, path)
        self.assertEqual(main(["value", path, "A2"]), 0)
        self.assertEqual(main(["check", path]), 0)
        self.assertEqual(main(["bogus", path]), 2)


if __name__ == "__main__":
    unittest.main()
