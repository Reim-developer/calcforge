#!/usr/bin/env python3
"""Generate the differential corpus.

Each workbook is written with openpyxl (formulas without cached values),
then recalculated by LibreOffice headless, which stores computed cached
values. The resulting XLSX files under tests/corpus/ are the fixtures the
test suite gates against: calcforge must reproduce every cached value.

Usage: python3 scripts/generate-corpus.py
Requires: openpyxl, soffice (LibreOffice) on PATH.
"""
import subprocess
import sys
from pathlib import Path

from openpyxl import Workbook
from openpyxl.worksheet.formula import ArrayFormula

ROOT = Path(__file__).resolve().parent.parent
CORPUS_DIR = ROOT / "tests" / "corpus"
RAW_DIR = ROOT / "tests" / "corpus-raw"

# Each workbook: {sheet: {address: value-or-formula}}
WORKBOOKS: dict[str, dict[str, dict[str, object]]] = {
    "math": {
        "Sheet1": {
            "A1": 10, "A2": 20, "A3": -5, "A4": 2.675, "A5": 7,
            "B1": "=SUM(A1:A5)", "B2": "=PRODUCT(A1:A2)", "B3": "=ROUND(A4,2)",
            "B4": "=ROUND(2.5,0)", "B5": "=ROUND(-2.5,0)", "B6": "=ROUNDUP(3.14159,2)",
            "B7": "=ROUNDDOWN(3.14159,2)", "B8": "=ABS(A3)", "B9": "=MOD(10,3)",
            "B10": "=MOD(-10,3)", "B11": "=POWER(2,10)", "B12": "=SQRT(144)",
            "B13": "=SQRT(-1)", "B14": "=INT(-1.5)", "B15": "=TRUNC(8.9)",
            "B16": "=SUMPRODUCT(A1:A2,A1:A2)", "B17": "=1/0", "B18": "=0/0",
            "B19": "=2^3^2", "B20": "=-2^2", "B21": "=50%", "B22": "=A1+A2*2",
            "B23": "=(A1+A2)*2", "B24": "=FACT(5)", "B25": "=GCD(12,18)",
            "B26": "=LCM(4,6)", "B27": "=QUOTIENT(10,3)", "B28": "=SIGN(-8)",
            "B29": "=EVEN(3)", "B30": "=ODD(4)", "B31": "=CEILING(4.2,1)",
            "B32": "=FLOOR(4.8,1)", "B33": "=MROUND(10,3)", "B34": "=SUMSQ(3,4)",
            "B35": "=LN(2.718281828459045)", "B36": "=LOG10(1000)", "B37": "=LOG(8,2)",
            "B38": "=EXP(1)", "B39": "=PI()", "B40": "=SUM(A1:A5,100)",
        }
    },
    "logical": {
        "Sheet1": {
            "A1": 5, "A2": 15,
            "B1": '=IF(A1>10,"big","small")', "B2": '=IF(A2>10,"big","small")',
            "B3": "=AND(TRUE,1=1)", "B4": "=OR(FALSE,2>1)", "B5": "=NOT(FALSE)",
            "B6": '=IFERROR(1/0,"caught")', "B7": '=IFNA(NA(),"missing")',
            "B8": '=IFS(A1>10,"a",A1>3,"b",TRUE,"c")', "B9": '=SWITCH(2,1,"one",2,"two","other")',
            "B10": '=CHOOSE(2,"a","b","c")', "B11": "=IF(TRUE,1,1/0)",
            "B12": "=IF(FALSE,1/0,2)", "B13": "=XOR(TRUE,FALSE)", "B14": "=TRUE()",
            "B15": "=FALSE()", "B16": "=NA()", "B17": '=IF(A1=5,"five")',
            "B18": "=IF(A1=6,\"six\")", "B19": "=AND(1,2,3)", "B20": "=OR(0,0)",
        }
    },
    "text": {
        "Sheet1": {
            "A1": "Hello World", "A2": "  padded  text  ", "A3": "abcabc",
            "B1": "=UPPER(A1)", "B2": "=LOWER(A1)", "B3": "=LEN(A1)",
            "B4": "=LEFT(A1,5)", "B5": "=RIGHT(A1,5)", "B6": "=MID(A1,7,5)",
            "B7": '=CONCAT(A1,"!")', "B8": '=TEXTJOIN("-",TRUE,"a","","b")',
            "B9": '=TEXTJOIN("-",FALSE,"a","","b")', "B10": "=TRIM(A2)",
            "B11": '=SUBSTITUTE(A3,"b","X")', "B12": '=SUBSTITUTE(A3,"b","X",2)',
            "B13": '=FIND("o",A1)', "B14": '=SEARCH("WORLD",A1)',
            "B15": '=FIND("z",A1)', "B16": '=EXACT("a","A")', "B17": '=EXACT("a","a")',
            "B18": '=REPT("ab",3)', "B19": "=PROPER(\"hello world\")",
            "B20": '=REPLACE(A1,7,5,"There")', "B21": "=CODE(\"A\")", "B22": "=CHAR(66)",
            "B23": '=VALUE("42.5")', "B24": '=VALUE("abc")', "B25": '=TEXT(3.14159,"0.00")',
            "B26": '=TEXT(0.5,"0%")', "B27": '=TEXT(1234.5,"#,##0.00")',
            "B28": '=CONCATENATE("a","b","c")', "B29": "=LEFT(A1)", "B30": '=SEARCH("h?llo",A1)',
            "B31": '=T(A1)', "B32": "=T(42)", "B33": '=FIXED(1234.567,2)',
            "B34": '=DOLLAR(1234.5)', "B35": '=CLEAN("a"&CHAR(9)&"b")',
        }
    },
    "lookup": {
        "Data": {
            "A1": "apple", "B1": 10, "A2": "banana", "B2": 20, "A3": "cherry", "B3": 30,
            "A4": "date", "B4": 40, "D1": 1, "D2": 5, "D3": 10, "D4": 20,
            "E1": "low", "E2": "mid", "E3": "high", "E4": "top",
        },
        "Sheet1": {
            "A1": '=VLOOKUP("banana",Data!A1:B4,2,FALSE)',
            "A2": '=VLOOKUP("fig",Data!A1:B4,2,FALSE)',
            "A3": "=VLOOKUP(7,Data!D1:E4,2,TRUE)",
            "A4": '=INDEX(Data!B1:B4,3)',
            "A5": '=MATCH("cherry",Data!A1:A4,0)',
            "A6": "=MATCH(12,Data!D1:D4,1)",
            "A7": '=INDEX(Data!B1:B4,MATCH("date",Data!A1:A4,0))',
            "A8": "=ROW(Data!B3)", "A9": "=COLUMN(Data!B3)",
            "A10": "=ROWS(Data!A1:B4)", "A11": "=COLUMNS(Data!A1:B4)",
            "A12": '=XLOOKUP("apple",Data!A1:A4,Data!B1:B4)',
            "A13": '=XLOOKUP("fig",Data!A1:A4,Data!B1:B4,-1)',
            "A14": "=OFFSET(Data!A1,2,1)",
            "A15": '=HLOOKUP("banana",Data!A1:B4,2,FALSE)',
        },
    },
    "statistical": {
        "Sheet1": {
            "A1": 10, "A2": 20, "A3": 30, "A4": 40, "A5": "text", "A6": 50,
            "B1": "=AVERAGE(A1:A6)", "B2": "=MIN(A1:A6)", "B3": "=MAX(A1:A6)",
            "B4": "=COUNT(A1:A6)", "B5": "=COUNTA(A1:A6)", "B6": "=MEDIAN(A1:A4)",
            "B7": '=COUNTIF(A1:A6,">25")', "B8": '=SUMIF(A1:A6,">25")',
            "B9": '=AVERAGEIF(A1:A6,">25")', "B10": '=COUNTIFS(A1:A6,">15",A1:A6,"<45")',
            "B11": '=SUMIFS(A1:A6,A1:A6,">15",A1:A6,"<45")',
            "B12": "=STDEV.S(A1:A4)", "B13": "=STDEV.P(A1:A4)",
            "B14": "=VAR.S(A1:A4)", "B15": "=VAR.P(A1:A4)",
            "B16": "=LARGE(A1:A6,2)", "B17": "=SMALL(A1:A6,2)",
            "B18": "=RANK.EQ(30,A1:A6)", "B19": "=PERCENTILE.INC(A1:A4,0.5)",
            "B20": '=COUNTIF(A1:A6,"text")', "B21": '=SUMIF(A1:A6,"<>text")',
            "B22": "=MODE(A1:A4)", "B23": '=MAXIFS(A1:A6,A1:A6,"<45")',
            "B24": '=MINIFS(A1:A6,A1:A6,">15")', "B25": "=COUNTBLANK(A1:A6)",
        }
    },
    "datetime": {
        "Sheet1": {
            "B1": "=DATE(2024,1,15)", "B2": "=YEAR(B1)", "B3": "=MONTH(B1)",
            "B4": "=DAY(B1)", "B5": "=DATE(1900,2,29)", "B6": "=DATE(1900,3,1)",
            "B7": "=DATE(1900,2,28)", "B8": "=WEEKDAY(DATE(2024,1,15))",
            "B9": "=WEEKDAY(DATE(2024,1,15),2)", "B10": "=EDATE(DATE(2024,1,31),1)",
            "B11": "=EOMONTH(DATE(2024,2,10),0)", "B12": '=DATEDIF(DATE(2020,1,1),DATE(2024,1,1),"Y")',
            "B13": '=DATEDIF(DATE(2020,1,15),DATE(2024,3,10),"M")',
            "B14": '=DATEDIF(DATE(2024,1,1),DATE(2024,2,1),"D")',
            "B15": "=TIME(13,30,0)", "B16": "=HOUR(B15)", "B17": "=MINUTE(B15)",
            "B18": "=DATE(2024,13,1)", "B19": "=DATE(2024,1,32)",
            "B20": "=DAYS(DATE(2024,2,1),DATE(2024,1,1))",
            "B21": "=NETWORKDAYS(DATE(2024,1,1),DATE(2024,1,31))",
            "B22": "=WORKDAY(DATE(2024,1,5),1)",
            "B23": '=DATEVALUE("2024-01-15")', "B24": '=TIMEVALUE("13:30:00")',
            "B25": "=WEEKDAY(DATE(1900,1,1))", "B26": "=WEEKDAY(DATE(1900,3,1))",
            "B27": "=DATE(99,1,1)", "B28": '=TEXT(DATE(2024,1,15),"yyyy-mm-dd")',
        }
    },
    "coercion": {
        "Sheet1": {
            "A1": "5", "A2": True, "A3": "abc",
            "B1": "=A1+1", "B2": "=A2+1", "B3": "=A3+1", "B4": "=B99+1",
            "B5": '=SUM(A1:A3)', "B6": '="5"*2', "B7": "=TRUE+TRUE",
            "B8": '=1<"a"', "B9": '="a"<TRUE', "B10": '=1<TRUE',
            "B11": '="ABC"="abc"', "B12": '=1="1"', "B13": "=B99=0",
            "B14": '=B99=""', "B15": "=B99=FALSE", "B16": '="x"&1',
            "B17": "=1&2", "B18": '="50%"*200', "B19": "=-TRUE",
            "B20": '=" 3 "+1', "B21": "=FALSE<TRUE", "B22": '="b">"A"',
            "B23": "=AVERAGE(B99)", "B24": "=SUM(B99)", "B25": '=COUNT("5",5)',
        }
    },
    "errors": {
        "Sheet1": {
            "B1": "=ISERROR(1/0)", "B2": "=ISERR(1/0)", "B3": "=ISNA(NA())",
            "B4": "=ISERR(NA())", "B5": "=ISNUMBER(42)", "B6": '=ISTEXT("x")',
            "B7": "=ISLOGICAL(TRUE)", "B8": "=ISBLANK(B99)", "B9": "=TYPE(42)",
            "B10": '=TYPE("x")', "B11": "=TYPE(TRUE)", "B12": "=TYPE(1/0)",
            "B13": "=N(TRUE)", "B14": '=N("x")', "B15": "=ERROR.TYPE(1/0)",
            "B16": "=ERROR.TYPE(NA())", "B17": "=NOSUCHFN(1)", "B18": "=1/0+1",
            "B19": "=#N/A", "B20": "=ISERROR(#VALUE!)",
        }
    },
    "multisheet": {
        "Prices": {"A1": 100, "A2": 200, "A3": 300},
        "Tax": {"A1": 0.1},
        "Sheet1": {
            "A1": "=SUM(Prices!A1:A3)", "A2": "=A1*Tax!A1", "A3": "=A1+A2",
            "A4": "='Prices'!A2*2", "A5": "=Missing!A1",
        },
    },
    "tables": {
        "Sheet1": {
            "cells": {
                "A1": "Item", "B1": "Qty", "C1": "Price",
                "A2": "apple", "B2": 3, "C2": 10,
                "A3": "pear", "B3": 4, "C3": 20,
                "A4": "fig", "B4": 5, "C4": 30,
            },
            "formulas": {
                "B5": "=SUBTOTAL(109,Sales[Qty])",
                "C5": "=SUBTOTAL(101,Sales[Price])",
                "E1": "=SUM(Sales[Qty])",
                "E2": "=SUM(Sales[[#Data],[Qty]:[Price]])",
                "E3": "=AVERAGE(Sales[Price])",
                "E4": "=SUM(Sales[[#All],[Qty]])",
                "E5": "=COUNTA(Sales[Item])",
                "E6": "=MAX(Sales[Price])",
                "E7": "=SUM(Sales[#Totals])",
                "D3": "=Sales[@Qty]*Sales[@Price]",
                "E8": "=COUNT(Sales[Qty])",
            },
            "table": {
                "name": "Sales",
                "ref": "A1:C5",
                "totalsRow": True,
                "columns": [
                    {"name": "Item"},
                    {"name": "Qty", "totals": "sum"},
                    {"name": "Price", "totals": "average"},
                ],
            },
        },
    },
    "tables": {
        "Sheet1": {
            "A1": "Item", "B1": "Qty", "C1": "Price",
            "A2": "apple", "B2": 3, "C2": 10,
            "A3": "pear", "B3": 4, "C3": 20,
            "A4": "fig", "B4": 5, "C4": 30,
            "B5": "=SUBTOTAL(109,Sales[Qty])",
            "C5": "=SUBTOTAL(101,Sales[Price])",
            "E1": "=SUM(Sales[Qty])",
            "E2": "=SUM(Sales[[#Data],[Qty]:[Price]])",
            "E3": "=AVERAGE(Sales[Price])",
            "E4": "=SUM(Sales[[#All],[Qty]])",
            "E5": "=COUNTA(Sales[Item])",
            "E6": "=MAX(Sales[Price])",
            "E7": "=SUM(Sales[#Totals])",
            "D3": "=Sales[@Qty]*Sales[@Price]",
            "E8": "=COUNT(Sales[Qty])",
            "__table__": {
                "name": "Sales",
                "ref": "A1:C5",
                "totalsRow": True,
                "columns": [
                    {"name": "Item"},
                    {"name": "Qty", "totals": "sum"},
                    {"name": "Price", "totals": "average"},
                ],
            },
        },
    },
    "refs3d": {
        "Jan": {"A1": 10, "A2": 1, "B1": 100},
        "Feb": {"A1": 20, "A2": 2, "B1": 200},
        "Mar": {"A1": 30, "A2": 3, "B1": 300},
        "Sheet1": {
            "A1": "=SUM(Jan:Mar!A1)", "A2": "=SUM(Jan:Mar!A1:A2)",
            "A3": "=AVERAGE(Jan:Mar!A1)", "A4": "=SUM(Mar:Jan!B1)",
            "A5": "=COUNT(Jan:Mar!A1:B2)", "A6": "=SUM(Jan:Mar!A:A)",
            "A7": "=MAX(Jan:Mar!A1:A2)", "A8": "=SUM(Jan:Mar!1:1)",
        },
    },
    "cycles": {
        "Sheet1": {
            "A1": "=A2+1", "A2": "=A1+1", "B1": "=B1", "C1": 5, "C2": "=C1*2",
        }
    },
    "nested": {
        "Sheet1": {
            "A1": 85, "A2": 42, "A3": 67,
            "B1": '=IF(A1>=90,"A",IF(A1>=80,"B",IF(A1>=70,"C","F")))',
            "B2": '=IF(A2>=90,"A",IF(A2>=80,"B",IF(A2>=70,"C","F")))',
            "B3": '=SUM(IF(A1>50,A1,0),IF(A2>50,A2,0),IF(A3>50,A3,0))',
            "B4": "=SUMPRODUCT((A1:A3>50)*A1:A3)",
            "B5": '=TEXTJOIN(",",TRUE,IF(A1>50,"pass","fail"),IF(A2>50,"pass","fail"))',
            "B6": "=ROUND(AVERAGE(A1:A3),1)",
            "B7": '=IFERROR(VLOOKUP(99,A1:A3,1,FALSE),"not found")',
            "B8": "=MAX(A1:A3)-MIN(A1:A3)",
            "B9": '={1,2;3,4}',
            "B10": "=SUM({1,2,3})",
            "B11": "=INDEX({10,20,30},2)",
        }
    },
    # Dynamic arrays. LibreOffice 24.2 evaluates legacy array formulas
    # (written here as ("array", ref, formula)) but does not implement
    # the Excel dynamic-array functions (FILTER/SORT/UNIQUE/...), the
    # spill-range operator, or spill obstruction; those behaviors are
    # covered by spec-derived cases in tests/differential.test.ts.
    "dynamic": {
        "Sheet1": {
            "A1": 3, "A2": 1, "A3": 2, "A4": 1,
            "B1": "x", "B2": "y", "B3": "z", "B4": "w",
            "E1": 10,
            "D1": ("array", "D1:D4", "=A1:A4*10"),
            "F1": ("array", "F1:F4", "=A1:A4+A1:A4"),
            "H1": ("array", "H1:H4", "=A1:A3+A1:A4"),
            "J1": ("array", "J1:J4", "=IF(A1:A4>1,1,0)"),
            "L1": ("array", "L1:L4", "=IFERROR(10/(A1:A4-1),-1)"),
            "D6": ("array", "D6:E7", "=TRANSPOSE(A1:B2)"),
            "G6": ("array", "G6:H7", "={1,2;3,4}"),
            "J6": ("array", "J6:J9", "=INDEX(A1:B4,0,1)"),
            "L6": ("array", "L6:M6", "=INDEX(A1:B4,2,0)"),
            "D9": ("array", "D9:D12", "=ABS(A1:A4-2)"),
            "F9": ("array", "F9:G9", '=A1:B1&"!"'),
            "H9": ("array", "H9:H12", "=A1:A4>1"),
            "D16": ("array", "D16", "=SUM(A1:A4*2)"),
            "L9": ("array", "L9:L12", "=A1:A4+E1"),
            "D14": "=SUM(A1:A4*2)",
            "F14": "=A1:A4*10",
            "H14": "=SUMPRODUCT(A1:A4,A1:A4)",
            "J14": "=INDEX(A1:B4,0,2)",
            "L14": "=SUM(D1:D4)",
        }
    },
    # Volatile reference functions. LibreOffice supports INDIRECT and
    # OFFSET; volatile re-evaluation itself (clock, random) is covered
    # by spec-derived cases in tests/differential.test.ts.
    "volatile": {
        "Data": {"B2": 42},
        "Sheet1": {
            "A1": 10, "A2": 20, "A3": 30, "B1": 1, "B2": 2, "B3": 3,
            "C1": "A2",
            "D1": "=INDIRECT(C1)",
            "D2": '=SUM(INDIRECT("A1:A3"))',
            "D3": '=INDIRECT("Data!B2")',
            "D4": '=INDIRECT("nope")',
            "D5": '=INDIRECT("R2C1",FALSE)',
            "D6": '=INDIRECT("A2",FALSE)',
            "D7": "=OFFSET(A1,1,0)",
            "D8": "=SUM(OFFSET(A1,0,0,3))",
            "D9": "=OFFSET(A1,-1,0)",
            "D10": "=OFFSET(A1,0,0,0)",
            "D11": "=ROWS(OFFSET(A1,0,0,3,2))",
            "D12": '=SUM(OFFSET(INDIRECT("A1"),0,1,3,1))',
            "D13": '=INDIRECT("A"&2)',
            "D14": "=SUM(OFFSET(B3,-2,-1,2,2))",
            "D15": '=INDIRECT("A"&ROW()-14)',
            # INDIRECT to an empty cell materializes 0 (restored case:
            # dropped in 0.4.0 when calcforge returned the empty value).
            "D16": '=INDIRECT("A"&ROW()+100)',
        },
    },
    # Empty-cell reference materialization: a scalar reference to a
    # blank cell stores 0; range reads preserve emptiness.
    "emptyref": {
        "Sheet1": {
            "A1": 5, "A3": 7,
            "B1": "=A2", "B2": "=A2=0", "B3": '=A2=""', "B4": "=A2=FALSE",
            "B5": '=A2&"x"', "B6": "=A2+1", "B7": "=SUM(A1:A3)",
            "B8": "=COUNT(A1:A3)", "B9": "=COUNTBLANK(A1:A3)",
            "B10": "=INDEX(A1:A3,2)", "B11": "=COUNT(B1)",
            "B12": "=ISBLANK(B1)", "B13": "=ISNUMBER(B1)",
            "B14": "=TYPE(A2)", "B15": "=ISBLANK(A2)", "B16": "=ISNUMBER(A2)",
            "B17": "=AVERAGE(A2)", "B18": "=COUNTA(A2)", "B19": "=SUM(A2)",
            "B20": '=IF(TRUE,A2,1)', "B21": '=INDIRECT("A2")',
            "D1": ("array", "D1:D3", "=A1:A3"),
            "D5": "=COUNT(D1:D3)", "D6": "=COUNTBLANK(D1:D3)",
            "E1": '=""', "E2": "=E1", "E3": "=COUNT(E1)", "E4": "=COUNTA(E1)",
        },
    },
    # Modern lookup: XLOOKUP and XMATCH. LibreOffice 24.2 implements
    # neither; cached values are #NAME? and the differential gate
    # classifies every cell against documented Excel semantics.
    "modern": {
        "Data": {
            "A1": 10, "A2": 20, "A3": 30, "A4": 40, "A5": 50,
            "B1": "a", "B2": "b", "B3": "c", "B4": "d", "B5": "e",
            "C1": 100, "C2": 200, "C3": 300, "C4": 400, "C5": 500,
            "D1": 50, "D2": 40, "D3": 30, "D4": 20, "D5": 10,
            "E1": "v", "E2": "w", "E3": "x", "E4": "y", "E5": "z",
            "F1": "apple", "F2": "banana", "F3": "cherry", "F4": "date",
            "G1": 1, "G2": 2, "G3": 3, "G4": 4,
            "H1": 1, "H2": 2, "H3": 2, "H4": 2, "H5": 3,
            "I1": "p", "I2": "q", "I3": "r", "I4": "s", "I5": "t",
            "J1": 1, "J3": 3, "K1": "x", "K2": "y", "K3": "z",
            "A7": 1, "B7": 2, "C7": 3, "D7": 4, "E7": 5,
            "A8": "a", "B8": "b", "C8": "c", "D8": "d", "E8": "e",
        },
        "Sheet1": {
            "A1": "=XLOOKUP(30,Data!A1:A5,Data!B1:B5)",
            "A2": '=XLOOKUP(25,Data!A1:A5,Data!B1:B5,"none",-1)',
            "A3": '=XLOOKUP(25,Data!A1:A5,Data!B1:B5,"none",1)',
            "A4": "=XLOOKUP(99,Data!A1:A5,Data!B1:B5)",
            "A5": '=XLOOKUP("b*",Data!F1:F4,Data!G1:G4,"none",2)',
            "A6": '=XLOOKUP("b*",Data!F1:F4,Data!G1:G4,"none",0)',
            "A7": '=XLOOKUP(2,Data!H1:H5,Data!I1:I5,"none",0,-1)',
            "A8": '=XLOOKUP(2,Data!H1:H5,Data!I1:I5,"none",0,1)',
            "A9": '=XLOOKUP(35,Data!A1:A5,Data!B1:B5,"none",-1,2)',
            "A10": '=XLOOKUP(35,Data!A1:A5,Data!B1:B5,"none",1,2)',
            "A11": '=XLOOKUP(25,Data!D1:D5,Data!E1:E5,"none",-1,-2)',
            "A12": '=XLOOKUP(25,Data!D1:D5,Data!E1:E5,"none",1,-2)',
            "A13": "=XMATCH(30,Data!A1:A5)",
            "A14": "=XMATCH(25,Data!A1:A5,-1)",
            "A15": "=XMATCH(25,Data!A1:A5,1)",
            "A16": "=XMATCH(2,Data!H1:H5,0,-1)",
            "A17": '=XMATCH("c*",Data!F1:F4,2)',
            "A18": ("array", "A18:B18", "=XLOOKUP(30,Data!A1:A5,Data!B1:C5)"),
            "A19": "=XLOOKUP(30,Data!A1:A4,Data!B1:B5)",
            "A20": '=XLOOKUP(30,Data!A1:A5,Data!B1:B5,"none",3)',
            "A21": '=XLOOKUP(0,Data!A1:A5,Data!B1:B5,"none")',
            "A22": "=XLOOKUP(0,Data!J1:J3,Data!K1:K3)",
            "A23": "=XMATCH(99,Data!A1:A5)",
            "A24": ("array", "A24:B24", "=XLOOKUP({20,40},Data!A1:A5,Data!B1:B5)"),
            "A25": ("array", "A25:A26", "=XMATCH({20;40},Data!A1:A5)"),
            "A27": "=XLOOKUP(3,Data!A7:E7,Data!A8:E8)",
            "A28": ("array", "A28:B28", "=XLOOKUP(99,Data!A1:A5,Data!B1:B5,{7,8})"),
            "A30": ("array", "A30:C30", '=TEXTSPLIT("a,b,c",",")'),
            "A31": ("array", "A31:B31", '=TEXTSPLIT("a,,b",",",,TRUE)'),
            "A32": ("array", "A32:B33", '=TEXTSPLIT("a,b;c",",",";")'),
            "A34": '=TEXTBEFORE("a-b-c","-",2)',
            "A35": '=TEXTAFTER("a-b-c","-",-1)',
            "A36": '=TEXTBEFORE("abc","x",,,1)',
            "A37": '=TEXTAFTER("abc","x",,,1)',
            "A38": ("array", "A38:C38", '=TEXTSPLIT("aXbXc","x",,,1)'),
            "A39": '=TEXTBEFORE("a/b-c",{"-","/"},2)',
            "A40": '=TEXTAFTER("a/b-c",{"-","/"},1)',
            "A41": ("array", "A41:C41", '=TEXTSPLIT("abc","")'),
            "A42": ("array", "A42:B43", '=TEXTSPLIT("a,b;c",",",";",,,"pad")'),
            "A44": '=TEXTBEFORE("abc","",1)',
            "A45": '=TEXTAFTER("abc","",-1)',
            "A46": '=TEXTSPLIT("",",")',
            "A47": '=TEXTBEFORE("a-b","-",0)',
            "A48": '=TEXTSPLIT("a,b")',
        },
    },
    # Merged cells, freeze panes, and dimensions: formulas over
    # merged ranges (covered cells read as empty), LibreOffice
    # recalculated.
    "merges": {
        "Data": {
            "A1": "Report", "A2": 10, "B2": 20, "C2": 30,
            "A4": "=SUM(A2:C2)",
            "D1": "=A1", "D2": "=SUM(A1:C2)", "D3": "=B1+5",
            "D4": "=COUNT(A1:C2)", "D5": "=A4*2", "E1": "=ISBLANK(B1)",
            "E2": "=COUNTA(A1:C2)",
            "__layout__": {
                "merges": ["A1:C1", "A4:B4"],
                "freeze": "B2",
                "colWidths": {"A": 20, "B": 12.5},
                "rowHeights": {"1": 24},
            },
        },
        "Sheet1": {
            "A1": "=Data!A1",
            "A2": "=SUM(Data!A1:C2)",
            "A3": "=Data!B1",
        },
    },
    # Criteria family: wildcards, escapes, relational criteria over
    # mixed-type ranges, date criteria, dimension errors, SUMIF
    # sum-range resizing, and array criteria.
    "criteria": {
        "Sheet1": {
            "A1": 5, "A2": "5", "A4": 0, "A5": "apple", "A6": "Apple pie",
            "A7": True, "A8": "TRUE", "A9": "*", "A10": 123,
            "B1": 10, "B2": 20, "B3": 30, "B4": 40, "B5": 50,
            "B6": 60, "B7": 70, "B8": 80, "B9": 90, "B10": 100,
            "C1": "=DATE(2024,1,10)", "C2": "=DATE(2023,5,1)", "C3": "=DATE(2025,3,3)",
            "F1": ">4",
            "D1": "=COUNTIF(A1:A10,5)", "D2": '=COUNTIF(A1:A10,"5")',
            "D3": '=COUNTIF(A1:A10,">=0")', "D4": '=COUNTIF(A1:A10,"<5")',
            "D5": '=SUMIFS(B1:B10,A1:A10,"<5")', "D6": '=COUNTIF(A1:A10,"<>5")',
            "D7": '=COUNTIF(A1:A10,"a*")', "D8": '=COUNTIF(A1:A10,"~*")',
            "D9": '=COUNTIF(A1:A10,"*")', "D10": '=COUNTIF(A1:A10,"?")',
            "D11": '=COUNTIF(A1:A10,"1*")', "D12": '=COUNTIF(A1:A10,"TRUE")',
            "D13": "=COUNTIF(A1:A10,TRUE)", "D14": "=COUNTIF(A1:A10,Z9)",
            "D15": '=COUNTIF(A1:A10,"=")', "D16": '=COUNTIF(A1:A10,"<>")',
            "D17": '=SUMIF(A1:A10,"<5",B1)', "D18": '=SUMIFS(B1:B9,A1:A10,">=0")',
            "D19": '=COUNTIFS(A1:B2,">0",A1:D1,">0")',
            "D20": '=MAXIFS(B1:B10,A1:A10,">999")',
            "D21": '=AVERAGEIFS(B1:B10,A1:A10,">999")',
            "D22": '=MINIFS(B1:B10,A1:A10,"a*")',
            "D23": '=COUNTIF(C1:C3,">2024-01-01")',
            "D24": '=SUMIFS(B1:B3,C1:C3,">=2024-01-01")',
            "D25": '=COUNTIF(A1:A10,"<>"&0)', "D26": '=COUNTIF(A1:A10,">FALSE")',
            "D27": "=COUNTIF(A1:A10,F1)",
            "D28": '=SUMIFS(B1:B10,A1:A10,">=0")',
            "D29": '=COUNTIFS(A1:A10,">0",B1:B10,"<50")',
            "D30": '=AVERAGEIF(A1:A10,"<5",B1)',
            "E1": ("array", "E1:F1", '=COUNTIF(A1:A10,{">0","a*"})'),
            "E3": ("array", "E3:E4", '=SUMIFS(B1:B10,A1:A10,{">0";"a*"})'),
        },
    },
    # Intersection (space) and union (comma in parentheses) reference
    # operators, plus INDEX area selection over a union.
    "refops": {
        "Sheet1": {
            "A1": 1, "A2": 2, "A3": 3, "B1": 4, "B2": 5, "B3": 6,
            "C1": 7, "C2": 8, "C3": 9,
            "D1": "=SUM(A1:B3 B2:B3)",
            "D2": "=SUM(A1:A3 A3:C3)",
            "D3": "=A1:A2 B1:B2",
            "D4": "=SUM((A1:A3,C1:C3))",
            "D5": "=COUNT((A1:A3,C1:C3))",
            "D6": "=SUM((A1:B3 B2:B3,C1))",
            "D7": "=INDEX((A1:A3,C1:C3),2,1,2)",
            "D8": "=SUM(A1:C3 B2:C2)",
            "D9": ("array", "D9:D10", "=A1:B3 B2:B3"),
            "D11": "=SUM((A1:A3,B1:B3) A2:B2)",
            "D12": "=AVERAGE((A1:A3,C1:C3))",
        },
    },
    # LET/LAMBDA family. LibreOffice 24.2 evaluates LAMBDA defined
    # names (including recursion) but does not implement LET, MAP,
    # REDUCE, SCAN, BYROW, BYCOL, MAKEARRAY, ISOMITTED, or immediate
    # LAMBDA invocation; those cells are classified divergences in
    # the differential test with Excel values asserted.
    "lambda": {
        "Sheet1": {
            "__defined_names__": {
                "FACTORIAL": "LAMBDA(n,IF(n<=1,1,n*FACTORIAL(n-1)))",
                "DBL": "LAMBDA(x,x*2)",
                "ADD2": "LAMBDA(a,b,a+b)",
                "ADDB": "LAMBDA(x,x+Sheet1!$A$1)",
            },
            "A1": 3, "A2": 1, "A3": 2, "A4": 4,
            "B1": "=FACTORIAL(0)", "B2": "=FACTORIAL(5)", "B3": "=FACTORIAL(10)",
            "B4": "=DBL(21)", "B5": "=DBL(A1)", "B6": "=ADD2(2,3)",
            "B7": "=SUM(FACTORIAL(3),FACTORIAL(4))", "B8": "=ADDB(10)",
            "B9": "=FACTORIAL(FACTORIAL(3))",
            "C1": "=LET(x,5,x*2)",
            "C2": "=LET(x,A1*2,y,x+1,y*3)",
            "C3": "=LET(x,1/0,5)",
            "C4": "=LAMBDA(x,x+1)(5)",
            "C5": "=LAMBDA(x,[y],IF(ISOMITTED(y),x,x+y))(5)",
            "C6": "=LAMBDA(x,[y],IF(ISOMITTED(y),x,x+y))(5,3)",
            "C7": "=LET(a,10,LAMBDA(x,x+a))(5)",
            "C8": "=LET(f,LAMBDA(x,x*3),f(4))",
            "C9": "=SUM(MAP(A1:A4,LAMBDA(x,x*x)))",
            "C10": "=SUM(MAP(A1:A4,A4:A1,LAMBDA(x,y,x+y)))",
            "C11": "=REDUCE(0,A1:A4,LAMBDA(a,v,a+v))",
            "C12": "=SUM(SCAN(0,A1:A4,LAMBDA(a,v,a+v)))",
            "C13": "=SUM(BYROW(A1:A4,LAMBDA(row,SUM(row))))",
            "C14": "=SUM(BYCOL(A1:A4,LAMBDA(col,MAX(col))))",
            "C15": "=SUM(MAKEARRAY(2,3,LAMBDA(rr,cc,rr*cc)))",
            "C16": "=LAMBDA(x,x+1)",
            "C17": "=SUM(MAP(A1:A4,LAMBDA(x,IF(x=2,1/0,x))))",
            "C18": "=REDUCE(0,A1:A4,LAMBDA(a,v,IF(v=2,1/0,a+v)))",
            "C19": ("array", "C19:C22", "=MAP(A1:A4,LAMBDA(x,IF(x=2,1/0,x*10)))"),
            "C23": ("array", "C23:C26", "=SCAN(0,A1:A4,LAMBDA(a,v,a+v))"),
        },
    },
}


XLFN_FUNCTIONS = [
    "IFS", "SWITCH", "XOR", "IFNA", "XLOOKUP", "STDEV.S", "STDEV.P",
    "VAR.S", "VAR.P", "RANK.EQ", "PERCENTILE.INC", "MAXIFS", "MINIFS",
    "DAYS", "TEXTJOIN", "CONCAT", "XMATCH", "TEXTSPLIT", "TEXTBEFORE", "TEXTAFTER",
    "LET", "LAMBDA", "ISOMITTED", "MAP", "REDUCE", "SCAN", "BYROW", "BYCOL",
    "MAKEARRAY",
]


def xlfn(formula: str) -> str:
    """Prefix post-2007 function names with _xlfn. as XLSX requires."""
    import re

    out = formula
    for fn in sorted(XLFN_FUNCTIONS, key=len, reverse=True):
        out = re.sub(rf"(?<![A-Za-z0-9_.]){re.escape(fn)}\(", f"_xlfn.{fn}(", out)
    return out


def write_raw(name: str, sheets: dict[str, dict[str, object]]) -> Path:
    wb = Workbook()
    first = True
    for sheet_name, cells in sheets.items():
        if first:
            ws = wb.active
            ws.title = sheet_name
            first = False
        else:
            ws = wb.create_sheet(sheet_name)
        for address, value in cells.items():
            if address == "__defined_names__":
                from openpyxl.workbook.defined_name import DefinedName

                for dn_name, dn_text in value.items():
                    wb.defined_names[dn_name] = DefinedName(
                        name=dn_name, attr_text=xlfn(dn_text)
                    )
                continue
            if address == "__layout__":
                for merge in value.get("merges", []):
                    ws.merge_cells(merge)
                if value.get("freeze"):
                    ws.freeze_panes = value["freeze"]
                for col, width in value.get("colWidths", {}).items():
                    ws.column_dimensions[col].width = width
                for row, height in value.get("rowHeights", {}).items():
                    ws.row_dimensions[int(row)].height = height
                continue
            if address == "__table__":
                from openpyxl.worksheet.table import Table, TableColumn, TableStyleInfo

                t = value
                table = Table(displayName=t["name"], ref=t["ref"])
                table.totalsRowCount = 1 if t.get("totalsRow") else 0
                table.tableColumns = [
                    TableColumn(id=i + 1, name=c["name"], totalsRowFunction=c.get("totals"))
                    for i, c in enumerate(t["columns"])
                ]
                table.tableStyleInfo = TableStyleInfo(name="TableStyleMedium9", showRowStripes=True)
                ws.add_table(table)
                continue
            if isinstance(value, tuple) and value[0] == "array":
                _, ref, formula = value
                ws[address] = ArrayFormula(ref, xlfn(formula))
            elif isinstance(value, str) and value.startswith("="):
                ws[address] = xlfn(value)
            else:
                ws[address] = value
    RAW_DIR.mkdir(parents=True, exist_ok=True)
    path = RAW_DIR / f"{name}.xlsx"
    wb.save(path)
    return path


def recalculate(raw_path: Path) -> Path:
    CORPUS_DIR.mkdir(parents=True, exist_ok=True)
    out = CORPUS_DIR / raw_path.name
    if out.exists():
        out.unlink()
    result = subprocess.run(
        [
            "soffice", "--headless", "--norestore",
            "--convert-to", "xlsx:Calc MS Excel 2007 XML",
            "--outdir", str(CORPUS_DIR), str(raw_path),
        ],
        capture_output=True, text=True, timeout=120,
    )
    if result.returncode != 0 or not out.exists():
        print(f"FAILED {raw_path.name}: {result.stdout} {result.stderr}", file=sys.stderr)
        raise SystemExit(1)
    return out


def main() -> None:
    for name, sheets in WORKBOOKS.items():
        raw = write_raw(name, sheets)
        fixture = recalculate(raw)
        print(f"{name}: {fixture} ({fixture.stat().st_size} bytes)")


if __name__ == "__main__":
    main()
