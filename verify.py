#!/usr/bin/env python3
"""Check a case yourself.

    pip install openpyxl
    python verify.py SD-0107          one case
    python verify.py --list           all case codes
    python verify.py --all            every case
    python verify.py SD-0107 --csv d  also write the compared cells to d/SD-0107.csv

For each case the script downloads the article's own source-data file from
PubMed Central, compares its SHA-256 with the recorded one, reads the cells and
prints the pairs that match with their counts. It prints REPRODUCED only if the
fingerprint and every count are the ones stated on the case page.

It shows what the file contains. It cannot show how a repeat arose or which copy
is the original, and it says nothing about any person.
"""
import argparse, csv, hashlib, io, json, os, re, struct, sys, tempfile, urllib.request, zipfile

CASES = json.loads(r'''{
"SD-0107": {
"doi": "10.1038/s43587-023-00560-5",
"files": {
"f1": {
"name": "43587_2023_560_MOESM5_ESM.xlsx",
"url": "https://pmc-oa-opendata.s3.amazonaws.com/PMC10950785.1/43587_2023_560_MOESM5_ESM.xlsx",
"sha256": "a02b836ec58bf700c1ec82fdebfd10522d004678cf205cb9e556ed88c1226814"
},
"f2": {
"name": "43587_2023_560_MOESM10_ESM.xlsx",
"url": "https://pmc-oa-opendata.s3.amazonaws.com/PMC10950785.1/43587_2023_560_MOESM10_ESM.xlsx",
"sha256": "480948547cd20c0d77d7240cc4f1ce61b09e8dfa4896cec72a0030d062ad46f5"
}
},
"checks": [
{
"label": "Untransduced T cells, 6 mice at 5 times",
"rel": "eq",
"a": [
"f1",
"Figure 5",
"H20:M24"
],
"b": [
"f2",
"EDFig.6",
"K5:P9"
],
"expect": [
29,
30
]
},
{
"label": "h.19-m.28z, 6 mice at 5 times",
"rel": "eq",
"a": [
"f1",
"Figure 5",
"U20:Z24"
],
"b": [
"f2",
"EDFig.6",
"X5:AC9"
],
"expect": [
28,
30
]
},
{
"label": "m.uPAR-m.28z, 5 mice at 5 times",
"rel": "eq",
"a": [
"f1",
"Figure 5",
"AH20:AH24,AJ20:AJ24,AK20:AK24,AL20:AL24,AM20:AM24"
],
"b": [
"f2",
"EDFig.6",
"AL5:AL9,AN5:AN9,AO5:AO9,AP5:AP9,AQ5:AQ9"
],
"expect": [
24,
25
]
},
{
"label": "One more pair, old minus young: 0, -100, -100, -200, -100",
"rel": "diff",
"a": [
"f1",
"Figure 5",
"AI20:AI24"
],
"b": [
"f2",
"EDFig.6",
"AM5:AM9"
],
"d": [
0,
-100,
-100,
-200,
-100
],
"tol": 1e-06,
"expect": [
5,
5
]
},
{
"label": "Time 0 only, all 18 mice",
"rel": "eq",
"a": [
"f1",
"Figure 5",
"H20:M20,U20:Z20,AH20:AM20"
],
"b": [
"f2",
"EDFig.6",
"K5:P5,X5:AC5,AL5:AQ5"
],
"expect": [
14,
18
]
},
{
"label": "Fasting glucose (Fig. 5a) against time 0 (Fig. 5b)",
"rel": "eq",
"a": [
"f1",
"Figure 5",
"C4:C14,D4:D15,E4:E15"
],
"b": [
"f1",
"Figure 5",
"C20:M20,O20:Z20,AB20:AM20"
],
"expect": [
35,
35
]
}
]
},
"SD-0105": {
"doi": "10.1038/s42255-023-00912-w",
"files": {
"f1": {
"name": "42255_2023_912_MOESM8_ESM.xlsx",
"url": "https://pmc-oa-opendata.s3.amazonaws.com/PMC10663165.1/42255_2023_912_MOESM8_ESM.xlsx",
"sha256": "ba75bb39ed5ff10bfc594334e3d7887856f9e47c6971f2a8e5175ac61c07809d"
},
"f2": {
"name": "42255_2023_912_MOESM23_ESM.xlsx",
"url": "https://pmc-oa-opendata.s3.amazonaws.com/PMC10663165.1/42255_2023_912_MOESM23_ESM.xlsx",
"sha256": "e817e10154188ad033aa0b04b404e88858f36df41ef7a1158685a07edf1f810b"
}
},
"checks": [
{
"label": "Identical readings",
"rel": "eq",
"a": [
"f2",
"Statistical source data",
"G102:G111"
],
"b": [
"f1",
"Statistical source data",
"D109:D118"
],
"expect": [
5,
10
]
},
{
"label": "Readings lower by exactly 1",
"rel": "diff",
"a": [
"f2",
"Statistical source data",
"G102:G111"
],
"b": [
"f1",
"Statistical source data",
"D109:D118"
],
"d": 1,
"tol": 1e-06,
"expect": [
3,
10
]
}
]
},
"SD-0122": {
"doi": "10.7554/elife.50333",
"files": {
"f1": {
"name": "elife-50333-fig3-data1.xlsx",
"url": "https://pmc-oa-opendata.s3.amazonaws.com/PMC6905854.1/elife-50333-fig3-data1.xlsx",
"sha256": "636aa37dd4ec83901cbe824d67caa098a22b8ec8eb2dc527e92378ff63b2f957"
},
"f2": {
"name": "elife-50333-fig2-data1.xlsx",
"url": "https://pmc-oa-opendata.s3.amazonaws.com/PMC6905854.1/elife-50333-fig2-data1.xlsx",
"sha256": "2a293f8b5758715e9e05302ddeb6ca188da9c9e4ff34e87da2dc2d1803993b30"
}
},
"checks": [
{
"label": "WT/WT, 6 weeks against 5 weeks",
"rel": "eq",
"a": [
"f1",
"Sheet1",
"S5:S11"
],
"b": [
"f2",
"Sheet1",
"L14:L20"
],
"expect": [
7,
7
]
},
{
"label": "M146V/WT, 6 weeks minus 5 weeks: 0, 0, 0, 30, 10, 0, 0, 0, 0",
"rel": "diff",
"a": [
"f1",
"Sheet1",
"T5:T13"
],
"b": [
"f2",
"Sheet1",
"M14:M22"
],
"d": [
0,
0,
0,
30,
10,
0,
0,
0,
0
],
"expect": [
9,
9
]
},
{
"label": "APPswe/WT, 6 weeks minus 5 weeks: 30, -1, 50, 0, 0, -10, -10",
"rel": "diff",
"a": [
"f1",
"Sheet1",
"U5:U11"
],
"b": [
"f2",
"Sheet1",
"N14:N20"
],
"d": [
30,
-1,
50,
0,
0,
-10,
-10
],
"expect": [
7,
7
]
},
{
"label": "APPswe/WT, 4 weeks minus 5 weeks: 0, -10, -10, 0, -20, -10, 0, -10, 0",
"rel": "diff",
"a": [
"f1",
"Sheet1",
"M5:M13"
],
"b": [
"f2",
"Sheet1",
"N5:N13"
],
"d": [
0,
-10,
-10,
0,
-20,
-10,
0,
-10,
0
],
"expect": [
9,
9
]
},
{
"label": "Potassium, WT/WT, 6 weeks against 5 weeks",
"rel": "eq",
"a": [
"f1",
"Sheet1",
"P5:P11"
],
"b": [
"f2",
"Sheet1",
"I13:I19"
],
"expect": [
5,
7
]
},
{
"label": "The same, to within 0.05",
"rel": "eq",
"a": [
"f1",
"Sheet1",
"P5:P11"
],
"b": [
"f2",
"Sheet1",
"I13:I19"
],
"tol": 0.05,
"expect": [
7,
7
]
},
{
"label": "Potassium, M146V/WT, 6 weeks against 5 weeks",
"rel": "eq",
"a": [
"f1",
"Sheet1",
"Q5:Q13"
],
"b": [
"f2",
"Sheet1",
"J13:J21"
],
"expect": [
7,
9
]
},
{
"label": "The same, 6 weeks minus 5 weeks: 20 for the sixth cell, otherwise 0 to within 0.01",
"rel": "diff",
"a": [
"f1",
"Sheet1",
"Q5:Q13"
],
"b": [
"f2",
"Sheet1",
"J13:J21"
],
"d": [
0,
0,
0,
0,
0,
20,
0,
0,
0
],
"tol": 0.01,
"expect": [
9,
9
]
}
]
},
"SD-0268": {
"doi": "10.1038/s41467-022-29905-1",
"files": {
"f1": {
"name": "41467_2022_29905_MOESM4_ESM.xlsx",
"url": "https://pmc-oa-opendata.s3.amazonaws.com/PMC9033817.1/41467_2022_29905_MOESM4_ESM.xlsx",
"sha256": "56d02b7a93de20c5a3c5dbc94aad0251f76f6e2f9a5491ae8dffe622b5fba75d"
}
},
"checks": [
{
"label": "RSL3, H1299 against H23",
"rel": "eq",
"a": [
"f1",
"Fig.1",
"B35:S35"
],
"b": [
"f1",
"Fig.S1",
"B43:S43"
],
"expect": [
18,
18
]
},
{
"label": "H23, erastin divided by RSL3 = 1.34",
"rel": "ratio",
"a": [
"f1",
"Fig.S1",
"E31:M31"
],
"b": [
"f1",
"Fig.S1",
"E35:M35"
],
"k": 1.34,
"rtol": 1e-08,
"expect": [
9,
9
]
},
{
"label": "H23, FIN56 minus erastin: 31.36, 34.16, 32.1",
"rel": "diff",
"a": [
"f1",
"Fig.S1",
"E39:M39"
],
"b": [
"f1",
"Fig.S1",
"E31:M31"
],
"d": [
31.36,
34.16,
32.1,
31.36,
34.16,
32.1,
31.36,
34.16,
32.1
],
"tol": 1e-06,
"expect": [
9,
9
]
},
{
"label": "H23 control cells, FIN56 minus erastin: 13.54",
"rel": "diff",
"a": [
"f1",
"Fig.S1",
"B39:D39"
],
"b": [
"f1",
"Fig.S1",
"B31:D31"
],
"d": 13.54,
"tol": 1e-06,
"expect": [
3,
3
]
},
{
"label": "H1299, ML162 divided by RSL3 = 1.3586",
"rel": "ratio",
"a": [
"f1",
"Fig.1",
"E39:J39"
],
"b": [
"f1",
"Fig.1",
"E35:J35"
],
"k": 1.3586,
"rtol": 0.0001,
"expect": [
6,
6
]
},
{
"label": "Lipid peroxidation (Fig. 1m and 1l), ML162 divided by RSL3 = 1.192, to rounding",
"rel": "ratio",
"a": [
"f1",
"Fig.1",
"H47:M47"
],
"b": [
"f1",
"Fig.1",
"H43:M43"
],
"k": 1.192,
"rtol": 0.005,
"expect": [
6,
6
]
},
{
"label": "Untreated readings, H23 within 2.1% of H1299",
"rel": "ratio",
"a": [
"f1",
"Fig.S1",
"B42:S42"
],
"b": [
"f1",
"Fig.1",
"B34:S34"
],
"k": 1,
"rtol": 0.021,
"expect": [
18,
18
]
}
]
},
"SD-0270": {
"doi": "10.1038/s41556-018-0126-z",
"files": {
"f1": {
"name": "NIHMS969375-supplement-Sup_Table_4.xlsx",
"url": "https://pmc-oa-opendata.s3.amazonaws.com/PMC6113057.1/NIHMS969375-supplement-Sup_Table_4.xlsx",
"sha256": "10dba584948ab6413998f5ecfe2fd248f0bb8da44d3ea24343d5d6afed0b60f0"
}
},
"checks": [
{
"label": "Control cells, block D132:D141 against the first block (constant 1.0417)",
"rel": "ratio",
"a": [
"f1",
"Sheet4",
"D132:D141"
],
"b": [
"f1",
"Sheet4",
"D120:D129"
],
"k": 1.0417,
"rtol": 0.0002,
"expect": [
10,
10
]
},
{
"label": "Control cells, block L120:L129 against the first block (constant 1.0417)",
"rel": "ratio",
"a": [
"f1",
"Sheet4",
"L120:L129"
],
"b": [
"f1",
"Sheet4",
"D120:D129"
],
"k": 1.0417,
"rtol": 0.0002,
"expect": [
10,
10
]
},
{
"label": "Control cells, block L132:L141 against the first block (constant 1.0851)",
"rel": "ratio",
"a": [
"f1",
"Sheet4",
"L132:L141"
],
"b": [
"f1",
"Sheet4",
"D120:D129"
],
"k": 1.0851,
"rtol": 0.0002,
"expect": [
10,
10
]
},
{
"label": "Control cells, block T120:T129 against the first block (constant 0.8681)",
"rel": "ratio",
"a": [
"f1",
"Sheet4",
"T120:T129"
],
"b": [
"f1",
"Sheet4",
"D120:D129"
],
"k": 0.8681,
"rtol": 0.0002,
"expect": [
10,
10
]
},
{
"label": "Control cells, block T132:T141 against the first block (constant 1.0335)",
"rel": "ratio",
"a": [
"f1",
"Sheet4",
"T132:T141"
],
"b": [
"f1",
"Sheet4",
"D120:D129"
],
"k": 1.0335,
"rtol": 0.0002,
"expect": [
10,
10
]
},
{
"label": "Control tumour 2 against tumour 1 (constant 0.8333)",
"rel": "ratio",
"a": [
"f1",
"Sheet4",
"G177:G184"
],
"b": [
"f1",
"Sheet4",
"D177:D184"
],
"k": 0.83333333,
"rtol": 0.0001,
"expect": [
8,
8
]
},
{
"label": "Control tumour 3 against tumour 1 (constant 1.0204)",
"rel": "ratio",
"a": [
"f1",
"Sheet4",
"J177:J184"
],
"b": [
"f1",
"Sheet4",
"D177:D184"
],
"k": 1.0204082,
"rtol": 0.0001,
"expect": [
8,
8
]
},
{
"label": "Control tumour 4 against tumour 1 (constant 0.8772)",
"rel": "ratio",
"a": [
"f1",
"Sheet4",
"M177:M184"
],
"b": [
"f1",
"Sheet4",
"D177:D184"
],
"k": 0.87719298,
"rtol": 0.0001,
"expect": [
8,
8
]
},
{
"label": "Control tumour 5 against tumour 1 (constant 0.8503)",
"rel": "ratio",
"a": [
"f1",
"Sheet4",
"P177:P184"
],
"b": [
"f1",
"Sheet4",
"D177:D184"
],
"k": 0.85034014,
"rtol": 0.0001,
"expect": [
7,
8
]
},
{
"label": "Control tumour 6 against tumour 1 (constant 0.9448)",
"rel": "ratio",
"a": [
"f1",
"Sheet4",
"S177:S184"
],
"b": [
"f1",
"Sheet4",
"D177:D184"
],
"k": 0.94482237,
"rtol": 0.0001,
"expect": [
7,
8
]
},
{
"label": "Control tumour 7 against tumour 1 (constant 0.7692)",
"rel": "ratio",
"a": [
"f1",
"Sheet4",
"D202:D209"
],
"b": [
"f1",
"Sheet4",
"D177:D184"
],
"k": 0.76923077,
"rtol": 0.0001,
"expect": [
8,
8
]
},
{
"label": "Control tumour 8 against tumour 1 (constant 0.6410)",
"rel": "ratio",
"a": [
"f1",
"Sheet4",
"G202:G209"
],
"b": [
"f1",
"Sheet4",
"D177:D184"
],
"k": 0.64102564,
"rtol": 0.0001,
"expect": [
8,
8
]
},
{
"label": "Control tumour 9 against tumour 1 (constant 0.7849)",
"rel": "ratio",
"a": [
"f1",
"Sheet4",
"J202:J209"
],
"b": [
"f1",
"Sheet4",
"D177:D184"
],
"k": 0.78492936,
"rtol": 0.0001,
"expect": [
8,
8
]
},
{
"label": "Control tumour 10 against tumour 1 (constant 0.6748)",
"rel": "ratio",
"a": [
"f1",
"Sheet4",
"M202:M209"
],
"b": [
"f1",
"Sheet4",
"D177:D184"
],
"k": 0.67476383,
"rtol": 0.0001,
"expect": [
7,
8
]
},
{
"label": "Control tumour 11 against tumour 1 (constant 0.6541)",
"rel": "ratio",
"a": [
"f1",
"Sheet4",
"P202:P209"
],
"b": [
"f1",
"Sheet4",
"D177:D184"
],
"k": 0.6541078,
"rtol": 0.0001,
"expect": [
7,
8
]
},
{
"label": "Control tumour 12 against tumour 1 (constant 0.7268)",
"rel": "ratio",
"a": [
"f1",
"Sheet4",
"S202:S209"
],
"b": [
"f1",
"Sheet4",
"D177:D184"
],
"k": 0.72678644,
"rtol": 0.0001,
"expect": [
6,
8
]
},
{
"label": "Oxygen, GSC326, block M149:M158 against the first block (constant 1.1111)",
"rel": "ratio",
"a": [
"f1",
"Sheet4",
"M149:M158"
],
"b": [
"f1",
"Sheet4",
"D149:D158"
],
"k": 1.1111,
"rtol": 0.0003,
"expect": [
10,
10
]
},
{
"label": "Oxygen, GSC326, block V149:V158 against the first block (constant 1.3072)",
"rel": "ratio",
"a": [
"f1",
"Sheet4",
"V149:V158"
],
"b": [
"f1",
"Sheet4",
"D149:D158"
],
"k": 1.3072,
"rtol": 0.0003,
"expect": [
9,
10
]
},
{
"label": "Oxygen, GSC AC17, block M161:M170 against the first block (constant 1.1111)",
"rel": "ratio",
"a": [
"f1",
"Sheet4",
"M161:M170"
],
"b": [
"f1",
"Sheet4",
"D161:D170"
],
"k": 1.1111,
"rtol": 0.0003,
"expect": [
10,
10
]
},
{
"label": "Oxygen, GSC AC17, block V161:V170 against the first block (constant 1.2077)",
"rel": "ratio",
"a": [
"f1",
"Sheet4",
"V161:V170"
],
"b": [
"f1",
"Sheet4",
"D161:D170"
],
"k": 1.2077,
"rtol": 0.0003,
"expect": [
9,
10
]
},
{
"label": "Oxygen, control tumour 2 against tumour 1 (constant 0.8333)",
"rel": "ratio",
"a": [
"f1",
"Sheet4",
"G190:G197"
],
"b": [
"f1",
"Sheet4",
"D190:D197"
],
"k": 0.8333333,
"rtol": 0.0001,
"expect": [
8,
8
]
},
{
"label": "Oxygen, control tumour 3 against tumour 1 (constant 1.0638)",
"rel": "ratio",
"a": [
"f1",
"Sheet4",
"J190:J197"
],
"b": [
"f1",
"Sheet4",
"D190:D197"
],
"k": 1.0638298,
"rtol": 0.0001,
"expect": [
8,
8
]
},
{
"label": "Oxygen, control tumour 4 against tumour 1 (constant 1.0132)",
"rel": "ratio",
"a": [
"f1",
"Sheet4",
"M190:M197"
],
"b": [
"f1",
"Sheet4",
"D190:D197"
],
"k": 1.0131712,
"rtol": 0.0001,
"expect": [
8,
8
]
},
{
"label": "Oxygen, control tumour 5 against tumour 1 (constant 1.0894)",
"rel": "ratio",
"a": [
"f1",
"Sheet4",
"P190:P197"
],
"b": [
"f1",
"Sheet4",
"D190:D197"
],
"k": 1.0894314,
"rtol": 0.0001,
"expect": [
7,
8
]
},
{
"label": "Oxygen, control tumour 6 against tumour 1 (constant 1.2241)",
"rel": "ratio",
"a": [
"f1",
"Sheet4",
"S190:S197"
],
"b": [
"f1",
"Sheet4",
"D190:D197"
],
"k": 1.2240803,
"rtol": 0.0001,
"expect": [
7,
8
]
},
{
"label": "Oxygen, control tumour 7 against tumour 1 (constant 0.8130)",
"rel": "ratio",
"a": [
"f1",
"Sheet4",
"D215:D222"
],
"b": [
"f1",
"Sheet4",
"D190:D197"
],
"k": 0.8130081,
"rtol": 0.0001,
"expect": [
8,
8
]
},
{
"label": "Oxygen, control tumour 8 against tumour 1 (constant 0.6775)",
"rel": "ratio",
"a": [
"f1",
"Sheet4",
"G215:G222"
],
"b": [
"f1",
"Sheet4",
"D190:D197"
],
"k": 0.6775068,
"rtol": 0.0001,
"expect": [
8,
8
]
},
{
"label": "Oxygen, control tumour 9 against tumour 1 (constant 0.8649)",
"rel": "ratio",
"a": [
"f1",
"Sheet4",
"J215:J222"
],
"b": [
"f1",
"Sheet4",
"D190:D197"
],
"k": 0.8649023,
"rtol": 0.0001,
"expect": [
7,
8
]
},
{
"label": "Oxygen, control tumour 10 against tumour 1 (constant 0.8237)",
"rel": "ratio",
"a": [
"f1",
"Sheet4",
"M215:M222"
],
"b": [
"f1",
"Sheet4",
"D190:D197"
],
"k": 0.8237164,
"rtol": 0.0001,
"expect": [
7,
8
]
},
{
"label": "Oxygen, control tumour 11 against tumour 1 (constant 0.8857)",
"rel": "ratio",
"a": [
"f1",
"Sheet4",
"P215:P222"
],
"b": [
"f1",
"Sheet4",
"D190:D197"
],
"k": 0.8857166,
"rtol": 0.0001,
"expect": [
7,
8
]
},
{
"label": "Oxygen, control tumour 12 against tumour 1 (constant 0.9952)",
"rel": "ratio",
"a": [
"f1",
"Sheet4",
"S215:S222"
],
"b": [
"f1",
"Sheet4",
"D190:D197"
],
"k": 0.9951872,
"rtol": 0.0001,
"expect": [
7,
8
]
}
]
},
"SD-0102": {
"doi": "10.1038/s41467-021-22885-8",
"files": {
"f1": {
"name": "41467_2021_22885_MOESM3_ESM.xlsx",
"url": "https://pmc-oa-opendata.s3.amazonaws.com/PMC8113440.1/41467_2021_22885_MOESM3_ESM.xlsx",
"sha256": "ad0f6154796512b77f987fdb832c103d2d580616d21401d44695737aff484711"
}
},
"checks": [
{
"label": "CT2A divided by GL261 = 1.02386",
"rel": "ratio",
"a": [
"f1",
"FigS17",
"M15:R20"
],
"b": [
"f1",
"FigS17",
"C15:H20"
],
"k": 1.02386,
"rtol": 2e-05,
"expect": [
35,
35
]
},
{
"label": "MGG4 divided by GL261 = 1.01660",
"rel": "ratio",
"a": [
"f1",
"FigS18",
"C15:H20"
],
"b": [
"f1",
"FigS17",
"C15:H20"
],
"k": 1.0166,
"rtol": 2e-05,
"expect": [
35,
36
]
},
{
"label": "MGG8 divided by MGG4 = 1.02041",
"rel": "ratio",
"a": [
"f1",
"FigS18",
"N15:S20"
],
"b": [
"f1",
"FigS18",
"C15:H20"
],
"k": 1.02041,
"rtol": 2e-05,
"expect": [
35,
35
]
},
{
"label": "GL261, anti-TNF-alpha added, divided by without = 1.01025",
"rel": "ratio",
"a": [
"f1",
"FigS17",
"C27:H32"
],
"b": [
"f1",
"FigS17",
"C15:H20"
],
"k": 1.01025,
"rtol": 3e-05,
"expect": [
34,
36
]
},
{
"label": "CT2A, anti-TNF-alpha added, divided by without = 1.05157",
"rel": "ratio",
"a": [
"f1",
"FigS17",
"M27:R32"
],
"b": [
"f1",
"FigS17",
"M15:R20"
],
"k": 1.05157,
"rtol": 3e-05,
"expect": [
34,
35
]
},
{
"label": "MGG4, anti-TNF-alpha added, divided by without = 0.9997",
"rel": "ratio",
"a": [
"f1",
"FigS18",
"C37:H42"
],
"b": [
"f1",
"FigS18",
"C15:H20"
],
"k": 0.9997,
"rtol": 3e-05,
"expect": [
34,
36
]
},
{
"label": "MGG8, anti-TNF-alpha added, divided by without = 0.9700",
"rel": "ratio",
"a": [
"f1",
"FigS18",
"N37:S42"
],
"b": [
"f1",
"FigS18",
"N15:S20"
],
"k": 0.97,
"rtol": 3e-05,
"expect": [
34,
35
]
},
{
"label": "IgG, MGG4 divided by GL261 = 1.03125",
"rel": "ratio",
"a": [
"f1",
"FigS18",
"C5:H10"
],
"b": [
"f1",
"FigS17",
"C3:H8"
],
"k": 1.03125,
"rtol": 3e-05,
"expect": [
36,
36
]
},
{
"label": "IgG, MGG8 divided by GL261 = 1.04167",
"rel": "ratio",
"a": [
"f1",
"FigS18",
"N5:S10"
],
"b": [
"f1",
"FigS17",
"C3:H8"
],
"k": 1.04167,
"rtol": 3e-05,
"expect": [
36,
36
]
},
{
"label": "IgG, MGG8 divided by MGG4 = 1.0101",
"rel": "ratio",
"a": [
"f1",
"FigS18",
"N5:S10"
],
"b": [
"f1",
"FigS18",
"C5:H10"
],
"k": 1.0101,
"rtol": 3e-05,
"expect": [
36,
36
]
}
]
},
"SD-0104": {
"doi": "10.1038/s41467-019-13911-x",
"files": {
"f1": {
"name": "41467_2019_13911_MOESM4_ESM.xlsx",
"url": "https://pmc-oa-opendata.s3.amazonaws.com/PMC6940394.1/41467_2019_13911_MOESM4_ESM.xlsx",
"sha256": "c2635e35451bec3d40233517a2820d966a29b88c07b22417e64e8d75ca4d636f"
}
},
"checks": [
{
"label": "Crypts, 3.5 months + rapamycin against 12 months",
"rel": "eq",
"a": [
"f1",
"Fig 1",
"C76:G76"
],
"b": [
"f1",
"Supplement Fig 1",
"C20:G20"
],
"expect": [
5,
5
]
},
{
"label": "Crypts, 17.5 months minus 7 months: -10, -30, -30, -20",
"rel": "diff",
"a": [
"f1",
"Fig 6",
"D42:G42"
],
"b": [
"f1",
"Supplement Fig 3",
"D26:G26"
],
"d": [
-10,
-30,
-30,
-20
],
"expect": [
4,
4
]
},
{
"label": "Villi, 17.5 months against 16 months, to four decimals",
"rel": "eq",
"a": [
"f1",
"Fig 1",
"C4:E4"
],
"b": [
"f1",
"Supplement Fig 1",
"E7:G7"
],
"tol": 5e-05,
"expect": [
3,
3
]
},
{
"label": "Villi, 3.5 months against 2 months",
"rel": "eq",
"a": [
"f1",
"Fig 1",
"C3:E3"
],
"b": [
"f1",
"Supplement Fig 1",
"C4:E4"
],
"expect": [
3,
3
]
},
{
"label": "Crypts, 5 months Tsc1f/f minus 17.5 months + rapamycin: 30, 10, (no), 10, 30",
"rel": "diff",
"a": [
"f1",
"Supplement Fig 3",
"C24:G24"
],
"b": [
"f1",
"Fig 1",
"C77:G77"
],
"d": [
30,
10,
0,
10,
30
],
"tol": 0.0001,
"expect": [
4,
5
]
}
]
},
"SD-0123": {
"doi": "10.1038/s41467-022-32505-8",
"files": {
"f1": {
"name": "41467_2022_32505_MOESM4_ESM.xlsx",
"url": "https://pmc-oa-opendata.s3.amazonaws.com/PMC9381535.1/41467_2022_32505_MOESM4_ESM.xlsx",
"sha256": "8db0e9691dcd4cbce66e18fb64a93236a8b794d89cec09032099cfbf8a8cee35"
}
},
"checks": [
{
"label": "Phase 1: difference 59.15",
"rel": "diff",
"a": [
"f1",
"figure4",
"J21:M23"
],
"b": [
"f1",
"figure5",
"F254:I256"
],
"d": 59.15,
"tol": 0.0051,
"expect": [
12,
12
]
},
{
"label": "Phase 2: difference 44.00",
"rel": "diff",
"a": [
"f1",
"figure4",
"J24:M26"
],
"b": [
"f1",
"figure5",
"F257:I259"
],
"d": 44.0,
"tol": 0.0051,
"expect": [
12,
12
]
},
{
"label": "Phase 3: difference 88.79",
"rel": "diff",
"a": [
"f1",
"figure4",
"J27:M29"
],
"b": [
"f1",
"figure5",
"F260:I262"
],
"d": 88.79,
"tol": 0.0051,
"expect": [
12,
12
]
},
{
"label": "Phase 4: difference 30.15",
"rel": "diff",
"a": [
"f1",
"figure4",
"J30:M32"
],
"b": [
"f1",
"figure5",
"F263:I265"
],
"d": 30.15,
"tol": 0.0051,
"expect": [
12,
12
]
},
{
"label": "Last 12 readings of the DSS arm, Fig. 5l against Fig. 5b",
"rel": "eq",
"a": [
"f1",
"figure5",
"B263:E265"
],
"b": [
"f1",
"figure5",
"B67:E69"
],
"expect": [
12,
12
]
},
{
"label": "Fig. 4b, mannose alone (without DSS) minus untreated, phase 2: 20.58",
"rel": "diff",
"a": [
"f1",
"figure4",
"F24:I26"
],
"b": [
"f1",
"figure4",
"B24:E26"
],
"d": 20.58,
"tol": 0.0001,
"expect": [
8,
12
]
},
{
"label": "Fig. 4b, mannose alone (without DSS) minus untreated, phase 3: 58.79",
"rel": "diff",
"a": [
"f1",
"figure4",
"F27:I29"
],
"b": [
"f1",
"figure4",
"B27:E29"
],
"d": 58.79,
"tol": 0.0001,
"expect": [
4,
12
]
},
{
"label": "Fig. 4b, mannose alone (without DSS) minus untreated, phase 4: 3.34",
"rel": "diff",
"a": [
"f1",
"figure4",
"F30:I32"
],
"b": [
"f1",
"figure4",
"B30:E32"
],
"d": 3.34,
"tol": 0.0001,
"expect": [
12,
12
]
}
]
},
"SD-0062": {
"doi": "10.1038/s41467-019-11813-6",
"files": {
"f1": {
"name": "41467_2019_11813_MOESM4_ESM.xlsx",
"url": "https://pmc-oa-opendata.s3.amazonaws.com/PMC6715724.1/41467_2019_11813_MOESM4_ESM.xlsx",
"sha256": "c6435ad98dc68a55d954573eee6e725d548a06904b18efcd958375983087fdd4"
}
},
"checks": [
{
"label": "Fig. 1i, two control recordings",
"rel": "eq",
"a": [
"f1",
"Figure 1_I",
"E3:E170"
],
"b": [
"f1",
"Figure 1_I",
"I3:I170"
],
"expect": [
161,
168
]
},
{
"label": "Fig. 1i, APPswe against APPswe + Ad-NCLX",
"rel": "eq",
"a": [
"f1",
"Figure 1_I",
"AG3:AG170"
],
"b": [
"f1",
"Figure 1_I",
"AO3:AO170"
],
"expect": [
149,
168
]
},
{
"label": "Fig. 1f, two control recordings",
"rel": "eq",
"a": [
"f1",
"Figure 1_F",
"E3:E174"
],
"b": [
"f1",
"Figure 1_F",
"G3:G174"
],
"expect": [
158,
172
]
}
]
},
"SD-0004": {
"doi": "10.1038/s41586-024-07620-9",
"files": {
"f1": {
"name": "41586_2024_7620_MOESM19_ESM.xls",
"url": "https://pmc-oa-opendata.s3.amazonaws.com/PMC11254748.1/41586_2024_7620_MOESM19_ESM.xls",
"sha256": "7950b0216d5e600fee2e420e84c7c3773450b3e85d648a624e0c0648bcba4aa8"
},
"f2": {
"name": "41586_2024_7620_MOESM11_ESM.xls",
"url": "https://pmc-oa-opendata.s3.amazonaws.com/PMC11254748.1/41586_2024_7620_MOESM11_ESM.xls",
"sha256": "fb483b51e13a66e0f90c92594333c054502796f21424b3eb32d47a415a64f677"
}
},
"checks": [
{
"label": "K388R cells without irradiation, si-NC against si-LDHA",
"rel": "eq",
"a": [
"f1",
"Extended Data Fig. 9d",
"D6:D65"
],
"b": [
"f1",
"Extended Data Fig. 9d",
"E6:E65"
],
"expect": [
55,
60
]
},
{
"label": "Parental cells without irradiation, the same two siRNAs",
"rel": "eq",
"a": [
"f1",
"Extended Data Fig. 9d",
"B6:B65"
],
"b": [
"f1",
"Extended Data Fig. 9d",
"C6:C65"
],
"expect": [
50,
60
]
},
{
"label": "Column E against the K388R column of Fig. 3b",
"rel": "eq",
"a": [
"f1",
"Extended Data Fig. 9d",
"E6:E65"
],
"b": [
"f2",
"Figure 3b",
"D6:D65"
],
"expect": [
60,
60
]
},
{
"label": "Steps over six rows, column F against column G",
"rel": "steps",
"a": [
"f1",
"Extended Data Fig. 9d",
"F6:F59"
],
"b": [
"f1",
"Extended Data Fig. 9d",
"G6:G59"
],
"lag": 6,
"expect": [
48,
48
]
},
{
"label": "Steps over six rows, column F against column H",
"rel": "steps",
"a": [
"f1",
"Extended Data Fig. 9d",
"F6:F59"
],
"b": [
"f1",
"Extended Data Fig. 9d",
"H6:H59"
],
"lag": 6,
"expect": [
48,
48
]
},
{
"label": "Steps over six rows, column F against column I",
"rel": "steps",
"a": [
"f1",
"Extended Data Fig. 9d",
"F6:F59"
],
"b": [
"f1",
"Extended Data Fig. 9d",
"I6:I59"
],
"lag": 6,
"expect": [
48,
48
]
},
{
"label": "Steps over six rows, column F against column L",
"rel": "steps",
"a": [
"f1",
"Extended Data Fig. 9d",
"F6:F59"
],
"b": [
"f1",
"Extended Data Fig. 9d",
"L6:L59"
],
"lag": 6,
"expect": [
48,
48
]
},
{
"label": "Steps over six rows, column F against column M",
"rel": "steps",
"a": [
"f1",
"Extended Data Fig. 9d",
"F6:F59"
],
"b": [
"f1",
"Extended Data Fig. 9d",
"M6:M59"
],
"lag": 6,
"expect": [
48,
48
]
},
{
"label": "Tumour volumes, cisplatin against stiripentol, weeks 0.5 and 1",
"rel": "eq",
"a": [
"f1",
"Extended Data Fig. 9g",
"H5:M6"
],
"b": [
"f1",
"Extended Data Fig. 9g",
"N5:S6"
],
"expect": [
12,
12
]
},
{
"label": "Relative body weights, a control mouse against a stiripentol mouse",
"rel": "eq",
"a": [
"f1",
"Extended Data Fig. 9h",
"G5:G18"
],
"b": [
"f1",
"Extended Data Fig. 9h",
"M5:M18"
],
"expect": [
14,
14
]
},
{
"label": "Steps over six rows, column F against column H of Fig. 3b",
"rel": "steps",
"a": [
"f1",
"Extended Data Fig. 9d",
"F6:F59"
],
"b": [
"f2",
"Figure 3b",
"H6:H59"
],
"lag": 6,
"expect": [
48,
48
]
},
{
"label": "Steps over six rows, column F against column K",
"rel": "steps",
"a": [
"f1",
"Extended Data Fig. 9d",
"F6:F59"
],
"b": [
"f1",
"Extended Data Fig. 9d",
"K6:K59"
],
"lag": 6,
"expect": [
44,
48
]
},
{
"label": "Six volumes of cisplatin, week 0.5, in five further rows",
"rel": "eq",
"a": [
"f1",
"Extended Data Fig. 9g",
"H5:M5,H5:M5,H5:M5,H5:M5,H5:M5"
],
"b": [
"f1",
"Extended Data Fig. 9g",
"H6:M6,N5:S5,N6:S6,N7:S7,T5:Y5"
],
"expect": [
30,
30
]
},
{
"label": "Relative body weights, mouse in column C against column I",
"rel": "eq",
"a": [
"f1",
"Extended Data Fig. 9h",
"C5:C18"
],
"b": [
"f1",
"Extended Data Fig. 9h",
"I5:I18"
],
"expect": [
9,
14
]
},
{
"label": "Relative body weights, mouse in column E against column K",
"rel": "eq",
"a": [
"f1",
"Extended Data Fig. 9h",
"E5:E18"
],
"b": [
"f1",
"Extended Data Fig. 9h",
"K5:K18"
],
"expect": [
9,
14
]
},
{
"label": "Relative body weights, mouse in column G against column Y",
"rel": "eq",
"a": [
"f1",
"Extended Data Fig. 9h",
"G5:G18"
],
"b": [
"f1",
"Extended Data Fig. 9h",
"Y5:Y18"
],
"expect": [
10,
14
]
},
{
"label": "Relative body weights, mouse in column J against column V",
"rel": "eq",
"a": [
"f1",
"Extended Data Fig. 9h",
"J5:J18"
],
"b": [
"f1",
"Extended Data Fig. 9h",
"V5:V18"
],
"expect": [
9,
14
]
},
{
"label": "Relative body weights, mouse in column M against column Y",
"rel": "eq",
"a": [
"f1",
"Extended Data Fig. 9h",
"M5:M18"
],
"b": [
"f1",
"Extended Data Fig. 9h",
"Y5:Y18"
],
"expect": [
10,
14
]
},
{
"label": "Relative body weights, combination groups of two tumour models, days 3 to 27",
"rel": "eq",
"a": [
"f1",
"Extended Data Fig. 9h",
"T5:Y13"
],
"b": [
"f1",
"Extended Data Fig. 9h",
"T36:Y44"
],
"expect": [
45,
54
]
},
{
"label": "Relative body weights, second model, control of one experiment against stiripentol of the other",
"rel": "eq",
"a": [
"f1",
"Extended Data Fig. 9h",
"B23:G31"
],
"b": [
"f1",
"Extended Data Fig. 9h",
"H36:M44"
],
"expect": [
41,
54
]
}
]
},
"SD-0012": {
"doi": "10.1038/s41467-020-18565-8",
"files": {
"f1": {
"name": "41467_2020_18565_MOESM9_ESM.zip",
"url": "https://pmc-oa-opendata.s3.amazonaws.com/PMC7505845.1/41467_2020_18565_MOESM9_ESM.zip",
"sha256": "fd3082df1ace6a6e3f0d7f60e562f5a7479f8c583e6f27cd3acd616edbbfb45c",
"member": "Figure 3.xlsx"
},
"f2": {
"name": "41467_2020_18565_MOESM9_ESM.zip",
"url": "https://pmc-oa-opendata.s3.amazonaws.com/PMC7505845.1/41467_2020_18565_MOESM9_ESM.zip",
"sha256": "fd3082df1ace6a6e3f0d7f60e562f5a7479f8c583e6f27cd3acd616edbbfb45c",
"member": "Figure 5.xlsx"
}
},
"checks": [
{
"label": "Identical readings",
"rel": "eq",
"a": [
"f1",
"Fig. 3i",
"D8:D27,F8:F27"
],
"b": [
"f2",
"Fig. 5j",
"D8:D27,F8:F27"
],
"expect": [
20,
40
]
},
{
"label": "Readings apart by an exact multiple of 10",
"rel": "tens",
"a": [
"f1",
"Fig. 3i",
"D8:D27,F8:F27"
],
"b": [
"f2",
"Fig. 5j",
"D8:D27,F8:F27"
],
"x": 10,
"expect": [
18,
40
]
},
{
"label": "Readings without inhibitor, equal",
"rel": "eq",
"a": [
"f1",
"Fig. 3i",
"C8:C27,E8:E27"
],
"b": [
"f2",
"Fig. 5j",
"C8:C27,E8:E27"
],
"expect": [
0,
40
]
}
]
},
"SD-0003": {
"doi": "10.1038/s41467-020-16235-3",
"files": {
"f1": {
"name": "41467_2020_16235_MOESM6_ESM.xlsx",
"url": "https://pmc-oa-opendata.s3.amazonaws.com/PMC7217880.1/41467_2020_16235_MOESM6_ESM.xlsx",
"sha256": "df4304a0ba14b7cd54ebea2f641f474272c0489518331b1d0cbd83916665e597"
}
},
"checks": [
{
"label": "Control sediment against sediment with PVC",
"rel": "eq",
"a": [
"f1",
"Denitrification Anammox",
"C2:D7"
],
"b": [
"f1",
"Denitrification Anammox",
"C26:D31"
],
"expect": [
12,
12
]
}
]
},
"SD-0006": {
"doi": "10.1038/s41467-019-12896-x",
"files": {
"f1": {
"name": "41467_2019_12896_MOESM3_ESM.zip",
"url": "https://pmc-oa-opendata.s3.amazonaws.com/PMC6823360.1/41467_2019_12896_MOESM3_ESM.zip",
"sha256": "a2d72f026a1f9b5efded92e0f467d988d56e6d2b40eef78e5db3df5950da2a9b",
"member": "Source Data.xlsx"
}
},
"checks": [
{
"label": "TCA, theabrownin (5c) against TUDCA group (7a)",
"rel": "eq",
"a": [
"f1",
"Figure 5c",
"R9:Y9"
],
"b": [
"f1",
"Figure 7a",
"AH14:AO14"
],
"expect": [
8,
8
]
},
{
"label": "TCA, Pu-erh tea (5c) against theabrownin (7a)",
"rel": "eq",
"a": [
"f1",
"Figure 5c",
"J9:Q9"
],
"b": [
"f1",
"Figure 7a",
"J14:Q14"
],
"expect": [
8,
8
]
},
{
"label": "TCDCA, theabrownin (5c) against TUDCA group (7a)",
"rel": "eq",
"a": [
"f1",
"Figure 5c",
"R10:Y10"
],
"b": [
"f1",
"Figure 7a",
"AH16:AO16"
],
"expect": [
7,
8
]
},
{
"label": "TCDCA, Pu-erh tea (5c) against theabrownin (7a)",
"rel": "eq",
"a": [
"f1",
"Figure 5c",
"J10:Q10"
],
"b": [
"f1",
"Figure 7a",
"J16:Q16"
],
"expect": [
5,
8
]
},
{
"label": "TUDCA, theabrownin (5c) against TCDCA group (7a), any order",
"rel": "in",
"a": [
"f1",
"Figure 5c",
"R15:Y15"
],
"b": [
"f1",
"Figure 7a",
"Z18:AG18"
],
"expect": [
6,
8
]
},
{
"label": "TUDCA, Pu-erh tea (5c) against theabrownin (7a)",
"rel": "eq",
"a": [
"f1",
"Figure 5c",
"J15:Q15"
],
"b": [
"f1",
"Figure 7a",
"J18:Q18"
],
"expect": [
3,
8
]
}
]
},
"SD-0269": {
"doi": "10.1038/s41467-019-11978-0",
"files": {
"f1": {
"name": "41467_2019_11978_MOESM4_ESM.xlsx",
"url": "https://pmc-oa-opendata.s3.amazonaws.com/PMC6728375.1/41467_2019_11978_MOESM4_ESM.xlsx",
"sha256": "7ad217cf28d0407870d5370d95d93c4c537535d3a71e6b53d357cf15d21a53cf"
}
},
"checks": [
{
"label": "KetoA, equal readings",
"rel": "eq",
"a": [
"f1",
"Figure 6",
"B48:I55"
],
"b": [
"f1",
"Figure 6",
"B171:I178"
],
"expect": [
23,
64
]
},
{
"label": "KetoA, apart by an exact multiple of 10",
"rel": "tens",
"a": [
"f1",
"Figure 6",
"B48:I55"
],
"b": [
"f1",
"Figure 6",
"B171:I178"
],
"x": 10,
"expect": [
38,
64
]
},
{
"label": "KetoC, equal readings",
"rel": "eq",
"a": [
"f1",
"Figure 6",
"B70:I77"
],
"b": [
"f1",
"Figure 6",
"B193:I200"
],
"expect": [
13,
64
]
},
{
"label": "KetoC, apart by an exact multiple of 10",
"rel": "tens",
"a": [
"f1",
"Figure 6",
"B70:I77"
],
"b": [
"f1",
"Figure 6",
"B193:I200"
],
"x": 10,
"expect": [
16,
64
]
},
{
"label": "KetoB, equal readings",
"rel": "eq",
"a": [
"f1",
"Figure 6",
"E59:I66"
],
"b": [
"f1",
"Figure 6",
"B182:F189"
],
"expect": [
19,
40
]
},
{
"label": "KetoB, apart by an exact multiple of 10",
"rel": "tens",
"a": [
"f1",
"Figure 6",
"E59:I66"
],
"b": [
"f1",
"Figure 6",
"B182:F189"
],
"x": 10,
"expect": [
14,
40
]
},
{
"label": "HYA on GPR40: column F = average of B and C, G = average of C and D, H = average of D and E, I = average of E and F",
"rel": "mean",
"a": [
"f1",
"Figure 6",
"F15:F22,G15:G22,H15:H22,I15:I22"
],
"b": [
"f1",
"Figure 6",
"B15:B22,C15:C22,D15:D22,E15:E22,C15:C22,D15:D22,E15:E22,F15:F22"
],
"tol": 0.00051,
"expect": [
32,
32
]
},
{
"label": "LA on GPR40: column F = average of B and C, G = average of C and D, H = average of D and E, I = average of E and F",
"rel": "mean",
"a": [
"f1",
"Figure 6",
"F4:F11,G4:G11,H4:H11,I4:I11"
],
"b": [
"f1",
"Figure 6",
"B4:B11,C4:C11,D4:D11,E4:E11,C4:C11,D4:D11,E4:E11,F4:F11"
],
"tol": 0.00051,
"expect": [
32,
32
]
},
{
"label": "HYB on GPR40: column F = average of B and C, G = average of C and D, H = average of D and E, I = average of E and F",
"rel": "mean",
"a": [
"f1",
"Figure 6",
"F26:F33,G26:G33,H26:H33,I26:I33"
],
"b": [
"f1",
"Figure 6",
"B26:B33,C26:C33,D26:D33,E26:E33,C26:C33,D26:D33,E26:E33,F26:F33"
],
"tol": 0.00051,
"expect": [
32,
32
]
},
{
"label": "HYC on GPR40: column E = average of B and C, F = average of C and D, G = average of D and E, H = average of E and F, I = average of F and G",
"rel": "mean",
"a": [
"f1",
"Figure 6",
"E37:E44,F37:F44,G37:G44,H37:H44,I37:I44"
],
"b": [
"f1",
"Figure 6",
"B37:B44,C37:C44,D37:D44,E37:E44,F37:F44,C37:C44,D37:D44,E37:E44,F37:F44,G37:G44"
],
"tol": 0.00051,
"expect": [
40,
40
]
},
{
"label": "CLA1 on GPR40: column F = average of B and C, G = average of D and E, H = average of B and D, I = average of C and E",
"rel": "mean",
"a": [
"f1",
"Figure 6",
"F81:F88,G81:G88,H81:H88,I81:I88"
],
"b": [
"f1",
"Figure 6",
"B81:B88,D81:D88,B81:B88,C81:C88,C81:C88,E81:E88,D81:D88,E81:E88"
],
"tol": 0.00051,
"expect": [
31,
32
]
},
{
"label": "CLA2 on GPR40: column F = average of B and C, G = average of D and E, H = average of B and D, I = average of C and E",
"rel": "mean",
"a": [
"f1",
"Figure 6",
"F92:F99,G92:G99,H92:H99,I92:I99"
],
"b": [
"f1",
"Figure 6",
"B92:B99,D92:D99,B92:B99,C92:C99,C92:C99,E92:E99,D92:D99,E92:E99"
],
"tol": 0.00051,
"expect": [
32,
32
]
},
{
"label": "CLA3 on GPR40: column F = average of B and C, G = average of D and E, H = average of B and D, I = average of C and E",
"rel": "mean",
"a": [
"f1",
"Figure 6",
"F103:F110,G103:G110,H103:H110,I103:I110"
],
"b": [
"f1",
"Figure 6",
"B103:B110,D103:D110,B103:B110,C103:C110,C103:C110,E103:E110,D103:D110,E103:E110"
],
"tol": 0.00051,
"expect": [
32,
32
]
},
{
"label": "HYA on GPR120: column F = average of B and C, G = average of D and E, H = average of B and D, I = average of C and E",
"rel": "mean",
"a": [
"f1",
"Figure 6",
"F138:F145,G138:G145,H138:H145,I138:I145"
],
"b": [
"f1",
"Figure 6",
"B138:B145,D138:D145,B138:B145,C138:C145,C138:C145,E138:E145,D138:D145,E138:E145"
],
"tol": 0.00051,
"expect": [
32,
32
]
},
{
"label": "LA on GPR120: column F = average of B and C, G = average of D and E, H = average of B and D, I = average of C and E",
"rel": "mean",
"a": [
"f1",
"Figure 6",
"F127:F134,G127:G134,H127:H134,I127:I134"
],
"b": [
"f1",
"Figure 6",
"B127:B134,D127:D134,B127:B134,C127:C134,C127:C134,E127:E134,D127:D134,E127:E134"
],
"tol": 0.00051,
"expect": [
32,
32
]
},
{
"label": "HYB on GPR120: column F = average of B and C, G = average of D and E, H = average of B and D, I = average of C and E",
"rel": "mean",
"a": [
"f1",
"Figure 6",
"F149:F156,G149:G156,H149:H156,I149:I156"
],
"b": [
"f1",
"Figure 6",
"B149:B156,D149:D156,B149:B156,C149:C156,C149:C156,E149:E156,D149:D156,E149:E156"
],
"tol": 0.00051,
"expect": [
32,
32
]
},
{
"label": "HYC on GPR120: column F = average of B and C, G = average of D and E, H = average of B and D, I = average of C and E",
"rel": "mean",
"a": [
"f1",
"Figure 6",
"F160:F167,G160:G167,H160:H167,I160:I167"
],
"b": [
"f1",
"Figure 6",
"B160:B167,D160:D167,B160:B167,C160:C167,C160:C167,E160:E167,D160:D167,E160:E167"
],
"tol": 0.00051,
"expect": [
32,
32
]
},
{
"label": "CLA1 on GPR120: column F = average of B and C, G = average of D and E, H = average of B and D, I = average of C and E",
"rel": "mean",
"a": [
"f1",
"Figure 6",
"F204:F211,G204:G211,H204:H211,I204:I211"
],
"b": [
"f1",
"Figure 6",
"B204:B211,D204:D211,B204:B211,C204:C211,C204:C211,E204:E211,D204:D211,E204:E211"
],
"tol": 0.00051,
"expect": [
32,
32
]
},
{
"label": "CLA2 on GPR120: column F = average of B and C, G = average of D and E, H = average of B and D, I = average of C and E",
"rel": "mean",
"a": [
"f1",
"Figure 6",
"F215:F222,G215:G222,H215:H222,I215:I222"
],
"b": [
"f1",
"Figure 6",
"B215:B222,D215:D222,B215:B222,C215:C222,C215:C222,E215:E222,D215:D222,E215:E222"
],
"tol": 0.00051,
"expect": [
32,
32
]
},
{
"label": "CLA3 on GPR120: column F = average of B and C, G = average of D and E, H = average of B and D, I = average of C and E",
"rel": "mean",
"a": [
"f1",
"Figure 6",
"F226:F233,G226:G233,H226:H233,I226:I233"
],
"b": [
"f1",
"Figure 6",
"B226:B233,D226:D233,B226:B233,C226:C233,C226:C233,E226:E233,D226:D233,E226:E233"
],
"tol": 0.00051,
"expect": [
32,
32
]
},
{
"label": "KetoA, KetoB, KetoC and trans-10-18:1 on GPR120: column H = average of B, C and D, I = average of E, F and G",
"rel": "mean",
"a": [
"f1",
"Figure 6",
"H171:H178,I171:I178,H182:H189,I182:I189,H193:H200,I193:I200,H237:H244,I237:I244"
],
"b": [
"f1",
"Figure 6",
"B171:B178,E171:E178,B182:B189,E182:E189,B193:B200,E193:E200,B237:B244,E237:E244,C171:C178,F171:F178,C182:C189,F182:F189,C193:C200,F193:F200,C237:C244,F237:F244,D171:D178,G171:G178,D182:D189,G182:G189,D193:D200,G193:G200,D237:D244,G237:G244"
],
"tol": 0.00051,
"expect": [
62,
64
]
},
{
"label": "KetoC and trans-10-18:1 on GPR40: the same columns",
"rel": "mean",
"a": [
"f1",
"Figure 6",
"H70:H77,I70:I77,H114:H121,I114:I121"
],
"b": [
"f1",
"Figure 6",
"B70:B77,E70:E77,B114:B121,E114:E121,C70:C77,F70:F77,C114:C121,F114:F121,D70:D77,G70:G77,D114:D121,G114:G121"
],
"tol": 0.00051,
"expect": [
32,
32
]
}
]
},
"SD-0101": {
"doi": "10.1038/s41467-019-13413-w",
"files": {
"f1": {
"name": "41467_2019_13413_MOESM3_ESM.xlsx",
"url": "https://pmc-oa-opendata.s3.amazonaws.com/PMC6895201.1/41467_2019_13413_MOESM3_ESM.xlsx",
"sha256": "d4aac58539e2a46837fa2371548d336b49a318c71794937dda1c4c2fbecf3f9d"
}
},
"checks": [
{
"label": "Fig. 6b (Rab10 WT n1) divided by Supplementary Fig. 3i (CTRL + MLi-2 n1) = 1.14788",
"rel": "ratio",
"a": [
"f1",
"Fig 6B",
"F6:F11"
],
"b": [
"f1",
"Fig S3I",
"F6:F11"
],
"k": 1.1478773,
"rtol": 1e-05,
"expect": [
6,
6
]
},
{
"label": "Fig. 6b (Rab10 WT n2) divided by Supplementary Fig. 3i (CTRL + MLi-2 n2) = 0.94343",
"rel": "ratio",
"a": [
"f1",
"Fig 6B",
"G6:G11"
],
"b": [
"f1",
"Fig S3I",
"G6:G11"
],
"k": 0.94342589,
"rtol": 1e-05,
"expect": [
6,
6
]
},
{
"label": "Fig. 6b (Rab10 T72E n1) divided by Supplementary Fig. 3i (Rab10 knock-down n1) = 1.13656",
"rel": "ratio",
"a": [
"f1",
"Fig 6B",
"I6:I11"
],
"b": [
"f1",
"Fig S3I",
"O6:O11"
],
"k": 1.1365648,
"rtol": 1e-05,
"expect": [
6,
6
]
},
{
"label": "Fig. 6b (Rab10 T72E n2) divided by Supplementary Fig. 3i (Rab10 knock-down n2) = 1.26504",
"rel": "ratio",
"a": [
"f1",
"Fig 6B",
"J6:J11"
],
"b": [
"f1",
"Fig S3I",
"P6:P11"
],
"k": 1.2650425,
"rtol": 1e-05,
"expect": [
6,
6
]
},
{
"label": "Fig. 6c (CTRL n1) divided by Supplementary Fig. 3i (Rab10 knock-down + MLi-2 n1) = 1.15649",
"rel": "ratio",
"a": [
"f1",
"Fig 6C",
"C6:C11"
],
"b": [
"f1",
"Fig S3I",
"R6:R11"
],
"k": 1.1564945,
"rtol": 1e-05,
"expect": [
6,
6
]
},
{
"label": "Fig. 6c (CTRL n3) divided by Supplementary Fig. 3i (Rab10 knock-down + MLi-2 n3) = 1.33060",
"rel": "ratio",
"a": [
"f1",
"Fig 6C",
"E6:E11"
],
"b": [
"f1",
"Fig S3I",
"T6:T11"
],
"k": 1.3305959,
"rtol": 1e-05,
"expect": [
6,
6
]
},
{
"label": "Fig. 6c (Rab10 WT n1) divided by Supplementary Fig. 3i (LRRK2 knock-down n1) = 1.49870",
"rel": "ratio",
"a": [
"f1",
"Fig 6C",
"F6:F11"
],
"b": [
"f1",
"Fig S3I",
"I6:I11"
],
"k": 1.4987046,
"rtol": 1e-05,
"expect": [
6,
6
]
},
{
"label": "Fig. 6c (Rab10 WT n2) divided by Supplementary Fig. 3i (LRRK2 knock-down n2) = 1.57094",
"rel": "ratio",
"a": [
"f1",
"Fig 6C",
"G6:G11"
],
"b": [
"f1",
"Fig S3I",
"J6:J11"
],
"k": 1.5709405,
"rtol": 1e-05,
"expect": [
6,
6
]
},
{
"label": "Fig. 6c (Rab10 T72E n2) divided by Supplementary Fig. 3i (LRRK2 knock-down + MLi-2 n2) = 1.22221",
"rel": "ratio",
"a": [
"f1",
"Fig 6C",
"J6:J11"
],
"b": [
"f1",
"Fig S3I",
"M6:M11"
],
"k": 1.2222075,
"rtol": 1e-05,
"expect": [
6,
6
]
},
{
"label": "Fig. 6c (Rab10 T72E n3) divided by Supplementary Fig. 3i (LRRK2 knock-down + MLi-2 n3) = 1.23644",
"rel": "ratio",
"a": [
"f1",
"Fig 6C",
"K6:K11"
],
"b": [
"f1",
"Fig S3I",
"N6:N11"
],
"k": 1.2364399,
"rtol": 1e-05,
"expect": [
6,
6
]
}
]
},
"SD-0103": {
"doi": "10.1038/s41467-019-13204-3",
"files": {
"f1": {
"name": "41467_2019_13204_MOESM4_ESM.xlsx",
"url": "https://pmc-oa-opendata.s3.amazonaws.com/PMC6883042.1/41467_2019_13204_MOESM4_ESM.xlsx",
"sha256": "fabaaac7b5e88b88c80dc18674310720e3d9198a2e990951bf94dfc5357087cc"
}
},
"checks": [
{
"label": "Ablation alone against ablation + anti-PD-1, same rows",
"rel": "eq",
"a": [
"f1",
"Figure2",
"J5:J14"
],
"b": [
"f1",
"Figure2",
"AE5:AE14"
],
"expect": [
7,
10
]
},
{
"label": "Ablation + isotype against ablation + anti-PD-1, any order",
"rel": "in",
"a": [
"f1",
"Figure2",
"AD5:AD14"
],
"b": [
"f1",
"Figure2",
"AE5:AE14"
],
"expect": [
5,
10
]
},
{
"label": "CT26 nodules, untreated against isotype, same rows",
"rel": "eq",
"a": [
"f1",
"Figure2",
"I32:I41"
],
"b": [
"f1",
"Figure2",
"AB32:AB41"
],
"expect": [
7,
10
]
},
{
"label": "CT26 nodules, ablation alone against ablation + isotype, same rows",
"rel": "eq",
"a": [
"f1",
"Figure2",
"J32:J41"
],
"b": [
"f1",
"Figure2",
"AD32:AD41"
],
"expect": [
8,
10
]
}
]
},
"SD-0113": {
"doi": "10.1038/s41467-021-23201-0",
"files": {
"f1": {
"name": "41467_2021_23201_MOESM4_ESM.xlsx",
"url": "https://pmc-oa-opendata.s3.amazonaws.com/PMC8131593.1/41467_2021_23201_MOESM4_ESM.xlsx",
"sha256": "6210e3a493e535bf205132fd2d504fde9a3f3615028084aa53a439b90e69d9a2"
}
},
"checks": [
{
"label": "IL-1beta, liver 15 mg/kg against lung 25 mg/kg",
"rel": "eq",
"a": [
"f1",
"Sup Fig 1",
"O14:O18"
],
"b": [
"f1",
"Sup Fig 1",
"U14:U18"
],
"expect": [
5,
5
]
},
{
"label": "TNF, peritoneal fluid 5 mg/kg against lung 5 mg/kg",
"rel": "eq",
"a": [
"f1",
"Sup Fig 1",
"H24:H28"
],
"b": [
"f1",
"Sup Fig 1",
"S24:S28"
],
"expect": [
5,
5
]
},
{
"label": "IL-6, liver 5 mg/kg against lung 15 mg/kg",
"rel": "eq",
"a": [
"f1",
"Sup Fig 1",
"N34:N38"
],
"b": [
"f1",
"Sup Fig 1",
"T34:T38"
],
"expect": [
5,
5
]
}
]
},
"SD-0111": {
"doi": "10.1038/s41467-019-13094-5",
"files": {
"f1": {
"name": "41467_2019_13094_MOESM4_ESM.xlsx",
"url": "https://pmc-oa-opendata.s3.amazonaws.com/PMC6841721.1/41467_2019_13094_MOESM4_ESM.xlsx",
"sha256": "7248d351a51a4b2a2565ec1b2da8fe901ac70d36590378dec86af1ccdecd3ebb"
}
},
"checks": [
{
"label": "IL-12p40 against CXCL10, right lung, equal readings",
"rel": "eq",
"a": [
"f1",
"Supplementary Figure 12",
"G35:AE35"
],
"b": [
"f1",
"Supplementary Figure 12",
"G42:AE42"
],
"expect": [
2,
25
]
},
{
"label": "IL-12p40 against CXCL10, right lung, apart by a multiple of 10",
"rel": "tens",
"a": [
"f1",
"Supplementary Figure 12",
"G35:AE35"
],
"b": [
"f1",
"Supplementary Figure 12",
"G42:AE42"
],
"x": 10,
"expect": [
23,
25
]
},
{
"label": "TNF-alpha, combination left lung divided by irradiation left lung = 3.96923",
"rel": "ratio",
"a": [
"f1",
"Supplementary Figure 12",
"AA20:AE20"
],
"b": [
"f1",
"Supplementary Figure 12",
"Q20:U20"
],
"k": 3.96923,
"rtol": 1e-05,
"expect": [
5,
5
]
},
{
"label": "TNF-alpha, combination right lung divided by irradiation left lung = 4.61538",
"rel": "ratio",
"a": [
"f1",
"Supplementary Figure 12",
"AA21:AE21"
],
"b": [
"f1",
"Supplementary Figure 12",
"Q20:U20"
],
"k": 4.61538,
"rtol": 1e-05,
"expect": [
5,
5
]
},
{
"label": "IL-12p40 minus CXCL10, right lung, PBS and empty particles: 100",
"rel": "diff",
"a": [
"f1",
"Supplementary Figure 12",
"G35:P35"
],
"b": [
"f1",
"Supplementary Figure 12",
"G42:P42"
],
"d": 100,
"tol": 1e-06,
"expect": [
10,
10
]
},
{
"label": "IL-6 right lung divided by IFN-1 beta left lung, PBS = 36",
"rel": "ratio",
"a": [
"f1",
"Supplementary Figure 12",
"G12:K12"
],
"b": [
"f1",
"Supplementary Figure 12",
"G48:K48"
],
"k": 36,
"rtol": 0.001,
"expect": [
5,
5
]
},
{
"label": "The same, empty particles = 36",
"rel": "ratio",
"a": [
"f1",
"Supplementary Figure 12",
"L12:P12"
],
"b": [
"f1",
"Supplementary Figure 12",
"L48:P48"
],
"k": 36,
"rtol": 0.001,
"expect": [
5,
5
]
},
{
"label": "TNF-alpha, left divided by right lung, PBS = 0.94",
"rel": "ratio",
"a": [
"f1",
"Supplementary Figure 12",
"G20:K20"
],
"b": [
"f1",
"Supplementary Figure 12",
"G21:K21"
],
"k": 0.94,
"rtol": 0.001,
"expect": [
5,
5
]
},
{
"label": "TNF-alpha, left divided by right lung, empty particles = 0.92",
"rel": "ratio",
"a": [
"f1",
"Supplementary Figure 12",
"L20:P20"
],
"b": [
"f1",
"Supplementary Figure 12",
"L21:P21"
],
"k": 0.92,
"rtol": 0.001,
"expect": [
5,
5
]
},
{
"label": "TNF-alpha, left divided by right lung, combination = 0.86",
"rel": "ratio",
"a": [
"f1",
"Supplementary Figure 12",
"AA20:AE20"
],
"b": [
"f1",
"Supplementary Figure 12",
"AA21:AE21"
],
"k": 0.86,
"rtol": 0.001,
"expect": [
5,
5
]
},
{
"label": "IL-12p40 right lung divided by CXCL10 left lung, PBS = 2.8",
"rel": "ratio",
"a": [
"f1",
"Supplementary Figure 12",
"G35:K35"
],
"b": [
"f1",
"Supplementary Figure 12",
"G41:K41"
],
"k": 2.8,
"rtol": 0.001,
"expect": [
5,
5
]
},
{
"label": "IL-12p40 divided by IFN-1 beta, right lung, PBS = 70",
"rel": "ratio",
"a": [
"f1",
"Supplementary Figure 12",
"G35:K35"
],
"b": [
"f1",
"Supplementary Figure 12",
"G49:K49"
],
"k": 70,
"rtol": 0.001,
"expect": [
5,
5
]
},
{
"label": "IL-12p40 after irradiation divided by IFN-1 beta after empty particles, right lung = 70",
"rel": "ratio",
"a": [
"f1",
"Supplementary Figure 12",
"Q35:U35"
],
"b": [
"f1",
"Supplementary Figure 12",
"L49:P49"
],
"k": 70,
"rtol": 0.001,
"expect": [
5,
5
]
},
{
"label": "CXCL10 left lung divided by IFN-1 beta right lung, PBS = 25",
"rel": "ratio",
"a": [
"f1",
"Supplementary Figure 12",
"G41:K41"
],
"b": [
"f1",
"Supplementary Figure 12",
"G49:K49"
],
"k": 25,
"rtol": 0.001,
"expect": [
5,
5
]
},
{
"label": "IFN-1 beta in Supplementary Fig. 16c against IL-6, right lung",
"rel": "eq",
"a": [
"f1",
"Supplementary Figure 16c",
"I8:I12,J8:J12"
],
"b": [
"f1",
"Supplementary Figure 12",
"G12:P12"
],
"expect": [
10,
10
]
}
]
},
"SD-0109": {
"doi": "10.1038/s41586-022-05030-3",
"files": {
"f1": {
"name": "41586_2022_5030_MOESM10_ESM.xlsx",
"url": "https://pmc-oa-opendata.s3.amazonaws.com/PMC9365697.1/41586_2022_5030_MOESM10_ESM.xlsx",
"sha256": "006b2dbf95915546511a0aeeb8eae939a8a4163d9135c12892937680ebe8e964"
},
"f2": {
"name": "41586_2022_5030_MOESM14_ESM.xlsx",
"url": "https://pmc-oa-opendata.s3.amazonaws.com/PMC9365697.1/41586_2022_5030_MOESM14_ESM.xlsx",
"sha256": "cd49c36dcf28daad7790a20ee9addc10a88d568f44052b107adb82c5610c83b2"
}
},
"checks": [
{
"label": "Breast, 30 degrees against colorectal, brown fat removed, 4 degrees",
"rel": "eq",
"a": [
"f1",
"ED Fig.1q",
"A4:A13"
],
"b": [
"f2",
"ED Fig.5h",
"D5:D14"
],
"expect": [
10,
10
]
},
{
"label": "Breast, 4 degrees against colorectal, sham, 4 degrees (within 0.05)",
"rel": "eq",
"a": [
"f1",
"ED Fig.1q",
"B4:B13"
],
"b": [
"f2",
"ED Fig.5h",
"B5:B14"
],
"tol": 0.0501,
"expect": [
10,
10
]
}
]
},
"SD-0272": {
"doi": "10.1038/s41467-021-24632-5",
"files": {
"f1": {
"name": "41467_2021_24632_MOESM4_ESM.xlsx",
"url": "https://pmc-oa-opendata.s3.amazonaws.com/PMC8280141.1/41467_2021_24632_MOESM4_ESM.xlsx",
"sha256": "92446f41cf2d06442a67689fe31e8562a59a0351812a125b260b946c837c2595"
}
},
"checks": [
{
"label": "dsRNA, human against murine",
"rel": "eq",
"a": [
"f1",
"Supp 3",
"J5:Q5"
],
"b": [
"f1",
"Figure 2",
"B6:I6"
],
"expect": [
8,
8
]
},
{
"label": "Murine, dsDNA against dsRNA",
"rel": "eq",
"a": [
"f1",
"Figure 2",
"I7:P7"
],
"b": [
"f1",
"Figure 2",
"B6:I6"
],
"expect": [
6,
8
]
},
{
"label": "dsDNA, human against murine",
"rel": "eq",
"a": [
"f1",
"Supp 3",
"R5:Y5"
],
"b": [
"f1",
"Figure 2",
"B7:I7"
],
"expect": [
5,
8
]
},
{
"label": "Untreated, human against murine",
"rel": "eq",
"a": [
"f1",
"Supp 3",
"B5:H5"
],
"b": [
"f1",
"Figure 2",
"C5:I5"
],
"expect": [
7,
7
]
},
{
"label": "Untreated murine, first eight against eighth to fifteenth",
"rel": "eq",
"a": [
"f1",
"Figure 2",
"B5:I5"
],
"b": [
"f1",
"Figure 2",
"I5:P5"
],
"expect": [
6,
8
]
},
{
"label": "THP-1 monocytes, dsRNA: readings that repeat an earlier one",
"rel": "again",
"a": [
"f1",
"Figure 2",
"AX6:BM6"
],
"expect": [
11,
16
]
},
{
"label": "THP-1 monocytes, dsDNA: readings that repeat an earlier one",
"rel": "again",
"a": [
"f1",
"Figure 2",
"AX7:BM7"
],
"expect": [
11,
16
]
}
]
},
"SD-0106": {
"doi": "10.1038/s41467-020-16403-5",
"files": {
"f1": {
"name": "41467_2020_16403_MOESM4_ESM.xlsx",
"url": "https://pmc-oa-opendata.s3.amazonaws.com/PMC7250897.1/41467_2020_16403_MOESM4_ESM.xlsx",
"sha256": "da9881cc5797ebc41069868c055268da9e40b7adb233358e38b09dc9269f52a3"
}
},
"checks": [
{
"label": "OsC1 and OsANS, panel a against panel b",
"rel": "eq",
"a": [
"f1",
"Suppl Fig 15",
"B10:E15"
],
"b": [
"f1",
"Suppl Fig 15",
"B29:E34"
],
"expect": [
24,
24
]
}
]
},
"SD-0018": {
"doi": "10.1038/s41586-023-06299-8",
"files": {
"f1": {
"name": "41586_2023_6299_MOESM6_ESM.xlsx",
"url": "https://pmc-oa-opendata.s3.amazonaws.com/PMC10396969.1/41586_2023_6299_MOESM6_ESM.xlsx",
"sha256": "5715fca4ea88ada7f7d62fcc131ad60bdd34a4c5ec734c9154554dcabb1fa28c"
},
"f2": {
"name": "41586_2023_6299_MOESM11_ESM.xlsx",
"url": "https://pmc-oa-opendata.s3.amazonaws.com/PMC10396969.1/41586_2023_6299_MOESM11_ESM.xlsx",
"sha256": "ba5a15ebc6fcb892ebd225b0d14447e41e3cb73400a0c0b9c29c5f76e16947fa"
}
},
"checks": [
{
"label": "Fig. 2c, fresh 0.6 mM against supernatant 2 mM",
"rel": "eq",
"a": [
"f1",
"Figure 2c",
"B5:E5"
],
"b": [
"f1",
"Figure 2c",
"F6:I6"
],
"expect": [
4,
4
]
},
{
"label": "Extended Data Fig. 3m, the same comparison",
"rel": "eq",
"a": [
"f2",
"Extended Data Figure 3m",
"B6:E6"
],
"b": [
"f2",
"Extended Data Figure 3m",
"F7:I7"
],
"expect": [
4,
4
]
}
]
},
"SD-0002": {
"doi": "10.1038/s41586-018-0784-9",
"files": {
"f1": {
"name": "NIHMS1511524-supplement-Sup_Table_7.xlsx",
"url": "https://pmc-oa-opendata.s3.amazonaws.com/PMC6519963.1/NIHMS1511524-supplement-Sup_Table_7.xlsx",
"sha256": "aecb5052baa4ec2c956873318e94454673d2c87be198dad8fe7ea312c8e6d023"
}
},
"checks": [
{
"label": "Il-6, female fat divided by male fat = 1.03776",
"rel": "ratio",
"a": [
"f1",
"female adipose",
"L8:L15,L17:L22,L26:L37,L39:L50"
],
"b": [
"f1",
"male adipose",
"L10:L17,L19:L24,L28:L39,L41:L52"
],
"k": 1.0377615,
"rtol": 1e-06,
"expect": [
27,
38
]
},
{
"label": "Mmp3, female fat divided by male fat = 1.40469",
"rel": "ratio",
"a": [
"f1",
"female adipose",
"N8:N15,N17:N22,N26:N37,N39:N50"
],
"b": [
"f1",
"male adipose",
"N10:N17,N19:N24,N28:N39,N41:N52"
],
"k": 1.4046854,
"rtol": 1e-06,
"expect": [
29,
38
]
},
{
"label": "p16, male muscle divided by male intestine = 1.15269",
"rel": "ratio",
"a": [
"f1",
"male muscle",
"E28:E39,E41:E52"
],
"b": [
"f1",
"male intestine",
"D26:D37,D39:D50"
],
"k": 1.1526928645,
"rtol": 1e-06,
"expect": [
23,
24
]
},
{
"label": "p16, female fat divided by female intestine = 1.98137",
"rel": "ratio",
"a": [
"f1",
"female adipose",
"D8:D15,D17:D22,D26:D37,D39:D50"
],
"b": [
"f1",
"female intestine",
"D8:D15,D17:D22,D27:D38,D40:D51"
],
"k": 1.98137,
"rtol": 2e-05,
"expect": [
21,
38
]
},
{
"label": "Oas1, female fat divided by female intestine = 0.75763",
"rel": "ratio",
"a": [
"f1",
"female adipose",
"J8:J15,J17:J22,J26:J37,J39:J50"
],
"b": [
"f1",
"female intestine",
"J8:J15,J17:J22,J27:J38,J40:J51"
],
"k": 0.75763,
"rtol": 2e-05,
"expect": [
16,
38
]
}
]
},
"SD-0118": {
"doi": "10.1038/s41467-021-26066-5",
"files": {
"f1": {
"name": "41467_2021_26066_MOESM4_ESM.xlsx",
"url": "https://pmc-oa-opendata.s3.amazonaws.com/PMC8501050.1/41467_2021_26066_MOESM4_ESM.xlsx",
"sha256": "8b64c68133db2f988ec21461ac91fb8a94fd999e930f7e35e05b21dbe0d664eb"
}
},
"checks": [
{
"label": "TNF-alpha against IFN-gamma, fibril group",
"rel": "eq",
"a": [
"f1",
"Figure 7f",
"C6:C10"
],
"b": [
"f1",
"Figure 7f",
"K6:K10"
],
"expect": [
5,
5
]
}
]
},
"SD-0041": {
"doi": "10.7554/elife.58688",
"files": {
"f1": {
"name": "elife-58688-fig7-figsupp1-data1.xlsx",
"url": "https://pmc-oa-opendata.s3.amazonaws.com/PMC8203293.1/elife-58688-fig7-figsupp1-data1.xlsx",
"sha256": "1161f18aa96e3f1d31d7ee620d077bf10574ee13d10f7ed5165db8dae347c72f"
}
},
"checks": [
{
"label": "Control against anti-PD-1, equal readings",
"rel": "eq",
"a": [
"f1",
"Fig 7-fig sup 1A",
"H3:K6"
],
"b": [
"f1",
"Fig 7-fig sup 1A",
"V3:Y6"
],
"expect": [
13,
16
]
},
{
"label": "Control minus anti-PD-1: 3, 4 and 2",
"rel": "diff",
"a": [
"f1",
"Fig 7-fig sup 1A",
"K5,K6,I6"
],
"b": [
"f1",
"Fig 7-fig sup 1A",
"Y5,Y6,W6"
],
"d": [
3,
4,
2
],
"tol": 1e-05,
"expect": [
3,
3
]
},
{
"label": "Second pair of groups",
"rel": "eq",
"a": [
"f1",
"Fig 7-fig sup 1A",
"O3:T6"
],
"b": [
"f1",
"Fig 7-fig sup 1A",
"Z3:AE6"
],
"expect": [
24,
24
]
},
{
"label": "Control, day 17 against day 13 of a neighbouring column",
"rel": "eq",
"a": [
"f1",
"Fig 7-fig sup 1A",
"B7,D7,E7,J7,K7"
],
"b": [
"f1",
"Fig 7-fig sup 1A",
"C6,C6,F6,I6,J6"
],
"expect": [
5,
5
]
}
]
},
"SD-0015": {
"doi": "10.1038/s41586-022-05374-w",
"files": {
"f1": {
"name": "41586_2022_5374_MOESM14_ESM.xlsx",
"url": "https://pmc-oa-opendata.s3.amazonaws.com/PMC9646485.1/41586_2022_5374_MOESM14_ESM.xlsx",
"sha256": "5b6670735e5d5d16ef257e67de51d1a40667d5159b528baa9e0957d99628818c"
},
"f2": {
"name": "41586_2022_5374_MOESM6_ESM.xlsx",
"url": "https://pmc-oa-opendata.s3.amazonaws.com/PMC9646485.1/41586_2022_5374_MOESM6_ESM.xlsx",
"sha256": "73e71c363974561517c536789c6e0b3d95b15dbf8662a651d081df186659fd9f"
}
},
"checks": [
{
"label": "One curve, vehicle against anti-PD-L1",
"rel": "eq",
"a": [
"f1",
"SF6I ",
"S3:S20"
],
"b": [
"f1",
"SF6J",
"W3:W20"
],
"expect": [
18,
18
]
},
{
"label": "Fig. 3c, controls, two early days",
"rel": "eq",
"a": [
"f2",
"Fig 3C",
"B8:E9"
],
"b": [
"f2",
"Fig 3C",
"N8:Q9"
],
"expect": [
8,
8
]
},
{
"label": "Fig. 3c, ablated mice, two days apart",
"rel": "eq",
"a": [
"f2",
"Fig 3C",
"AG9:AL10"
],
"b": [
"f2",
"Fig 3C",
"AM7:AR8"
],
"expect": [
11,
12
]
}
]
},
"SD-0110": {
"doi": "10.1038/s41467-020-17503-y",
"files": {
"f1": {
"name": "41467_2020_17503_MOESM4_ESM.xlsx",
"url": "https://pmc-oa-opendata.s3.amazonaws.com/PMC7428008.1/41467_2020_17503_MOESM4_ESM.xlsx",
"sha256": "f7c094667cdc31ddb7984f85c9d490117049e22fd0b83ca66e86f439a2838c64"
}
},
"checks": [
{
"label": "JQ1 readings found among the ARV-825 readings, any order",
"rel": "in",
"a": [
"f1",
"Suppl Fig 1B",
"C5:C45"
],
"b": [
"f1",
"Suppl Fig 1G",
"C5:C48"
],
"expect": [
41,
41
]
}
]
},
"SD-0119": {
"doi": "10.1038/s41467-020-14930-9",
"files": {
"f1": {
"name": "41467_2020_14930_MOESM4_ESM.xlsx",
"url": "https://pmc-oa-opendata.s3.amazonaws.com/PMC7039897.1/41467_2020_14930_MOESM4_ESM.xlsx",
"sha256": "33b62f3da5655adff8622fda8bf8fc2e25f71c12f51896f90b8f49c866ab6a24"
}
},
"checks": [
{
"label": "With nerve cells, week 4, against without, week 8",
"rel": "eq",
"a": [
"f1",
"Fig 6",
"H16:H21"
],
"b": [
"f1",
"Fig 6",
"I7:I12"
],
"expect": [
6,
6
]
}
]
},
"SD-0120": {
"doi": "10.1038/s41590-024-01999-3",
"files": {
"f1": {
"name": "41590_2024_1999_MOESM4_ESM.xlsx",
"url": "https://pmc-oa-opendata.s3.amazonaws.com/PMC11588660.1/41590_2024_1999_MOESM4_ESM.xlsx",
"sha256": "f03c209f86a2890360542882f7a36c875b4fd513a8cdb546e57f2ec5a07c0af1"
}
},
"checks": [
{
"label": "Two populations of the last four knock-out mice",
"rel": "eq",
"a": [
"f1",
"Panel J",
"T3:W3"
],
"b": [
"f1",
"Panel J",
"T4:W4"
],
"expect": [
4,
4
]
}
]
},
"SD-0108": {
"doi": "10.1038/s41586-023-05793-3",
"files": {
"f1": {
"name": "41586_2023_5793_MOESM22_ESM.xlsx",
"url": "https://pmc-oa-opendata.s3.amazonaws.com/PMC10033418.1/41586_2023_5793_MOESM22_ESM.xlsx",
"sha256": "4d7aa8721129b829f956109e9219c560e120a2d295f8915e4a456b6b71f1562a"
}
},
"checks": [
{
"label": "Column A, aspect ratio against size",
"rel": "eq",
"a": [
"f1",
"ED Fig 7f",
"A5:A300"
],
"b": [
"f1",
"ED fig 7g",
"A5:A300"
],
"expect": [
225,
239
]
},
{
"label": "Column B, aspect ratio against size",
"rel": "eq",
"a": [
"f1",
"ED Fig 7f",
"B5:B300"
],
"b": [
"f1",
"ED fig 7g",
"B5:B300"
],
"expect": [
221,
236
]
},
{
"label": "Column C, aspect ratio against size",
"rel": "eq",
"a": [
"f1",
"ED Fig 7f",
"C5:C300"
],
"b": [
"f1",
"ED fig 7g",
"C5:C300"
],
"expect": [
211,
233
]
},
{
"label": "Column D, aspect ratio against size",
"rel": "eq",
"a": [
"f1",
"ED Fig 7f",
"D5:D300"
],
"b": [
"f1",
"ED fig 7g",
"D5:D300"
],
"expect": [
194,
220
]
},
{
"label": "Aspect ratios below 1",
"rel": "below",
"a": [
"f1",
"ED Fig 7f",
"A5:D300"
],
"x": 1,
"expect": [
251,
971
]
},
{
"label": "Column A, sizes found in the aspect-ratio list, any row",
"rel": "in",
"a": [
"f1",
"ED fig 7g",
"A5:A300"
],
"b": [
"f1",
"ED Fig 7f",
"A5:A300"
],
"expect": [
239,
239
]
},
{
"label": "Column B, sizes found in the aspect-ratio list, any row",
"rel": "in",
"a": [
"f1",
"ED fig 7g",
"B5:B300"
],
"b": [
"f1",
"ED Fig 7f",
"B5:B300"
],
"expect": [
235,
236
]
},
{
"label": "Column C, sizes found in the aspect-ratio list, any row",
"rel": "in",
"a": [
"f1",
"ED fig 7g",
"C5:C300"
],
"b": [
"f1",
"ED Fig 7f",
"C5:C300"
],
"expect": [
231,
233
]
},
{
"label": "Column D, sizes found in the aspect-ratio list, any row",
"rel": "in",
"a": [
"f1",
"ED fig 7g",
"D5:D300"
],
"b": [
"f1",
"ED Fig 7f",
"D5:D300"
],
"expect": [
220,
220
]
}
]
},
"SD-0017": {
"doi": "10.1038/s41586-023-06199-x",
"files": {
"f1": {
"name": "41586_2023_6199_MOESM11_ESM.xlsx",
"url": "https://pmc-oa-opendata.s3.amazonaws.com/PMC10307640.1/41586_2023_6199_MOESM11_ESM.xlsx",
"sha256": "516b53db7d57f1f2a266cd22ff795239e3f24b65341bda3639bfe27866dc653e"
}
},
"checks": [
{
"label": "Outside against inside",
"rel": "eq",
"a": [
"f1",
"Fig.2e",
"F42:F96"
],
"b": [
"f1",
"Fig.2e",
"G21:G75"
],
"expect": [
55,
55
]
}
]
},
"SD-0121": {
"doi": "10.1038/s41467-022-28172-4",
"files": {
"f1": {
"name": "41467_2022_28172_MOESM3_ESM.xlsx",
"url": "https://pmc-oa-opendata.s3.amazonaws.com/PMC8792063.1/41467_2022_28172_MOESM3_ESM.xlsx",
"sha256": "b56497882716e633bdd554afc4110427371a8397b7f3efa5ffc12990b349cba4"
}
},
"checks": [
{
"label": "Knock-out, no histone against 5 ug",
"rel": "eq",
"a": [
"f1",
"Figure 5b",
"C5:E5"
],
"b": [
"f1",
"Figure 5b",
"I5:K5"
],
"expect": [
3,
3
]
},
{
"label": "5 ug, wild type against knock-out",
"rel": "eq",
"a": [
"f1",
"Figure 5b",
"I4:J4"
],
"b": [
"f1",
"Figure 5b",
"L5:M5"
],
"expect": [
2,
2
]
}
]
},
"SD-0013": {
"doi": "10.1038/s41467-020-16074-2",
"files": {
"f1": {
"name": "41467_2020_16074_MOESM6_ESM.xlsx",
"url": "https://pmc-oa-opendata.s3.amazonaws.com/PMC7195480.1/41467_2020_16074_MOESM6_ESM.xlsx",
"sha256": "f9a028c84b4cc5e8f04d6bdd02b5f13c71a6df71f9de0b88b6e73addc0aca709"
}
},
"checks": [
{
"label": "Cells 76 to 94 without cyclosporin against cells 33 to 51 with it",
"rel": "eq",
"a": [
"f1",
"Supplem Fig 8",
"AA133:AE151"
],
"b": [
"f1",
"Supplem Fig 8",
"AA201:AE219"
],
"expect": [
95,
95
]
}
]
},
"SD-0021": {
"doi": "10.1038/s41586-021-04246-z",
"files": {
"f1": {
"name": "41586_2021_4246_MOESM12_ESM.xlsx",
"url": "https://pmc-oa-opendata.s3.amazonaws.com/PMC8770127.1/41586_2021_4246_MOESM12_ESM.xlsx",
"sha256": "3d3df63f3ec117eea25ad61e91ae0cd501432e57c32bf7e72d0bbe9b598a4e09"
}
},
"checks": [
{
"label": "Same dose, ratio 1.00889",
"rel": "ratio",
"a": [
"f1",
"Extended Figure 2d",
"J3:O8"
],
"b": [
"f1",
"Extended Figure 2d",
"P3:U8"
],
"k": 1.0088872,
"rtol": 0.0001,
"expect": [
36,
36
]
},
{
"label": "Four dose steps apart, ratio 1.00889",
"rel": "ratio",
"a": [
"f1",
"Extended Figure 2d",
"J13:O16"
],
"b": [
"f1",
"Extended Figure 2d",
"P9:U12"
],
"k": 1.0088872,
"rtol": 0.0001,
"expect": [
24,
24
]
}
]
},
"SD-0061": {
"doi": "10.1038/s41467-020-20723-x",
"files": {
"f1": {
"name": "41467_2020_20723_MOESM4_ESM.xlsx",
"url": "https://pmc-oa-opendata.s3.amazonaws.com/PMC7815730.1/41467_2020_20723_MOESM4_ESM.xlsx",
"sha256": "98aba2b2a82ed56aa7ec47a8ce62a058eebc24889a696b76586df26eafc79599"
}
},
"checks": [
{
"label": "Two groups on day 0",
"rel": "eq",
"a": [
"f1",
"Figure 5",
"D31:J31"
],
"b": [
"f1",
"Figure 5",
"B45:H45"
],
"expect": [
7,
7
]
},
{
"label": "Day-4 readings of row 18 found among all day-0 readings",
"rel": "pool",
"a": [
"f1",
"Figure 5",
"B18:K18"
],
"b": [
"f1",
"Figure 5",
"B17:K17,B24:K24,B31:K31,B38:K38,B45:K45,B52:K52,B59:K59"
],
"expect": [
10,
10
]
},
{
"label": "Day-4 readings of row 25 found among all day-0 readings",
"rel": "pool",
"a": [
"f1",
"Figure 5",
"B25:K25"
],
"b": [
"f1",
"Figure 5",
"B17:K17,B24:K24,B31:K31,B38:K38,B45:K45,B52:K52,B59:K59"
],
"expect": [
0,
10
]
},
{
"label": "Day-4 readings of row 32 found among all day-0 readings",
"rel": "pool",
"a": [
"f1",
"Figure 5",
"B32:K32"
],
"b": [
"f1",
"Figure 5",
"B17:K17,B24:K24,B31:K31,B38:K38,B45:K45,B52:K52,B59:K59"
],
"expect": [
0,
10
]
},
{
"label": "Day-4 readings of row 39 found among all day-0 readings",
"rel": "pool",
"a": [
"f1",
"Figure 5",
"B39:K39"
],
"b": [
"f1",
"Figure 5",
"B17:K17,B24:K24,B31:K31,B38:K38,B45:K45,B52:K52,B59:K59"
],
"expect": [
10,
10
]
},
{
"label": "Day-4 readings of row 46 found among all day-0 readings",
"rel": "pool",
"a": [
"f1",
"Figure 5",
"B46:K46"
],
"b": [
"f1",
"Figure 5",
"B17:K17,B24:K24,B31:K31,B38:K38,B45:K45,B52:K52,B59:K59"
],
"expect": [
0,
10
]
},
{
"label": "Day-4 readings of row 53 found among all day-0 readings",
"rel": "pool",
"a": [
"f1",
"Figure 5",
"B53:K53"
],
"b": [
"f1",
"Figure 5",
"B17:K17,B24:K24,B31:K31,B38:K38,B45:K45,B52:K52,B59:K59"
],
"expect": [
0,
10
]
},
{
"label": "Day-4 readings of row 60 found among all day-0 readings",
"rel": "pool",
"a": [
"f1",
"Figure 5",
"B60:K60"
],
"b": [
"f1",
"Figure 5",
"B17:K17,B24:K24,B31:K31,B38:K38,B45:K45,B52:K52,B59:K59"
],
"expect": [
10,
10
]
}
]
},
"SD-0009": {
"doi": "10.1038/s41467-020-16043-9",
"files": {
"f1": {
"name": "41467_2020_16043_MOESM2_ESM.xlsx",
"url": "https://pmc-oa-opendata.s3.amazonaws.com/PMC7200749.1/41467_2020_16043_MOESM2_ESM.xlsx",
"sha256": "a5a4e0f73ee5cd7c8248a9cbfa35521260d06a985d2e77d8f75a38a829ec6b7e"
}
},
"checks": [
{
"label": "Row 20, wild type against knock-out",
"rel": "eq",
"a": [
"f1",
"Sheet14",
"K20:O20"
],
"b": [
"f1",
"Sheet14",
"AB20:AF20"
],
"expect": [
5,
5
]
},
{
"label": "Row 21, wild type against knock-out",
"rel": "eq",
"a": [
"f1",
"Sheet14",
"K21:O21"
],
"b": [
"f1",
"Sheet14",
"AB21:AF21"
],
"expect": [
5,
5
]
},
{
"label": "Row 22, wild type against knock-out",
"rel": "eq",
"a": [
"f1",
"Sheet14",
"G22:K22"
],
"b": [
"f1",
"Sheet14",
"W22:AA22"
],
"expect": [
5,
5
]
}
]
},
"SD-0042": {
"doi": "10.1038/s41467-021-27452-9",
"files": {
"f1": {
"name": "41467_2021_27452_MOESM5_ESM.xlsx",
"url": "https://pmc-oa-opendata.s3.amazonaws.com/PMC8683481.1/41467_2021_27452_MOESM5_ESM.xlsx",
"sha256": "a1633b83f08e6d290aa08e899f419dab87b6705e89e7a2f1e7fec9507ee753a8"
}
},
"checks": [
{
"label": "Fig. 4g divided by Fig. 4f = 0.926588",
"rel": "ratio",
"a": [
"f1",
"Fig 4g",
"B3:M3"
],
"b": [
"f1",
"Fig 4f",
"B4:M4"
],
"k": 0.926588,
"rtol": 1e-06,
"expect": [
12,
12
]
},
{
"label": "LCN2, control readings, Fig. 4g divided by Fig. 4f = 0.99792",
"rel": "ratio",
"a": [
"f1",
"Fig 4g",
"B2:D2"
],
"b": [
"f1",
"Fig 4f",
"B3:D3"
],
"k": 0.99792,
"rtol": 1e-05,
"expect": [
3,
3
]
}
]
},
"SD-0273": {
"doi": "10.1038/s42255-024-00997-x",
"files": {
"f1": {
"name": "42255_2024_997_MOESM4_ESM.xlsx",
"url": "https://pmc-oa-opendata.s3.amazonaws.com/PMC10963276.1/42255_2024_997_MOESM4_ESM.xlsx",
"sha256": "437cafe5b8eb597e34b8465b17a51b3fa3c51843297cd84bc6afd0fa04051b8c"
},
"f2": {
"name": "42255_2024_997_MOESM8_ESM.xlsx",
"url": "https://pmc-oa-opendata.s3.amazonaws.com/PMC10963276.1/42255_2024_997_MOESM8_ESM.xlsx",
"sha256": "3772982925c0223deaaec395383a0cdb18fa2f79696f4378737f0aa954ddb5df"
}
},
"checks": [
{
"label": "Fig. 3e, control and trigonelline, ratio 1.1654 to four decimals",
"rel": "ratio",
"a": [
"f1",
"Figure 3",
"D59:E64"
],
"b": [
"f1",
"Figure 3",
"B59:C64"
],
"k": 1.165405,
"rtol": 5e-05,
"expect": [
12,
12
]
},
{
"label": "Extended Data Fig. 3c, NR, ratio 1.1654",
"rel": "ratio",
"a": [
"f2",
"Extended data Figure 3",
"E50:E55"
],
"b": [
"f2",
"Extended data Figure 3",
"C50:C55"
],
"k": 1.165405,
"rtol": 5e-06,
"expect": [
6,
6
]
}
]
},
"SD-0112": {
"doi": "10.1038/s41467-023-44412-7",
"files": {
"f1": {
"name": "41467_2023_44412_MOESM5_ESM.xlsx",
"url": "https://pmc-oa-opendata.s3.amazonaws.com/PMC10761718.1/41467_2023_44412_MOESM5_ESM.xlsx",
"sha256": "36f6f0bc55063313ca30ab5796fd99e36005748d3b260ceacc7802d0dc924e70"
}
},
"checks": [
{
"label": "DGAT1 against DGAT2, first serum",
"rel": "eq",
"a": [
"f1",
"Supplementary Fig. 5",
"B14:C16"
],
"b": [
"f1",
"Supplementary Fig. 5",
"J14:K16"
],
"expect": [
6,
6
]
},
{
"label": "DGAT1 against DGAT2, second serum",
"rel": "eq",
"a": [
"f1",
"Supplementary Fig. 5",
"E14:F16"
],
"b": [
"f1",
"Supplementary Fig. 5",
"M14:N16"
],
"expect": [
6,
6
]
}
]
},
"SD-0115": {
"doi": "10.1038/s41586-023-06726-w",
"files": {
"f1": {
"name": "41586_2023_6726_MOESM31_ESM.xlsx",
"url": "https://pmc-oa-opendata.s3.amazonaws.com/PMC10686833.1/41586_2023_6726_MOESM31_ESM.xlsx",
"sha256": "97c12bb65e15358dc0c13deee8eb2e42d4f92339da1d1713ebbb9b8a3ee62697"
}
},
"checks": [
{
"label": "Equal readings",
"rel": "eq",
"a": [
"f1",
"Extended_Data_8e",
"O5:Q8"
],
"b": [
"f1",
"Extended_Data_8e",
"X5:Z8"
],
"expect": [
8,
12
]
},
{
"label": "Higher by exactly 0.01",
"rel": "diff",
"a": [
"f1",
"Extended_Data_8e",
"O5:Q8"
],
"b": [
"f1",
"Extended_Data_8e",
"X5:Z8"
],
"d": 0.01,
"tol": 1e-07,
"expect": [
2,
12
]
},
{
"label": "Lower by exactly 0.01",
"rel": "diff",
"a": [
"f1",
"Extended_Data_8e",
"O5:Q8"
],
"b": [
"f1",
"Extended_Data_8e",
"X5:Z8"
],
"d": -0.01,
"tol": 1e-07,
"expect": [
2,
12
]
}
]
},
"SD-0117": {
"doi": "10.1038/s41467-021-23086-z",
"files": {
"f1": {
"name": "41467_2021_23086_MOESM4_ESM.xlsx",
"url": "https://pmc-oa-opendata.s3.amazonaws.com/PMC8119713.1/41467_2021_23086_MOESM4_ESM.xlsx",
"sha256": "5d73517e76163981ce1bcbd82175cec93fc1554d65048e75fb18bdc25c24f003"
}
},
"checks": [
{
"label": "Control against 2 Gy, five rows",
"rel": "eq",
"a": [
"f1",
"Fig 1, S1",
"G4:G8"
],
"b": [
"f1",
"Fig 1, S1",
"H4:H8"
],
"expect": [
5,
5
]
}
]
},
"SD-0126": {
"doi": "10.1038/s41586-023-05991-z",
"files": {
"f1": {
"name": "41586_2023_5991_MOESM10_ESM.xlsx",
"url": "https://pmc-oa-opendata.s3.amazonaws.com/PMC10307626.1/41586_2023_5991_MOESM10_ESM.xlsx",
"sha256": "9a2f26a0c3f7b676821e0d00c313ebb3b4a10f0452b65e26592433c466a575e9"
}
},
"checks": [
{
"label": "Second experiment, wild type against knock-out",
"rel": "eq",
"a": [
"f1",
"ED Fig 1d",
"Q11:S11"
],
"b": [
"f1",
"ED Fig 1d",
"Q12:S12"
],
"expect": [
3,
3
]
}
]
},
"SD-0125": {
"doi": "10.1038/s41586-023-06990-w",
"files": {
"f1": {
"name": "41586_2023_6990_MOESM7_ESM.xlsx",
"url": "https://pmc-oa-opendata.s3.amazonaws.com/PMC10881385.1/41586_2023_6990_MOESM7_ESM.xlsx",
"sha256": "1f643e12c813b4de61af14b3b9d1057161f2aad70cbf62553d66cee2b38b2369"
}
},
"checks": [
{
"label": "Vehicle",
"rel": "eq",
"a": [
"f1",
"Extended Data Figure 8b",
"A3:A8"
],
"b": [
"f1",
"Extended Data Figure 9b",
"A3:A8"
],
"expect": [
6,
6
]
},
{
"label": "Four treated groups, two of them exchanged",
"rel": "eq",
"a": [
"f1",
"Extended Data Figure 8b",
"B3:B5,C3:C5,D3:D5,E3:E5"
],
"b": [
"f1",
"Extended Data Figure 9b",
"B3:B5,D3:D5,C3:C5,E3:E5"
],
"expect": [
12,
12
]
}
]
},
"SD-0277": {
"doi": "10.1038/s41467-020-18626-y",
"files": {
"f1": {
"name": "41467_2020_18626_MOESM4_ESM.xlsx",
"url": "https://pmc-oa-opendata.s3.amazonaws.com/PMC7527506.1/41467_2020_18626_MOESM4_ESM.xlsx",
"sha256": "b4bd2edbf5c39a75e7fe8e2624782b8e6ef921bb85e2c88835403ecd0c386d50"
}
},
"checks": [
{
"label": "Differences 0, 0, 0, 0, 0, 100, 0, 0, 0, 50",
"rel": "diff",
"a": [
"f1",
"Fig. 6c",
"O9:O18"
],
"b": [
"f1",
"Fig. 6c",
"G28:G37"
],
"d": [
0,
0,
0,
0,
0,
100,
0,
0,
0,
50
],
"tol": 1e-06,
"expect": [
10,
10
]
}
]
},
"SD-0130": {
"doi": "10.1038/s43018-022-00456-0",
"files": {
"f1": {
"name": "43018_2022_456_MOESM14_ESM.xlsx",
"url": "https://pmc-oa-opendata.s3.amazonaws.com/PMC9701141.1/43018_2022_456_MOESM14_ESM.xlsx",
"sha256": "723d398974859eb324dd14c6e7a8f522d03a8c3b515593ef0c800145f2ab53bb"
}
},
"checks": [
{
"label": "Left against right, day 24",
"rel": "eq",
"a": [
"f1",
"Extended Fig 4e",
"B3:B9"
],
"b": [
"f1",
"Extended Fig 4e",
"C3:C9"
],
"expect": [
6,
7
]
}
]
},
"SD-0132": {
"doi": "10.1038/s41467-022-34676-w",
"files": {
"f1": {
"name": "41467_2022_34676_MOESM4_ESM.xlsx",
"url": "https://pmc-oa-opendata.s3.amazonaws.com/PMC9668826.1/41467_2022_34676_MOESM4_ESM.xlsx",
"sha256": "81a1584416e79aabcea5b834b167640dc30cf8067427a477bc2ccfcca07af679"
}
},
"checks": [
{
"label": "Day 9, anti-CD4 against control and anti-CD8",
"rel": "eq",
"a": [
"f1",
"Fig 3M",
"L3:P3"
],
"b": [
"f1",
"Fig 3M",
"E3:I3"
],
"expect": [
5,
5
]
}
]
},
"SD-0128": {
"doi": "10.1038/s41586-020-2712-z",
"files": {
"f1": {
"name": "41586_2020_2712_MOESM23_ESM.xlsx",
"url": "https://pmc-oa-opendata.s3.amazonaws.com/PMC7480005.1/41586_2020_2712_MOESM23_ESM.xlsx",
"sha256": "d9a64a15d76d0be60c05de37b5ef19bf667a8348b042d4dd4b599309e57da715"
}
},
"checks": [
{
"label": "Without against with control endothelial cells",
"rel": "eq",
"a": [
"f1",
"Ext. Fig. 8g",
"K13:K16"
],
"b": [
"f1",
"Ext. Fig. 8g",
"L13:L16"
],
"expect": [
4,
4
]
}
]
},
"SD-0063": {
"doi": "10.1038/s41586-022-05385-7",
"files": {
"f1": {
"name": "41586_2022_5385_MOESM16_ESM.xlsx",
"url": "https://pmc-oa-opendata.s3.amazonaws.com/PMC9668750.1/41586_2022_5385_MOESM16_ESM.xlsx",
"sha256": "b4043502fda84960b29f7aaf1c632afa8ce743b224c3292b972215a00ee8ba87"
}
},
"checks": [
{
"label": "Stimulation on against off, 19 steps, two scores",
"rel": "eq",
"a": [
"f1",
"ExtDataFigure15d",
"C91:D109"
],
"b": [
"f1",
"ExtDataFigure15d",
"C251:D269"
],
"expect": [
38,
38
]
}
]
},
"SD-0019": {
"doi": "10.1038/s41467-019-12888-x",
"files": {
"f1": {
"name": "41467_2019_12888_MOESM3_ESM.xlsx",
"url": "https://pmc-oa-opendata.s3.amazonaws.com/PMC6803708.1/41467_2019_12888_MOESM3_ESM.xlsx",
"sha256": "2c9663bfe15e6d94fd398fd9faad0475559db5c694582f8359147bbb126e1d6a"
}
},
"checks": [
{
"label": "Four control mice against four gemcitabine mice, three days",
"rel": "eq",
"a": [
"f1",
"FIGURE 4",
"C27:F29"
],
"b": [
"f1",
"FIGURE 4",
"I27:L29"
],
"tol": 0.0101,
"expect": [
12,
12
]
},
{
"label": "Combined-treatment readings found among the controls, three days",
"rel": "in",
"a": [
"f1",
"FIGURE 4",
"W27:AD29"
],
"b": [
"f1",
"FIGURE 4",
"C27:F29"
],
"expect": [
0,
24
]
}
]
}
}''')

REL = 1e-9  # two numbers count as equal if they agree to about nine digits


# ---------------------------------------------------------------- reading files
def fetch(f, cache):
    path = os.path.join(cache, f['sha256'][:16] + '_' + f['name'])
    if os.path.exists(path):
        data = open(path, 'rb').read()
    else:
        req = urllib.request.Request(f['url'], headers={'User-Agent': 'python-urllib source-data-check'})
        with urllib.request.urlopen(req, timeout=120) as r:
            data = r.read()
        with open(path, 'wb') as h:
            h.write(data)
    return data, hashlib.sha256(data).hexdigest() == f['sha256']


def read_xls(data):
    """Numbers of an old .xls workbook (BIFF8), standard library only."""
    u32 = lambda b, o: struct.unpack_from('<I', b, o)[0]
    size = 1 << struct.unpack_from('<H', data, 30)[0]
    sec = lambda n: data[(n + 1) * size:(n + 2) * size]
    difat = [x for x in struct.unpack_from('<109I', data, 76) if x < 0xFFFFFFFA]
    nxt = u32(data, 68)
    while nxt < 0xFFFFFFFA:
        ids = struct.unpack('<%dI' % (size // 4), sec(nxt))
        difat += [x for x in ids[:-1] if x < 0xFFFFFFFA]
        nxt = ids[-1]
    fat = [x for n in difat for x in struct.unpack('<%dI' % (size // 4), sec(n))]

    def chain(n):
        out = []
        while n < 0xFFFFFFFA:
            out.append(sec(n))
            n = fat[n]
        return b''.join(out)

    directory, book = chain(u32(data, 48)), None
    for o in range(0, len(directory), 128):
        name = directory[o:o + max(0, struct.unpack_from('<H', directory, o + 64)[0] - 2)].decode('utf-16-le')
        if name in ('Workbook', 'Book'):
            book = chain(u32(directory, o + 116))[:u32(directory, o + 120)]

    def rk(v):
        x = float(struct.unpack('<i', struct.pack('<I', v))[0] >> 2) if v & 2 else \
            struct.unpack('<d', struct.pack('<II', 0, v & 0xFFFFFFFC))[0]
        return x / 100 if v & 1 else x

    def records(o):
        while o + 4 <= len(book):
            t, n = struct.unpack_from('<HH', book, o)
            yield t, book[o + 4:o + 4 + n]
            o += 4 + n

    sheets = {}
    for t, b in records(0):
        if t == 0x0A:
            break
        if t == 0x85:
            n = b[6]
            name = b[8:8 + 2 * n].decode('utf-16-le') if b[7] & 1 else b[8:8 + n].decode('latin-1')
            cells, depth = {}, 0
            for t2, c in records(u32(b, 0)):
                if t2 == 0x809:
                    depth += 1
                elif t2 == 0x0A:
                    depth -= 1
                    if depth == 0:
                        break
                elif depth != 1:
                    continue
                elif t2 == 0x203:
                    r, k = struct.unpack_from('<HH', c)
                    cells[r + 1, k + 1] = struct.unpack_from('<d', c, 6)[0]
                elif t2 == 0x27E:
                    r, k = struct.unpack_from('<HH', c)
                    cells[r + 1, k + 1] = rk(u32(c, 6))
                elif t2 == 0xBD:
                    r, k = struct.unpack_from('<HH', c)
                    for i in range((len(c) - 6) // 6):
                        cells[r + 1, k + 1 + i] = rk(u32(c, 6 + 6 * i))
                elif t2 == 0x06 and c[12:14] != b'\xff\xff':
                    r, k = struct.unpack_from('<HH', c)
                    cells[r + 1, k + 1] = struct.unpack_from('<d', c, 6)[0]
            sheets[name] = cells
    return lambda sheet, r, k: sheets[sheet].get((r, k))


def open_book(f, data):
    if f.get('member'):
        with zipfile.ZipFile(io.BytesIO(data)) as z:
            hits = [n for n in z.namelist()
                    if n.split('/')[-1] == f['member'] and not n.startswith('__MACOSX')]
            data = z.read(hits[0])
    if data[:4] == b'\xd0\xcf\x11\xe0':
        return read_xls(data)
    import openpyxl
    wb = openpyxl.load_workbook(io.BytesIO(data), data_only=True)
    return lambda sheet, r, k: wb[sheet].cell(r, k).value


# ------------------------------------------------------------- reading ranges
def col(s):
    n = 0
    for ch in s:
        n = n * 26 + ord(ch) - 64
    return n


def letters(n):
    s = ''
    while n:
        n, r = divmod(n - 1, 26)
        s = chr(65 + r) + s
    return s


def cells(ranges):
    for part in ranges.split(','):
        m = re.fullmatch(r'([A-Z]+)(\d+)(?::([A-Z]+)(\d+))?', part.strip())
        c1, r1 = col(m[1]), int(m[2])
        c2, r2 = (col(m[3]), int(m[4])) if m[3] else (c1, r1)
        for r in range(r1, r2 + 1):
            for c in range(c1, c2 + 1):
                yield r, c


def number(v):
    if isinstance(v, bool) or v is None:
        return None
    try:
        return float(v)
    except (TypeError, ValueError):
        return None


# ------------------------------------------------------------------ comparing
def same(x, y, tol=0.0):
    return abs(x - y) <= max(tol, REL * max(abs(x), abs(y)))


def compare(a, b, c):
    """Yield (cell A, value A, cell B, value B, match) for one check.

    rel = eq     A equals B                       diff   A minus B equals the listed amounts
          ratio  A divided by B is the constant   tens   A minus B is an exact non-zero multiple
          in     A occurs in block B (each cell of B used once)
          pool   A occurs in block B              steps  same change over `lag` cells in A and B
          below  A is smaller than `x`           mean   A is the average of two or more cells: B lists all
          again  A repeats an earlier cell of A          first cells, then all second cells, and so on
    """
    rel, tol = c['rel'], c.get('tol', 0.0)
    if rel in ('in', 'pool'):
        left = [(n, v) for n, v in b if v is not None]
        for n, v in a:
            if v is None:
                continue
            hit = next((t for t in left if same(v, t[1], tol)), None)
            if hit and rel == 'in':
                left.remove(hit)
            yield n, v, hit[0] if hit else '', hit[1] if hit else None, bool(hit)
        return
    if rel == 'below':
        for n, v in a:
            if v is not None:
                yield n, v, '', None, v < c['x']
        return
    if rel == 'again':
        seen = []
        for n, v in a:
            if v is not None:
                yield n, v, '', None, any(same(v, s, tol) for s in seen)
                seen.append(v)
        return
    if rel == 'mean':
        k = len(a)
        if len(b) < 2 * k or len(b) % k:
            raise ValueError('blocks differ in size')
        for i, (n, v) in enumerate(a):
            part = b[i::k]
            if v is not None and all(x is not None for _, x in part):
                m = sum(x for _, x in part) / len(part)
                yield n, v, ' and '.join(x for x, _ in part), m, abs(v - m) <= tol
        return
    if rel == 'steps':
        k = c['lag']
        for i in range(len(a) - k):
            p, q = a[i + k][1] - a[i][1], b[i + k][1] - b[i][1]
            yield a[i][0] + ' to ' + a[i + k][0], p, b[i][0] + ' to ' + b[i + k][0], q, abs(p - q) <= 1e-6
        return
    if len(a) != len(b):
        raise ValueError('blocks differ in size')
    for i, ((na, x), (nb, y)) in enumerate(zip(a, b)):
        if x is None or y is None:
            continue
        if rel == 'eq':
            ok = same(x, y, tol)
        elif rel == 'ratio':
            ok = y != 0 and abs(x / y / c['k'] - 1) <= c.get('rtol', 1e-5)
        elif rel == 'diff':
            d = c['d'][i] if isinstance(c['d'], list) else c['d']
            ok = abs(x - y - d) <= c.get('tol', 1e-4)
        elif rel == 'tens':
            q = (x - y) / c['x']
            ok = round(q) != 0 and abs(q - round(q)) * c['x'] <= c.get('tol', 1e-6)
        yield na, x, nb, y, ok


def run(code, cache, csvdir=None, quiet=False):
    case = CASES[code]
    say = (lambda *a: None) if quiet else print
    say('%s  doi:%s' % (code, case['doi']))
    good, books, rows = True, {}, []
    for key, f in case['files'].items():
        data, ok = fetch(f, cache)
        good &= ok
        say('  file %s: SHA-256 %s' % (f['name'], 'matches the record' if ok else 'DIFFERS FROM THE RECORD'))
        books[key] = open_book(f, data)
    for c in case['checks']:
        sides = []
        for s in ('a', 'b'):
            if s in c:
                key, sheet, rng = c[s]
                sides.append([(letters(k) + str(r), number(books[key](sheet, r, k))) for r, k in cells(rng)])
            else:
                sides.append([])
        pairs = list(compare(sides[0], sides[1], c))
        got = [sum(p[4] for p in pairs), len(pairs)]
        ok = got == c['expect']
        good &= ok
        say('\n  %s' % c['label'])
        say('    %d of %d%s' % (got[0], got[1], '' if ok else '   (the page states %d of %d)' % tuple(c['expect'])))
        for p in pairs[:12]:
            say('      %-14s %-20s %-14s %-20s %s' % (
                p[0], repr(p[1]), p[2], '' if p[3] is None else repr(p[3]), 'match' if p[4] else '-'))
        if len(pairs) > 12:
            say('      ... %d more (use --csv to write all)' % (len(pairs) - 12))
        fa, fb = c['a'], c.get('b', ['', '', ''])
        for p in pairs:
            both = p[3] is not None
            rows.append([c['label'], case['files'][fa[0]]['name'], fa[1], p[0], repr(p[1]),
                         case['files'][fb[0]]['name'] if both else '', fb[1] if both else '', p[2],
                         repr(p[3]) if both else '',
                         '%.10g' % (p[1] - p[3]) if both else '',
                         '%.10g' % (p[1] / p[3]) if both and p[3] else '', 'yes' if p[4] else 'no'])
    if csvdir:
        os.makedirs(csvdir, exist_ok=True)
        with open(os.path.join(csvdir, code + '.csv'), 'w', newline='', encoding='utf-8') as h:
            w = csv.writer(h)
            w.writerow(['check', 'file A', 'sheet A', 'cell A', 'value A', 'file B', 'sheet B', 'cell B',
                        'value B', 'A minus B', 'A divided by B', 'match'])
            w.writerows(rows)
    print('%s%s: %s' % ('' if quiet else '\n', code, 'REPRODUCED' if good else 'NOT REPRODUCED'))
    return good


def main():
    p = argparse.ArgumentParser(description='Check a case against the article\'s own source-data file.')
    p.add_argument('code', nargs='*')
    p.add_argument('--all', action='store_true')
    p.add_argument('--list', action='store_true')
    p.add_argument('--csv', metavar='DIR')
    p.add_argument('--keep', metavar='DIR', help='keep downloaded files here and reuse them')
    p.add_argument('--quiet', action='store_true', help='print only the result line')
    a = p.parse_args()
    if a.list:
        for k, v in CASES.items():
            print(k, v['doi'])
        return 0
    codes = list(CASES) if a.all else [c.upper() for c in a.code]
    if not codes:
        p.error('give a case code, --list or --all')
    bad = 0
    with tempfile.TemporaryDirectory() as tmp:
        cache = a.keep or tmp
        os.makedirs(cache, exist_ok=True)
        for c in codes:
            if c not in CASES:
                print(c + ': no such case')
                bad += 1
                continue
            try:
                bad += not run(c, cache, a.csv, a.quiet)
            except Exception as e:
                print('%s: NOT REPRODUCED (%s: %s)' % (c, type(e).__name__, e))
                bad += 1
    return 1 if bad else 0


if __name__ == '__main__':
    sys.exit(main())
