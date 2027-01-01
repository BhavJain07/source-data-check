# Source Data Check

Many journals publish the spreadsheets behind their figures. This project lists articles whose own source-data file contains repeated or arithmetically related readings listed for different samples, conditions or measurements. Each case gives the file, the cells and a formula, so anyone can check it in about two minutes.

**A repeat in a file says nothing about any person.** We do not know how any repeat arose, and the files cannot show which copy is the original. A slip in preparing the file is possible, and the original records would settle it.

## What is here

| Path | What |
|---|---|
| `index.html`, `cases/`, `case/<code>/` | The site: plain HTML and CSS, no trackers, nothing loaded from elsewhere |
| `cases.json` | Every case as data. The pages are generated from it |
| `evidence/<code>.csv` | The compared cells, side by side |
| `verify.py` | Downloads the file, checks its SHA-256 and prints the matching cells and counts |

```
pip install openpyxl
python verify.py --list
python verify.py CODE
```

## How the cases were found

A program scanned the files. Both readings of each case were done by AI agents (Claude, made by Anthropic) working under my direction, and a separate script rechecked the cells. No other person has independently reviewed the cases.

We ranked 12,000 articles from 35 journals in Europe PMC, published from 2018 onward, by citations. Most are biomedical or life-science articles. 4,635 had spreadsheets in the open-access store, and we scanned them. 1,404 reached the reading list. A first reading flagged 76 cases, and a second, separate reading confirmed 64 articles. 49 are shown: 23 bear on a main conclusion of the article and 26 on a secondary, supporting or side result. Nine weak cases are left out. The other six are still being checked, and those that hold will be added.

## Limits

- The two readings by AI agents are not peer review. The error rate of the final grade is not measured.
- The scan found 72% of planted copies, and 64% of those with 3 or 4 digits. It misses cases.
- Of 300 articles with shuffled real data, 21 (7%) still reached the reading list, so being listed means nothing until an article has been read.
- About 920 articles on the reading list were never opened.
- We have not asked the authors of any case. For 28 of the 49 cases the journal has not been notified either; their pages say so. Twelve pages also list further repeats that were found after the journals were notified on 29 December 2026.
- Comparisons with the published figures were made partly by looking at the images, not by measuring them.
- Highly cited articles with spreadsheets are not a random sample. The counts are not a rate for a field or a journal.
- Other public projects do similar checks on more articles. Each page links to their entry if we found one.

## Corrections

If you know an ordinary explanation or find an error, please write to bhavjain7@gmail.com. Replies are posted with permission. A case with an ordinary explanation is marked as resolved and stays on the site.

Bhav Jain, independent researcher, ORCID 0009-0003-1785-642X
