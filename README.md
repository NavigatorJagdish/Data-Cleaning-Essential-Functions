# Excel Data Cleaning and Essential Functions

An eight-part Excel workbook covering sorting, dirty text, field validation and date handling.

## Assignment files

- [Data Cleaning & Essential.xlsx](Data%20Cleaning%20%26%20Essential.xlsx)

## Work through the examples

1. In Q2, sort the full data range by Department ascending, then Salary descending. Keep the header row outside the sort.
2. In Q5, test cell I30 with 1, 10, 0, 11 and 1.5. The workbook uses a whole number rule from 1 to 10 and allows blanks.
3. In Q6 and Q7, compare LEFT, RIGHT, MID, LEN, CONCAT and TEXTJOIN results. To inspect whitespace, paste the raw value into a separate cell and compare LEN before and after TRIM.
4. In Q8, compare TODAY and NOW. TODAY returns a date and NOW includes a time. Format the cells accordingly.

A matching assignment is available in [DATA-CLEANING-ESSENTIAL](https://github.com/NavigatorJagdish/DATA-CLEANING-ESSENTIAL).

## Verify the results

Q5 applies validation to I30:I38. The Q6 workbook examples include Excel, xlsx and Tips. The date outputs in Q8 follow the date and time when Excel recalculates.

Use the Python check to inspect the workbook from the command line.

~~~sh
python -m pip install -r requirements.txt
python check_workbook.py
~~~
