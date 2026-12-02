# COUNTER TR_J3 Merger

I wrote this Python script when I had to put together a year of journal usage after a platform change. One platform supplied the January–April report and the other supplied May–December. I wanted to open one spreadsheet, find a journal and see all twelve months on the same row for each access type and metric.

[merge_trj3.py](./merge_trj3.py) merges two consecutive COUNTER Release 5 **Journal Usage by Access Type** (TR_J3) Excel reports. The reporting period comes from the month columns, so the same script works for periods shorter than a year.

## How the merge works

Rows match on three fields: `Title`, `Access_Type` and `Metric_Type`. For example, suppose Journal A has the following usage under `Controlled` and `Total_Item_Requests`, with zero requests in the other months:

| Report | January | November | Reporting period total |
| --- | ---: | ---: | ---: |
| Platform A · January–April | 5 | — | 5 |
| Platform B · May–December | — | 3 | 3 |
| **Merged · January–December** | **5** | **3** | **8** |

A dash means the month falls outside that source report. The output contains a column for every month in the combined period. If Journal A also has a row for `Unique_Item_Requests`, that metric keeps its own row.

Journal titles must match exactly across exports. Different platform names and identifiers are kept together in their respective cells, separated by ` | `. If a journal appears in only one report, its months in the other period are filled with zero.

## Setup and usage

Download [merge_trj3.py](./merge_trj3.py) and open a terminal in the folder where you want to save the result. On Windows, install the Excel dependencies and start the script:

```powershell
py -m pip install pandas openpyxl
py merge_trj3.py
```

On macOS or Linux, use `python3` in place of `py`. Paste one file path at each prompt. Windows paths copied with surrounding double quotes work too.

```text
First TR_J3 Excel file: "C:\Reports\TR_J3_Jan_Apr.xlsx"
Second TR_J3 Excel file: "C:\Reports\TR_J3_May_Dec.xlsx"
Saved in the current folder: TR_J3_2023-01_2023-12_merged.xlsx
```

The output workbook has a `TR_J3` sheet with the twelve COUNTER header fields, a blank row and the column headings on row 14. The script updates `Reporting_Period`, `Created` and `Created_By` for the merged file. If the output filename already exists, move or rename it before running the script again.

## Input requirements

- Use two Release 5 TR_J3 `.xlsx` exports for the same institution, with the report on the first worksheet and the original column order. Month headers must be Excel dates on the first day of each month.
- Together, the month columns must cover one continuous period. An overlapping or missing month stops the merge.
- Each title, access type and metric combination must occur at most once per input. The script checks that the monthly counts add up to the reporting period total in every input and output row.
- The reports must agree on metrics, filters and attributes. Their order within the header can differ. A missing institution name or ID can be filled from the other report.
