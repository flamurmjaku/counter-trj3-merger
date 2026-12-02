"""Merge two consecutive COUNTER Release 5 TR_J3 Excel reports."""
import pandas as pd

# Paste the two file paths when prompted. Quoted Windows paths work too.
file1 = input("First TR_J3 Excel file: ").strip().strip('"')
file2 = input("Second TR_J3 Excel file: ").strip().strip('"')

# Row 14 contains the column names, including the months as Excel dates.
df1 = pd.read_excel(file1, header=13, dtype=object, keep_default_na=False)
df2 = pd.read_excel(file2, header=13, dtype=object, keep_default_na=False)
header1 = pd.read_excel(file1, header=None, nrows=12, index_col=0, keep_default_na=False)[1]
header2 = pd.read_excel(file2, header=None, nrows=12, index_col=0, keep_default_na=False)[1]

keys = ["Title", "Access_Type", "Metric_Type"]
metadata = ["Publisher", "Publisher_ID", "Platform", "DOI", "Proprietary_ID",
            "Print_ISSN", "Online_ISSN", "URI"]
total = "Reporting_Period_Total"

# Check each export before combining its counts with the other period.
for df, header in [(df1, header1), (df2, header2)]:
    if header["Report_ID"] != "TR_J3" or str(header["Release"]) != "5":
        raise ValueError("Both files must be COUNTER Release 5 TR_J3 reports.")
    if df.duplicated(keys).any() or df[keys].eq("").any().any():
        raise ValueError("A report contains a duplicate or incomplete title/access/metric key.")
    counts = df.columns[11:]
    df[counts] = df[counts].replace("", 0).apply(pd.to_numeric)
    if not df[counts[1:]].sum(axis=1).eq(df[total]).all():
        raise ValueError("A source period total differs from its monthly counts.")

months = sorted([*df1.columns[12:], *df2.columns[12:]])
expected_months = pd.date_range(months[0], months[-1], freq="MS")
if list(expected_months) != months:
    raise ValueError("The month columns must be consecutive, without gaps or overlaps.")

# Stack both periods. Platform changes do not split a journal into two rows.
merged_df = pd.concat([df1, df2], ignore_index=True)

# Keep distinct identifiers and platform names in the order they appear.
def distinct_values(values):
    return " | ".join(values.dropna().replace("", pd.NA).dropna().astype(str).unique())

# Add the period totals. Each month has a value from only one source.
aggregation = dict.fromkeys(metadata, distinct_values)
aggregation[total] = "sum"
aggregation.update(dict.fromkeys(months, "first"))
summary_df = merged_df.groupby(keys, as_index=False).agg(aggregation)
summary_df[months] = summary_df[months].fillna(0)
summary_df = summary_df[[*df1.columns[:12], *months]]
if not summary_df[months].sum(axis=1).eq(summary_df[total]).all():
    raise ValueError("A merged total differs from its monthly counts.")

# Keep the original header fields. Vendors may list the same filters in a different order.
header = header1.copy()
for field in ["Metric_Types", "Report_Filters", "Report_Attributes"]:
    if set(map(str.strip, header1[field].split(";"))) != set(map(str.strip, header2[field].split(";"))):
        raise ValueError(f"The reports differ in {field}.")
for field in ["Institution_Name", "Institution_ID"]:
    if header1[field] and header2[field] and header1[field] != header2[field]:
        raise ValueError(f"The reports differ in {field}.")
    header[field] = header1[field] or header2[field]
header["Exceptions"] = "; ".join(dict.fromkeys(filter(None, [header1["Exceptions"], header2["Exceptions"]])))
end = months[-1] + pd.offsets.MonthEnd(0)
header["Reporting_Period"] = f"Begin_Date={months[0]:%Y-%m-%d}; End_Date={end:%Y-%m-%d}"
header["Created"] = pd.Timestamp.now(tz="UTC").strftime("%Y-%m-%dT%H:%M:%SZ")
header["Created_By"] = "counter-trj3-merger"

# Write the COUNTER header above the table. Exclusive creation protects existing files.
output = f"TR_J3_{months[0]:%Y-%m}_{end:%Y-%m}_merged.xlsx"
with open(output, "xb") as target, pd.ExcelWriter(target, engine="openpyxl") as writer:
    header.to_excel(writer, sheet_name="TR_J3", header=False)
    summary_df.to_excel(writer, sheet_name="TR_J3", startrow=13, index=False)
    for cell in writer.sheets["TR_J3"][14][12:]:
        cell.number_format = "mmm-yy"
print(f"Saved in the current folder: {output}")
