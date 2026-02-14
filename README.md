# bi_scraper

Extract data lineage information from Power BI template (`.pbit`) files into a multi-sheet Excel workbook.

## Usage

```
python bi_scraper.py <path_to.pbit>
```

Output is saved as `<filename>_output.xlsx` in the same directory as the input file.

## Output Sheets

| Sheet | Description |
|-------|-------------|
| **Sources** | Tables and their Power Query (M code) expressions |
| **Relationships** | Table relationships with cardinality and cross-filtering |
| **Columns** | All columns per table, with calculated column detection |
| **Measures** | DAX measures and their expressions |
| **Visuals** | Fields used by each visual on each page |
| **Pages** | Page listing with ordinal and display name |
| **Expressions** | Model-level Power Query parameters (if any) |

## Requirements

- Python 3.8+
- pandas
- openpyxl
