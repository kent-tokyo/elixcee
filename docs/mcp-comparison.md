# elixcee-mcp and excel-mcp-server

Measured on 2027-01-02 with `compat/mcp-bench/bench.py --repeat 10`: elixcee-mcp
0.1.15 (release build) against [haris-musa/excel-mcp-server](https://github.com/haris-musa/excel-mcp-server)
2.6.6 from PyPI, over stdio, on an Apple M4. Each cell gives the median time of 10
runs, the highest peak memory of the server process and the characters of tool
output in one run. Every run starts a new server, and the two servers alternate.
[All samples](benchmarks/raw-1.11.0/mcp.json)

| Task | elixcee-mcp | excel-mcp-server |
| --- | --- | --- |
| Write 2,000 rows with a formula column | 0.022 s, 14 MB, 3,920 chars | 0.145 s, 105 MB, 78 chars |
| Totals by region over 100,000 rows | 0.032 s, 68 MB, 354 chars | 2.674 s, 149 MB, 219 chars |
| Read all 100,000 rows, page by page | 0.097 s, 72 MB, 2,605,203 chars | 61.236 s, 146 MB, 2,604,355 chars |
| Write, style and chart a small table | 0.006 s, 7 MB, 2,224 chars | 0.020 s, 96 MB, 159 chars |
| Read a legacy .xls | 0.0003 s, 4 MB, 212 chars | fails (cannot open .xls) |
| Run a VBA macro | 0.002 s, 6 MB, 23,905 chars | no such tool |
| Tool definitions sent to the assistant | 38 tools, 33,334 chars | 46 tools, 73,710 chars |

## Reading the numbers

- excel-mcp-server works on the file path on every call, loading and saving the
  workbook each time. elixcee-mcp keeps the workbook open in memory until
  `save_workbook`. That is most of the difference in paged reading.
- Totals: excel-mcp-server has no aggregate tool, so the task builds a PivotTable
  on a copy and reads it. Its answer is a little shorter than elixcee's.
- Its replies to writes are much shorter than elixcee's: 78 characters against
  3,920 for 2,000 rows. `write_range` and `run_vba` list what changed, including
  formulas and formats, and `run_vba` lists up to 200 cells.
- The charts, styles and PivotTables were not opened in Microsoft Excel.

## What excel-mcp-server has that elixcee-mcp does not

PivotTables with column and filter fields, slicers and timelines, more chart types (waterfall,
histogram, treemap, ...), and streamable HTTP transport.

## What elixcee-mcp has that it does not

Running VBA, opening `.xls`, `.xlsb`, `.ods` and other formats, grouped totals
without building anything in the file, and pictures returned to the assistant.
