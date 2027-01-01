# elixcee-mcp and excel-mcp-server

Measured on 2027-01-01 with `compat/mcp-bench/bench.py`: elixcee-mcp (main,
release build) against [haris-musa/excel-mcp-server](https://github.com/haris-musa/excel-mcp-server)
2.6.6 from PyPI, over stdio, on a 4-CPU Linux x86_64 cloud machine. One run of
each task, a new server per task; memory is the server process's peak.

| Task | elixcee-mcp | excel-mcp-server |
| --- | --- | --- |
| Write 2,000 rows with a formula column | 0.023 s, 14 MB, 235 chars | 0.338 s, 103 MB, 78 chars |
| Totals by region over 100,000 rows | 0.080 s, 51 MB, 334 chars | 4.747 s, 142 MB, 219 chars |
| Read all 100,000 rows, page by page | 0.252 s, 51 MB, 2,605,183 chars | 108.742 s, 122 MB, 2,604,355 chars |
| Write, style and chart a small table | 0.004 s, 9 MB, 325 chars | 0.048 s, 93 MB, 159 chars |
| Read a legacy .xls | 0.001 s, 6 MB, 192 chars | fails (cannot open .xls) |
| Run a VBA macro | 0.002 s, 8 MB, 9,297 chars | no such tool |
| Tool definitions sent to the assistant | 38 tools, 33,334 chars | 46 tools, 73,710 chars |

## Reading the numbers

- excel-mcp-server works on the file path on every call, loading and saving the
  workbook each time. elixcee-mcp keeps the workbook open in memory until
  `save_workbook`. That is most of the difference in paged reading.
- Totals: excel-mcp-server has no aggregate tool, so the task builds a PivotTable
  on a copy and reads it. Its answer is a little shorter than elixcee's.
- Its replies to writes are shorter than elixcee's. `run_vba` lists up to 200
  changed cells, which is why that reply is long.
- The charts, styles and PivotTables were not opened in Microsoft Excel.

## What excel-mcp-server has that elixcee-mcp does not

PivotTables with column and filter fields, slicers and timelines, more chart types (waterfall,
histogram, treemap, ...), streamable HTTP transport, and a `uvx` install that is
already published.

## What elixcee-mcp has that it does not

Running VBA, opening `.xls`, `.xlsb`, `.ods` and other formats, grouped totals
without building anything in the file, and pictures returned to the assistant.
