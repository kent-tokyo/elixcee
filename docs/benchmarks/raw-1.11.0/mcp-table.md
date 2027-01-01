| Task | elixcee-mcp | excel-mcp-server |
| --- | --- | --- |
| Write 2,000 rows with a formula column | 0.022 s (0.019-0.023), 14 MB, 3,920 chars | 0.145 s (0.144-0.146), 105 MB, 78 chars |
| Totals by region over 100,000 rows | 0.032 s (0.031-0.033), 68 MB, 354 chars | 2.674 s (2.667-2.760), 149 MB, 219 chars |
| Read all 100,000 rows, page by page | 0.097 s (0.096-0.100), 72 MB, 2,605,203 chars | 61.236 s (60.824-61.945), 146 MB, 2,604,355 chars |
| Write, style and chart a small table | 0.006 s (0.006-0.011), 7 MB, 2,224 chars | 0.020 s (0.020-0.021), 96 MB, 159 chars |
| Read a legacy .xls | 0.000 s (0.000-0.001), 4 MB, 212 chars | fails: read_range: {'jsonrpc': '2.0', 'id': 2, 'result': {'content': [{'text': "Error executing t |
| Run a VBA macro | 0.002 s (0.002-0.005), 6 MB, 23,905 chars | no such tool |
| Tool definitions sent to the assistant | 38 tools, 33,334 chars | 46 tools, 73,710 chars |
