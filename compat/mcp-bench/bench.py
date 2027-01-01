#!/usr/bin/env python3
"""Run the same spreadsheet tasks through two MCP servers and compare them.

    python bench.py --elixcee ../../target/release/elixcee-mcp \
        --other /path/to/venv/bin/excel-mcp-server --work /tmp/mcp-bench

`--other` is haris-musa/excel-mcp-server; openpyxl is needed to make the input
workbook. Each task starts a new server, and `--repeat` alternates the two
servers. Reported per task: median wall time, the server's peak memory (VmHWM on
Linux, ru_maxrss on macOS) and the characters of tool output the assistant would
have to read. `--json` keeps every sample.
"""

import argparse
import json
import os
import platform
import shutil
import statistics
import subprocess
import sys
import time

ROWS = 100_000


class Server:
    def __init__(self, command):
        # A bare environment: the third-party server sees no credentials.
        env = {"PATH": "/usr/bin:/bin", "HOME": os.path.dirname(command[-1]) or "/tmp"}
        self.proc = subprocess.Popen(
            command, stdin=subprocess.PIPE, stdout=subprocess.PIPE,
            stderr=subprocess.DEVNULL, text=True, env=env)
        self.next_id = 0
        self.chars = 0
        self.rpc("initialize", {"protocolVersion": "2025-06-18", "capabilities": {},
                                "clientInfo": {"name": "bench", "version": "1"}})
        self.proc.stdin.write('{"jsonrpc":"2.0","method":"notifications/initialized"}\n')

    def rpc(self, method, params):
        self.next_id += 1
        self.proc.stdin.write(json.dumps(
            {"jsonrpc": "2.0", "id": self.next_id, "method": method, "params": params}) + "\n")
        self.proc.stdin.flush()
        while True:
            reply = json.loads(self.proc.stdout.readline())
            if reply.get("id") == self.next_id:
                return reply

    def call(self, tool, **arguments):
        reply = self.rpc("tools/call", {"name": tool, "arguments": arguments})
        result = reply.get("result")
        if result is None or result.get("isError"):
            raise RuntimeError(f"{tool}: {str(reply)[:300]}")
        text = "".join(c.get("text", "") for c in result["content"])
        self.chars += len(text)
        return result.get("structuredContent") or text

    def stop(self):
        """End the server and return its peak memory in MB."""
        if sys.platform == "darwin":
            self.proc.kill()
            _, self.proc.returncode, usage = os.wait4(self.proc.pid, 0)
            return usage.ru_maxrss / 1024 / 1024
        peak = 0.0
        with open(f"/proc/{self.proc.pid}/status") as status:
            for line in status:
                if line.startswith("VmHWM"):
                    peak = int(line.split()[1]) / 1024
        self.proc.kill()
        self.proc.wait()
        return peak


def small_rows(n):
    return [["region", "item", "qty", "price", "total"]] + [
        [f"r{i % 5}", f"item{i}", i % 97, (i % 13) + 0.5, f"=C{i + 2}*D{i + 2}"]
        for i in range(n)]


# Each task is a pair of functions: (server, work folder) for elixcee and other.

def write_elixcee(s, work):
    book = s.call("create_workbook")["workbook_id"]
    s.call("write_range", workbook_id=book, cell="A1", values=small_rows(1999))
    s.call("save_workbook", workbook_id=book, path="w_e.xlsx", overwrite=True)


def write_other(s, work):
    path = f"{work}/w_o.xlsx"
    s.call("create_workbook", path=path, overwrite=True)
    s.call("write_range", path=path, sheet="Sheet1", at="A1", rows=small_rows(1999))


def total_elixcee(s, work):
    book = s.call("open_workbook", path="big.xlsx")["workbook_id"]
    s.call("summarize_range", workbook_id=book, group_by=["region"],
           totals=[{"column": "qty", "agg": "sum"}])


def total_other(s, work):
    # Its way to total without reading the rows: a PivotTable on a new sheet.
    path = f"{work}/big.xlsx"
    copy = f"{work}/big_o.xlsx"
    shutil.copyfile(path, copy)
    s.call("create_sheet", path=copy, new_name="Totals")
    s.call("create_pivot_table", path=copy, sheet="Totals", at="A1",
           source=f"Sheet1!A1:D{ROWS + 1}", row_fields=["region"],
           value_fields=[{"field": "qty", "function": "sum"}])
    s.call("read_range", path=copy, sheet="Totals")


def read_elixcee(s, work):
    book = s.call("open_workbook", path="big.xlsx")["workbook_id"]
    rows_left = s.call("read_range", workbook_id=book, max_rows=2500)
    while rows_left.get("next_range"):
        page = {"range": rows_left["next_range"]}
        rows_left = s.call("read_range", workbook_id=book, max_rows=2500, **page)


def read_other(s, work):
    page = {}
    while True:
        result = s.call("read_range", path=f"{work}/big.xlsx", sheet="Sheet1",
                        max_cells=10_000, **page)
        if isinstance(result, str):
            result = json.loads(result)
        if not result.get("next_range"):
            return
        page = {"range": result["next_range"]}


def style_elixcee(s, work):
    book = s.call("create_workbook")["workbook_id"]
    s.call("write_range", workbook_id=book, cell="A1",
           values=[["m", "v"]] + [[f"m{i}", i] for i in range(1, 13)])
    s.call("format_range", workbook_id=book, range="A1:B1",
           font={"bold": True}, fill="#DDEBF7")
    s.call("add_chart", workbook_id=book, type="bar", anchor="D2",
           series=[{"values": "B2:B13", "categories": "A2:A13"}])
    s.call("save_workbook", workbook_id=book, path="s_e.xlsx", overwrite=True)


def style_other(s, work):
    path = f"{work}/s_o.xlsx"
    s.call("create_workbook", path=path, overwrite=True)
    s.call("write_range", path=path, sheet="Sheet1", at="A1",
           rows=[["m", "v"]] + [[f"m{i}", i] for i in range(1, 13)])
    s.call("format_range", path=path, sheet="Sheet1", range="A1:B1",
           style={"bold": True, "fill_color": "#DDEBF7"})
    s.call("create_chart", path=path, sheet="Sheet1", chart_type="column",
           at="D2", source="A1:B13")


def xls_elixcee(s, work):
    book = s.call("open_workbook", path="old.xls")["workbook_id"]
    s.call("read_range", workbook_id=book)


def xls_other(s, work):
    s.call("read_range", path=f"{work}/old.xls", sheet="Sheet1")


def macro_elixcee(s, work):
    s.call("run_vba", macro="Fill", code=(
        "Sub Fill()\n Dim i As Long\n For i = 1 To 1000\n"
        "  Cells(i, 1).Value = i * i\n Next i\nEnd Sub"))


TASKS = [
    ("Write 2,000 rows with a formula column", write_elixcee, write_other),
    (f"Totals by region over {ROWS:,} rows", total_elixcee, total_other),
    (f"Read all {ROWS:,} rows, page by page", read_elixcee, read_other),
    ("Write, style and chart a small table", style_elixcee, style_other),
    ("Read a legacy .xls", xls_elixcee, xls_other),
    ("Run a VBA macro", macro_elixcee, None),
]


def make_inputs(elixcee, work):
    import openpyxl

    book = openpyxl.Workbook(write_only=True)
    sheet = book.create_sheet("Sheet1")
    sheet.append(["region", "item", "qty", "price"])
    for i in range(ROWS):
        sheet.append([f"r{i % 5}", f"item{i}", i % 97, (i % 13) + 0.5])
    book.save(f"{work}/big.xlsx")
    server = Server([elixcee, "--root", work])
    wid = server.call("create_workbook")["workbook_id"]
    server.call("write_range", workbook_id=wid, cell="A1",
                values=[["a", "b"], [1, 2], [3, 4]])
    server.call("save_workbook", workbook_id=wid, path="old.xls", overwrite=True)
    server.stop()


def run(command, task, work):
    """One sample: seconds, peak MB and characters, or the reason it failed."""
    server = Server(command)
    error = None
    started = time.perf_counter()
    try:
        task(server, work)
    except RuntimeError as caught:
        error = str(caught)[:300]
    elapsed = time.perf_counter() - started
    chars = server.chars
    peak = server.stop()
    if error:
        return {"error": error}
    return {"seconds": elapsed, "peak_mb": peak, "chars": chars}


def cell(samples):
    if not samples:
        return "no such tool"
    if "error" in samples[0]:
        return f"fails: {samples[0]['error'][:90]}"
    seconds = [s["seconds"] for s in samples]
    return (f"{statistics.median(seconds):.3f} s ({min(seconds):.3f}-{max(seconds):.3f}), "
            f"{max(s['peak_mb'] for s in samples):.0f} MB, {samples[0]['chars']:,} chars")


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--elixcee", required=True)
    parser.add_argument("--other", required=True)
    parser.add_argument("--work", required=True)
    parser.add_argument("--repeat", type=int, default=1)
    parser.add_argument("--json")
    args = parser.parse_args()
    work = os.path.realpath(args.work)
    os.makedirs(work, exist_ok=True)
    elixcee = [os.path.abspath(args.elixcee), "--root", work]
    other = [os.path.abspath(args.other), "stdio", "--allow-dir", work]
    make_inputs(elixcee[0], work)

    report = {"platform": platform.platform(), "repeat": args.repeat, "tasks": []}
    print("| Task | elixcee-mcp | excel-mcp-server |")
    print("| --- | --- | --- |")
    for name, ours, theirs in TASKS:
        samples = {"elixcee-mcp": [], "excel-mcp-server": []}
        for _ in range(args.repeat):
            samples["elixcee-mcp"].append(run(elixcee, ours, work))
            if theirs:
                samples["excel-mcp-server"].append(run(other, theirs, work))
        report["tasks"].append({"task": name, "samples": samples})
        print(f"| {name} | {cell(samples['elixcee-mcp'])} | "
              f"{cell(samples['excel-mcp-server'])} |", flush=True)
    report["tools"] = {}
    for name, command in (("elixcee-mcp", elixcee), ("excel-mcp-server", other)):
        server = Server(command)
        tools = server.rpc("tools/list", {})["result"]["tools"]
        report["tools"][name] = {"count": len(tools), "chars": len(json.dumps(tools))}
        server.stop()
    sizes = [f"{t['count']} tools, {t['chars']:,} chars" for t in report["tools"].values()]
    print(f"| Tool definitions sent to the assistant | {sizes[0]} | {sizes[1]} |")
    if args.json:
        with open(args.json, "w") as out:
            json.dump(report, out, indent=2)
            out.write("\n")


if __name__ == "__main__":
    main()
