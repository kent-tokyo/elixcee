// .NET XLSX benchmark worker, same workload and CLI as
// compat/benchmarks/rust-native:
//   dotnet bin/Release/net10.0/DotnetBench.dll <op> <library> <rows> <repeat> <input.xlsx> <out-dir>
// One untimed warm-up run first (in the libraries' favour). Readers must
// return every input value; written files are checked by the Rust worker's
// verify-file command (run.py --dotnet does that).
using System.Diagnostics;
using System.Globalization;
using ClosedXML.Excel;
using MiniExcelLibs;
using OfficeOpenXml;
using SpreadCheetah;
using Sylvan.Data.Excel;

const int Columns = 10;

static object Cell(int row, int col)
{
    if (row == 0) return $"h{col}";
    long r = row - 1;
    return (col % 3) switch
    {
        0 => (double)(r * Columns + col),
        1 => (r + col) / 8.0,
        _ => $"s{r % 1000}-{col}",
    };
}

static Digest Expected(int rows)
{
    var d = new Digest();
    for (int r = 0; r <= rows; r++)
        for (int c = 0; c < Columns; c++) d.Add(Cell(r, c));
    return d;
}

static async Task<Digest?> Run(string op, string lib, int rows, string input, string output)
{
    switch ($"{op}/{lib}")
    {
        case "write/spreadcheetah":
        {
            await using var stream = File.Create(output);
            await using var sheet = await Spreadsheet.CreateNewAsync(stream);
            await sheet.StartWorksheetAsync("Sheet1");
            var cells = new SpreadCheetah.Cell[Columns];
            for (int r = 0; r <= rows; r++)
            {
                for (int c = 0; c < Columns; c++)
                    cells[c] = Cell(r, c) is string s ? new SpreadCheetah.Cell(s) : new SpreadCheetah.Cell((double)Cell(r, c));
                await sheet.AddRowAsync(cells);
            }
            await sheet.FinishAsync();
            return null;
        }
        case "write/epplus":
        {
            using var package = new ExcelPackage();
            var ws = package.Workbook.Worksheets.Add("Sheet1");
            for (int r = 0; r <= rows; r++)
                for (int c = 0; c < Columns; c++)
                    ws.Cells[r + 1, c + 1].Value = Cell(r, c);
            package.SaveAs(new FileInfo(output));
            return null;
        }
        case "write/closedxml":
        {
            using var wb = new XLWorkbook();
            var ws = wb.Worksheets.Add("Sheet1");
            for (int r = 0; r <= rows; r++)
                for (int c = 0; c < Columns; c++)
                {
                    var v = Cell(r, c);
                    if (v is string s) ws.Cell(r + 1, c + 1).Value = s; else ws.Cell(r + 1, c + 1).Value = (double)v;
                }
            wb.SaveAs(output);
            return null;
        }
        case "write/miniexcel":
        {
            IEnumerable<IDictionary<string, object>> Rows()
            {
                for (int r = 0; r <= rows; r++)
                {
                    var row = new Dictionary<string, object>(Columns);
                    for (int c = 0; c < Columns; c++) row[$"c{c}"] = Cell(r, c);
                    yield return row;
                }
            }
            MiniExcel.SaveAs(output, Rows(), printHeader: false);
            return null;
        }
        case "read/sylvan":
        {
            var d = new Digest();
            using var reader = ExcelDataReader.Create(input, new ExcelDataReaderOptions { Schema = ExcelSchema.NoHeaders });
            while (reader.Read())
                for (int c = 0; c < reader.RowFieldCount; c++)
                {
                    if (reader.IsDBNull(c)) continue;
                    if (reader.GetExcelDataType(c) == ExcelDataType.Numeric) d.Add(reader.GetDouble(c));
                    else d.Add(reader.GetString(c));
                }
            return d;
        }
        case "read/epplus":
        {
            var d = new Digest();
            using var package = new ExcelPackage(new FileInfo(input));
            var ws = package.Workbook.Worksheets[0];
            var dim = ws.Dimension;
            for (int r = dim.Start.Row; r <= dim.End.Row; r++)
                for (int c = dim.Start.Column; c <= dim.End.Column; c++)
                {
                    var v = ws.Cells[r, c].Value;
                    if (v != null) d.Add(v);
                }
            return d;
        }
        case "read/closedxml":
        {
            var d = new Digest();
            using var wb = new XLWorkbook(input);
            foreach (var cell in wb.Worksheet(1).CellsUsed())
            {
                var v = cell.Value;
                if (v.IsNumber) d.Add(v.GetNumber()); else if (v.IsText) d.Add(v.GetText());
                else throw new InvalidOperationException($"unexpected {v.Type}");
            }
            return d;
        }
        case "read/miniexcel":
        {
            var d = new Digest();
            foreach (IDictionary<string, object> row in MiniExcel.Query(input))
                foreach (var v in row.Values) if (v != null) d.Add(v);
            return d;
        }
        default:
            throw new ArgumentException($"unknown {op}/{lib}");
    }
}

// EPPlus 8 requires a license choice; this is non-commercial benchmarking.
ExcelPackage.License.SetNonCommercialPersonal("elixcee benchmark");

var (op, lib) = (args[0], args[1]);
int rowsArg = int.Parse(args[2]), repeat = int.Parse(args[3]);
string inputPath = args[4];
string outputPath = Path.Combine(args[5], $"{op}-{lib}-{rowsArg}.xlsx");
var want = Expected(rowsArg);
void Check(Digest? got)
{
    if (got != null && !got.Same(want)) throw new InvalidOperationException($"{lib} read {got} want {want}");
}
File.Delete(outputPath);
Check(await Run(op, lib, rowsArg, inputPath, outputPath)); // warm-up
var samples = new List<double>();
for (int i = 0; i < repeat; i++)
{
    File.Delete(outputPath);
    GC.Collect();
    GC.WaitForPendingFinalizers();
    var sw = Stopwatch.StartNew();
    var got = await Run(op, lib, rowsArg, inputPath, outputPath);
    samples.Add(sw.Elapsed.TotalSeconds);
    Check(got);
}
long size = File.Exists(outputPath) ? new FileInfo(outputPath).Length : 0;
var list = string.Join(",", samples.Select(s => s.ToString("F6", CultureInfo.InvariantCulture)));
Console.WriteLine($"{{\"op\":\"{op}\",\"library\":\"{lib}\",\"rows\":{rowsArg},\"cells\":{(rowsArg + 1) * Columns},\"samples_s\":[{list}],\"output_bytes\":{size},\"output\":\"{outputPath.Replace("\\", "/")}\"}}");

sealed class Digest
{
    long cells, bytes;
    double sum;
    public void Add(object v)
    {
        switch (v)
        {
            case double x: cells++; sum += x; break;
            case int x: cells++; sum += x; break;
            case long x: cells++; sum += x; break;
            case decimal x: cells++; sum += (double)x; break;
            case string s when s.Length == 0: break;
            case string s: cells++; bytes += s.Length; break;
            default: throw new InvalidOperationException($"unexpected value {v} ({v.GetType()})");
        }
    }
    public bool Same(Digest o) => cells == o.cells && sum == o.sum && bytes == o.bytes;
    public override string ToString() => $"{cells}/{sum}/{bytes}";
}
