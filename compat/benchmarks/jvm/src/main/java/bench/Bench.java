package bench;

import java.io.BufferedOutputStream;
import java.io.File;
import java.io.FileOutputStream;
import java.io.InputStream;
import java.io.OutputStream;
import java.nio.file.Files;
import java.nio.file.Path;
import java.util.ArrayList;
import java.util.List;
import java.util.Locale;
import java.util.stream.Stream;

import javax.xml.parsers.SAXParserFactory;

import org.apache.poi.openxml4j.opc.OPCPackage;
import org.apache.poi.openxml4j.opc.PackageAccess;
import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.CellType;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.xssf.eventusermodel.ReadOnlySharedStringsTable;
import org.apache.poi.xssf.eventusermodel.XSSFReader;
import org.apache.poi.xssf.eventusermodel.XSSFSheetXMLHandler;
import org.apache.poi.xssf.streaming.SXSSFSheet;
import org.apache.poi.xssf.streaming.SXSSFWorkbook;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.dhatim.fastexcel.Workbook;
import org.dhatim.fastexcel.Worksheet;
import org.dhatim.fastexcel.reader.ReadableWorkbook;
import org.xml.sax.InputSource;
import org.xml.sax.XMLReader;

/**
 * JVM XLSX benchmark worker (Apache POI, dhatim FastExcel), same workload and
 * CLI as compat/benchmarks/rust-native:
 *
 *   java -cp ... bench.Bench <op> <library> <rows> <repeat> <input.xlsx> <out-dir>
 *
 * One untimed warm-up run lets the JIT compile first (in these libraries'
 * favour). Readers must return every input value (count, number sum, string
 * bytes); written files are checked by the Rust worker's verify-file command.
 */
public final class Bench {
    static final int COLUMNS = 10;

    /** Cell (row 0 = header, data rows 1..N), as in the Rust worker. */
    static Object cell(int row, int col) {
        if (row == 0) return "h" + col;
        long r = row - 1;
        switch (col % 3) {
            case 0: return (double) (r * COLUMNS + col);
            case 1: return (r + col) / 8.0;
            default: return "s" + (r % 1000) + "-" + col;
        }
    }

    static final class Digest {
        long cells; double sum; long stringBytes;
        void num(double v) { cells++; sum += v; }
        void str(String s) { cells++; stringBytes += s.length(); }
        boolean same(Digest o) { return cells == o.cells && sum == o.sum && stringBytes == o.stringBytes; }
        public String toString() { return cells + "/" + sum + "/" + stringBytes; }
    }

    static Digest expected(int rows) {
        Digest d = new Digest();
        for (int r = 0; r <= rows; r++)
            for (int c = 0; c < COLUMNS; c++) {
                Object v = cell(r, c);
                if (v instanceof String s) d.str(s); else d.num((Double) v);
            }
        return d;
    }

    // ── writers ───────────────────────────────────────────────────────────
    static void writeFastExcel(int rows, Path out) throws Exception {
        try (OutputStream os = new BufferedOutputStream(new FileOutputStream(out.toFile()), 1 << 16)) {
            Workbook wb = new Workbook(os, "bench", "1.0");
            Worksheet ws = wb.newWorksheet("Sheet1");
            for (int r = 0; r <= rows; r++) {
                for (int c = 0; c < COLUMNS; c++) {
                    Object v = cell(r, c);
                    if (v instanceof String s) ws.value(r, c, s); else ws.value(r, c, (Double) v);
                }
                if (r % 1000 == 999) ws.flush();
            }
            wb.finish();
        }
    }

    static void writeSxssf(int rows, Path out) throws Exception {
        try (SXSSFWorkbook wb = new SXSSFWorkbook(100)) {
            SXSSFSheet sheet = wb.createSheet("Sheet1");
            for (int r = 0; r <= rows; r++) {
                Row row = sheet.createRow(r);
                for (int c = 0; c < COLUMNS; c++) {
                    Object v = cell(r, c);
                    Cell x = row.createCell(c);
                    if (v instanceof String s) x.setCellValue(s); else x.setCellValue((Double) v);
                }
            }
            try (OutputStream os = new BufferedOutputStream(new FileOutputStream(out.toFile()), 1 << 16)) {
                wb.write(os);
            }
        }
    }

    static void writeXssf(int rows, Path out) throws Exception {
        try (XSSFWorkbook wb = new XSSFWorkbook()) {
            Sheet sheet = wb.createSheet("Sheet1");
            for (int r = 0; r <= rows; r++) {
                Row row = sheet.createRow(r);
                for (int c = 0; c < COLUMNS; c++) {
                    Object v = cell(r, c);
                    Cell x = row.createCell(c);
                    if (v instanceof String s) x.setCellValue(s); else x.setCellValue((Double) v);
                }
            }
            try (OutputStream os = new BufferedOutputStream(new FileOutputStream(out.toFile()), 1 << 16)) {
                wb.write(os);
            }
        }
    }

    // ── readers ───────────────────────────────────────────────────────────
    static Digest readFastExcel(Path in) throws Exception {
        Digest d = new Digest();
        try (ReadableWorkbook wb = new ReadableWorkbook(in.toFile());
             Stream<org.dhatim.fastexcel.reader.Row> rows = wb.getFirstSheet().openStream()) {
            rows.forEach(row -> {
                for (org.dhatim.fastexcel.reader.Cell c : row) {
                    if (c == null) continue;
                    switch (c.getType()) {
                        case NUMBER -> d.num(Double.parseDouble(c.getRawValue()));
                        case STRING -> d.str(c.asString());
                        case EMPTY -> { }
                        default -> throw new IllegalStateException("unexpected " + c.getType());
                    }
                }
            });
        }
        return d;
    }

    static Digest readXssf(Path in) throws Exception {
        Digest d = new Digest();
        try (OPCPackage pkg = OPCPackage.open(in.toFile(), PackageAccess.READ);
             XSSFWorkbook wb = new XSSFWorkbook(pkg)) {
            for (Row row : wb.getSheetAt(0))
                for (Cell c : row) {
                    if (c.getCellType() == CellType.NUMERIC) d.num(c.getNumericCellValue());
                    else if (c.getCellType() == CellType.STRING) d.str(c.getStringCellValue());
                    else throw new IllegalStateException("unexpected " + c.getCellType());
                }
        }
        return d;
    }

    /** POI's streaming (SAX event) reader, its fastest read path. */
    static Digest readPoiEvent(Path in) throws Exception {
        Digest d = new Digest();
        try (OPCPackage pkg = OPCPackage.open(in.toFile(), PackageAccess.READ)) {
            ReadOnlySharedStringsTable strings = new ReadOnlySharedStringsTable(pkg);
            XSSFReader reader = new XSSFReader(pkg);
            XSSFSheetXMLHandler.SheetContentsHandler handler = new XSSFSheetXMLHandler.SheetContentsHandler() {
                public void startRow(int rowNum) { }
                public void endRow(int rowNum) { }
                public void cell(String ref, String formatted, org.apache.poi.ss.usermodel.Comment comment) {
                    // The event API hands out text; numbers are parsed back.
                    char first = formatted.isEmpty() ? ' ' : formatted.charAt(0);
                    if (first == 'h' || first == 's') d.str(formatted);
                    else d.num(Double.parseDouble(formatted));
                }
            };
            XSSFReader.SheetIterator sheets = (XSSFReader.SheetIterator) reader.getSheetsData();
            try (InputStream sheet = sheets.next()) {
                SAXParserFactory factory = SAXParserFactory.newInstance();
                factory.setNamespaceAware(true);
                XMLReader xml = factory.newSAXParser().getXMLReader();
                // A null formatter makes the handler pass raw values through.
                xml.setContentHandler(new XSSFSheetXMLHandler(reader.getStylesTable(), null, strings, handler,
                        new RawFormatter(), false));
                xml.parse(new InputSource(sheet));
            }
        }
        return d;
    }

    /** Returns cell values unformatted ("0.125", not "0.13"), as other readers do. */
    static final class RawFormatter extends org.apache.poi.ss.usermodel.DataFormatter {
        @Override
        public String formatRawCellContents(double value, int formatIndex, String formatString) {
            return Double.toString(value);
        }
    }

    static Digest run(String op, String lib, int rows, Path in, Path out) throws Exception {
        switch (op + "/" + lib) {
            case "write/fastexcel": writeFastExcel(rows, out); return null;
            case "write/poi-sxssf": writeSxssf(rows, out); return null;
            case "write/poi-xssf": writeXssf(rows, out); return null;
            case "read/fastexcel-reader": return readFastExcel(in);
            case "read/poi-xssf": return readXssf(in);
            case "read/poi-event": return readPoiEvent(in);
            default: throw new IllegalArgumentException("unknown " + op + "/" + lib);
        }
    }

    public static void main(String[] args) throws Exception {
        String op = args[0], lib = args[1];
        int rows = Integer.parseInt(args[2]), repeat = Integer.parseInt(args[3]);
        Path in = Path.of(args[4]);
        Path out = Path.of(args[5]).resolve(op + "-" + lib + "-" + rows + ".xlsx");
        Digest want = expected(rows);
        Files.deleteIfExists(out);
        Digest warm = run(op, lib, rows, in, out); // untimed JIT warm-up
        if (warm != null && !warm.same(want)) throw new AssertionError(lib + " read " + warm + " want " + want);
        List<Double> samples = new ArrayList<>();
        for (int i = 0; i < repeat; i++) {
            Files.deleteIfExists(out);
            System.gc();
            long start = System.nanoTime();
            Digest got = run(op, lib, rows, in, out);
            samples.add((System.nanoTime() - start) / 1e9);
            if (got != null && !got.same(want)) throw new AssertionError(lib + " read " + got + " want " + want);
        }
        long size = Files.exists(out) ? Files.size(out) : 0;
        StringBuilder sb = new StringBuilder();
        for (double s : samples) sb.append(sb.length() > 0 ? "," : "").append(String.format(Locale.ROOT, "%.6f", s));
        System.out.printf(Locale.ROOT,
                "{\"op\":\"%s\",\"library\":\"%s\",\"rows\":%d,\"cells\":%d,\"samples_s\":[%s],\"output_bytes\":%d,\"output\":\"%s\"}%n",
                op, lib, rows, (rows + 1) * COLUMNS, sb, size, out.toString().replace("\\", "/"));
    }
}
