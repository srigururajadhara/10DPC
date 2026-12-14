package Parser_changes;

import org.apache.poi.ss.usermodel.*;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

import java.io.*;
import java.util.*;

public class Comparison_Excel_Rowwise {

    // Header name used as the unique key to match rows between the two files
    private static final String ID_HEADER = "ID";

    // Put your *header names* here that you want to treat as "Ignorables"
    private static final Set<String> IGNORABLE_FIELDS = new HashSet<>(Arrays.asList(
            // examples - replace with your real header names
            "ABC"
    ));

    private static final Object REPORT_LOCK = new Object();

    private static final String RUN_ID =
            java.time.LocalDateTime.now().format(java.time.format.DateTimeFormatter.ofPattern("yyyy-MM-dd_HH-mm-ss"));

    private static final String OUTPUT_PATH = "ABC_" + RUN_ID + ".xlsx";

    public static void Comparison_File(String fileC1, String fileC2, int bscs) throws Exception {
        String file1Path = fileC1;
        String file2Path = fileC2;

        // var2 is your input bscs value; we will append ":<ID>" so each output row is unique
        String var2 = String.valueOf(bscs);

        String outputPath = OUTPUT_PATH;
        compareSheetsMatchById(file1Path, file2Path, var2, outputPath);
    }

    static void compareSheetsMatchById(String file1Path,
                                       String file2Path,
                                       String var2,
                                       String outputPath) throws Exception {

        try (Workbook wb1 = WorkbookFactory.create(new FileInputStream(file1Path));
             Workbook wb2 = WorkbookFactory.create(new FileInputStream(file2Path))) {

            synchronized (REPORT_LOCK) {
                // Open existing output OR create new
                File outFile = new File(outputPath);
                Workbook outWb;
                if (outFile.exists() && outFile.length() > 0) {
                    try (InputStream outIn = new FileInputStream(outFile)) {
                        outWb = WorkbookFactory.create(outIn);
                    }
                } else {
                    outWb = new XSSFWorkbook();
                }

                try {
                    Sheet diffSheet = getOrCreateSheet(outWb, "Differences");
                    Sheet matchSheet = getOrCreateSheet(outWb, "Matches");

                    CellStyle headerStyle = createHeaderStyle(outWb);
                    CellStyle bodyStyle = createBodyStyleNoWrap(outWb);

                    // Output format kept the same as your current code
                    String[] diffHeaders = new String[]{
                            "A", "B",
                            "C", "D",
                            "E", "F",
                            "Differences", "Ignorables",
                            "file1", "file2"
                    };
                    String[] matchHeaders = new String[]{
                            "A", "B",
                            "C", "D",
                            "E", "F",
                            "Matches",
                            "file1", "file2"
                    };

                    ensureHeader(diffSheet, diffHeaders, headerStyle);
                    ensureHeader(matchSheet, matchHeaders, headerStyle);

                    List<SheetPair> sheetPairs = getAllSheetPairsInFile1OrderThenFile2Extras(wb1, wb2);

                    DataFormatter fmt1 = new DataFormatter();
                    FormulaEvaluator eval1 = wb1.getCreationHelper().createFormulaEvaluator();

                    DataFormatter fmt2 = new DataFormatter();
                    FormulaEvaluator eval2 = wb2.getCreationHelper().createFormulaEvaluator();

                    for (SheetPair sp : sheetPairs) {
                        String sheetName = sp.name;
                        String var1 = sheetName; // keep same meaning: segment/sheet name

                        // Missing sheet -> write WARNING in Differences only and continue
                        if (!sp.in1 || !sp.in2) {
                            String warning = (!sp.in1 && sp.in2)
                                    ? "WARNING: Segment present in PROD but missing in QA"
                                    : "WARNING: Segment present in QA but missing in PROD";

                            Row row = findRowByVar1Var2(diffSheet, var1, var2);
                            if (row == null) row = diffSheet.createRow(diffSheet.getLastRowNum() + 1);

                            writeDiffRow(row, var1, var2,
                                    "", "", "", "",
                                    warning,   // Differences column
                                    "",        // Ignorables
                                    "", "",    // all1, all2
                                    bodyStyle);
                            continue;
                        }

                        Sheet s1 = wb1.getSheet(sheetName);
                        Sheet s2 = wb2.getSheet(sheetName);

                        // --- MATCH BY ID + COMPARE BY HEADERS ---
                        int headerRowIndex = 0; // Excel row 1 has headers

                        List<String> headers1 = readHeaders(s1, headerRowIndex, fmt1, eval1);
                        List<String> headers2 = readHeaders(s2, headerRowIndex, fmt2, eval2);

                        // union of headers (file1 order then file2 extras)
                        LinkedHashSet<String> headerSet = new LinkedHashSet<>();
                        for (String h : headers1) if (!h.isBlank()) headerSet.add(h);
                        for (String h : headers2) if (!h.isBlank()) headerSet.add(h);
                        List<String> allHeaders = new ArrayList<>(headerSet);

                        int idCol1 = findHeaderIndex(headers1, ID_HEADER);
                        int idCol2 = findHeaderIndex(headers2, ID_HEADER);

                        if (idCol1 < 0 || idCol2 < 0) {
                            String warning = "WARNING: ID header '" + ID_HEADER + "' not found in both sheets";

                            Row row = findRowByVar1Var2(diffSheet, var1, var2);
                            if (row == null) row = diffSheet.createRow(diffSheet.getLastRowNum() + 1);

                            writeDiffRow(row, var1, var2,
                                    "", "", "", "",
                                    warning, "", "", "", bodyStyle);
                            continue;
                        }

                        Map<String, Integer> idToRow1 = indexRowsById(s1, headerRowIndex, idCol1, fmt1, eval1);
                        Map<String, Integer> idToRow2 = indexRowsById(s2, headerRowIndex, idCol2, fmt2, eval2);

                        // Union of IDs (file1 order, then extras from file2)
                        LinkedHashSet<String> allIds = new LinkedHashSet<>();
                        allIds.addAll(idToRow1.keySet());
                        allIds.addAll(idToRow2.keySet());

                        for (String id : allIds) {
                            Integer r1 = idToRow1.get(id);
                            Integer r2 = idToRow2.get(id);

                            boolean in1 = (r1 != null);
                            boolean in2 = (r2 != null);

                            // IMPORTANT: include ID so each output row is unique (prevents overwriting)
                            String outVar1 = var1;
                            String outVar2 = var2 + ":" + id;

                            // Preserve your "A/B from each file row" concept:
                            // Here we take columns A & B from the matched row (same ID) in each file.
                            String excel1A = in1 ? getCellText(s1, r1, 0, fmt1, eval1) : "";
                            String excel1B = in1 ? getCellText(s1, r1, 1, fmt1, eval1) : "";
                            String excel2A = in2 ? getCellText(s2, r2, 0, fmt2, eval2) : "";
                            String excel2B = in2 ? getCellText(s2, r2, 1, fmt2, eval2) : "";

                            // ID exists only in one file => warning row in Differences
                            if (!in1 || !in2) {
                                String warning = (!in1 && in2)
                                        ? "WARNING: ID present in PROD but missing in QA"
                                        : "WARNING: ID present in QA but missing in PROD";

                                Row outRow = findRowByVar1Var2(diffSheet, outVar1, outVar2);
                                if (outRow == null) outRow = diffSheet.createRow(diffSheet.getLastRowNum() + 1);

                                writeDiffRow(outRow, outVar1, outVar2,
                                        excel1A, excel1B, excel2A, excel2B,
                                        warning, "", "", "", bodyStyle);
                                continue;
                            }

                            StringBuilder diffs = new StringBuilder();
                            StringBuilder matches = new StringBuilder();
                            StringBuilder ignorables = new StringBuilder();
                            StringBuilder all1 = new StringBuilder();
                            StringBuilder all2 = new StringBuilder();

                            for (String header : allHeaders) {
                                int c1 = findHeaderIndex(headers1, header);
                                int c2 = findHeaderIndex(headers2, header);

                                String v1 = (c1 >= 0) ? getCellText(s1, r1, c1, fmt1, eval1) : "";
                                String v2 = (c2 >= 0) ? getCellText(s2, r2, c2, fmt2, eval2) : "";

                                appendComma(all1, header + "=" + v1);
                                appendComma(all2, header + "=" + v2);

                                if (Objects.equals(v1, v2)) {
                                    appendComma(matches, header + "=" + v1);
                                } else {
                                    String msg = header + " {" + v1 + " : " + v2 + "}";
                                    if (IGNORABLE_FIELDS.contains(header)) appendComma(ignorables, msg);
                                    else appendComma(diffs, msg);
                                }
                            }

                            if (diffs.length() > 0 || ignorables.length() > 0) {
                                Row outRow = findRowByVar1Var2(diffSheet, outVar1, outVar2);
                                if (outRow == null) outRow = diffSheet.createRow(diffSheet.getLastRowNum() + 1);

                                writeDiffRow(outRow, outVar1, outVar2,
                                        excel1A, excel1B, excel2A, excel2B,
                                        diffs.toString(), ignorables.toString(),
                                        all1.toString(), all2.toString(), bodyStyle);
                            }

                            if (matches.length() > 0) {
                                Row outRow = findRowByVar1Var2(matchSheet, outVar1, outVar2);
                                if (outRow == null) outRow = matchSheet.createRow(matchSheet.getLastRowNum() + 1);

                                writeMatchRow(outRow, outVar1, outVar2,
                                        excel1A, excel1B, excel2A, excel2B,
                                        matches.toString(),
                                        all1.toString(), all2.toString(), bodyStyle);
                            }
                        }
                    }

                    setWideColumns(diffSheet);
                    setWideColumns(matchSheet);

                    try (OutputStream out = new FileOutputStream(outputPath)) {
                        outWb.write(out);
                    }
                } finally {
                    outWb.close();
                }
            }
        }
    }

    // ---------------- helpers ----------------

    static void ensureHeader(Sheet sheet, String[] headers, CellStyle headerStyle) {
        if (sheet.getPhysicalNumberOfRows() > 0) return;

        Row h = sheet.createRow(0);
        for (int i = 0; i < headers.length; i++) {
            Cell cell = h.createCell(i);
            cell.setCellValue(headers[i]);
            cell.setCellStyle(headerStyle);
        }
    }

    // Find existing row that matches Var1+Var2 (columns A and B), else null
    static Row findRowByVar1Var2(Sheet sheet, String var1, String var2) {
        DataFormatter fmt = new DataFormatter();
        int last = sheet.getLastRowNum();
        for (int r = 1; r <= last; r++) { // skip header
            Row row = sheet.getRow(r);
            if (row == null) continue;
            String c0 = fmt.formatCellValue(row.getCell(0)).trim();
            String c1 = fmt.formatCellValue(row.getCell(1)).trim();
            if (Objects.equals(c0, var1) && Objects.equals(c1, var2)) {
                return row;
            }
        }
        return null;
    }

    static class SheetPair {
        final String name;
        final boolean in1;
        final boolean in2;

        SheetPair(String name, boolean in1, boolean in2) {
            this.name = name;
            this.in1 = in1;
            this.in2 = in2;
        }
    }

    static List<SheetPair> getAllSheetPairsInFile1OrderThenFile2Extras(Workbook wb1, Workbook wb2) {
        Set<String> wb1Names = new LinkedHashSet<>();
        for (int i = 0; i < wb1.getNumberOfSheets(); i++) wb1Names.add(wb1.getSheetName(i));

        Set<String> wb2Names = new LinkedHashSet<>();
        for (int i = 0; i < wb2.getNumberOfSheets(); i++) wb2Names.add(wb2.getSheetName(i));

        List<SheetPair> out = new ArrayList<>();

        // sheets in C1 (preserve C1 order)
        for (String name : wb1Names) {
            out.add(new SheetPair(name, true, wb2Names.contains(name)));
        }
        // extra sheets only in C2
        for (String name : wb2Names) {
            if (!wb1Names.contains(name)) out.add(new SheetPair(name, false, true));
        }
        return out;
    }

    static List<String> readHeaders(Sheet sheet, int headerRowIdx, DataFormatter fmt, FormulaEvaluator eval) {
        Row header = sheet.getRow(headerRowIdx);
        if (header == null) return Collections.emptyList();

        int last = header.getLastCellNum();
        List<String> headers = new ArrayList<>();
        for (int c = 0; c < last; c++) {
            Cell cell = header.getCell(c, Row.MissingCellPolicy.RETURN_BLANK_AS_NULL);
            headers.add(cell == null ? "" : fmt.formatCellValue(cell, eval).trim());
        }
        return headers;
    }

    static int findHeaderIndex(List<String> headers, String headerName) {
        for (int i = 0; i < headers.size(); i++) {
            if (headerName.equalsIgnoreCase(headers.get(i).trim())) return i;
        }
        return -1;
    }

    static Map<String, Integer> indexRowsById(Sheet sheet, int headerRowIdx, int idColIdx,
                                              DataFormatter fmt, FormulaEvaluator eval) {
        Map<String, Integer> map = new LinkedHashMap<>();
        int lastRow = sheet.getLastRowNum();
        for (int r = headerRowIdx + 1; r <= lastRow; r++) {
            Row row = sheet.getRow(r);
            if (row == null) continue;

            Cell idCell = row.getCell(idColIdx, Row.MissingCellPolicy.RETURN_BLANK_AS_NULL);
            if (idCell == null) continue;

            String id = fmt.formatCellValue(idCell, eval).trim();
            if (id.isBlank()) continue;

            // If duplicates exist, we keep the first occurrence.
            // If you want "last wins", replace putIfAbsent with put.
            map.putIfAbsent(id, r);
        }
        return map;
    }

    static void appendComma(StringBuilder sb, String item) {
        if (item == null || item.isBlank()) return;
        if (sb.length() > 0) sb.append(", ");
        sb.append(item);
    }

    static void writeMatchRow(Row row,
                              String var1,
                              String var2,
                              String excel1A1,
                              String excel1B1,
                              String excel2A1,
                              String excel2B1,
                              String diffsOrMatches,
                              String all1,
                              String all2,
                              CellStyle style) {

        createCell(row, 0, var1, style);
        createCell(row, 1, var2, style);

        createCell(row, 2, excel1A1, style);
        createCell(row, 3, excel1B1, style);
        createCell(row, 4, excel2A1, style);
        createCell(row, 5, excel2B1, style);

        createCell(row, 6, diffsOrMatches, style);
        createCell(row, 7, all1, style);
        createCell(row, 8, all2, style);
    }

    static void writeDiffRow(Row row,
                             String var1,
                             String var2,
                             String excel1A1,
                             String excel1B1,
                             String excel2A1,
                             String excel2B1,
                             String diffsOrMatches,
                             String ignorables,
                             String all1,
                             String all2,
                             CellStyle style) {

        createCell(row, 0, var1, style);
        createCell(row, 1, var2, style);

        createCell(row, 2, excel1A1, style);
        createCell(row, 3, excel1B1, style);
        createCell(row, 4, excel2A1, style);
        createCell(row, 5, excel2B1, style);

        createCell(row, 6, diffsOrMatches, style);
        createCell(row, 7, ignorables, style);
        createCell(row, 8, all1, style);
        createCell(row, 9, all2, style);
    }

    static void setWideColumns(Sheet sheet) {
        sheet.setColumnWidth(0, 15 * 256);  // Var1
        sheet.setColumnWidth(1, 20 * 256);  // Var2 (now includes ":ID")

        sheet.setColumnWidth(2, 15 * 256);  // Excel1_A
        sheet.setColumnWidth(3, 15 * 256);  // Excel1_B
        sheet.setColumnWidth(4, 15 * 256);  // Excel2_A
        sheet.setColumnWidth(5, 15 * 256);  // Excel2_B

        sheet.setColumnWidth(6, 50 * 256); // Differences/Matches
        sheet.setColumnWidth(7, 30 * 256); // Ignorables (or file1 for Matches sheet)
        sheet.setColumnWidth(8, 50 * 256); // file1 all
        sheet.setColumnWidth(9, 50 * 256); // file2 all (Differences sheet only)
    }

    static Sheet getOrCreateSheet(Workbook wb, String name) {
        Sheet s = wb.getSheet(name);
        return (s != null) ? s : wb.createSheet(name);
    }

    static void createCell(Row row, int col, String value, CellStyle style) {
        Cell cell = row.getCell(col);
        if (cell == null) cell = row.createCell(col);
        cell.setCellValue(value == null ? "" : value);
        if (style != null) cell.setCellStyle(style);
    }

    static String getCellText(Sheet sheet, int rowIndex, int colIndex,
                              DataFormatter fmt, FormulaEvaluator eval) {
        Row r = sheet.getRow(rowIndex);
        if (r == null) return "";
        Cell c = r.getCell(colIndex, Row.MissingCellPolicy.RETURN_BLANK_AS_NULL);
        if (c == null) return "";
        return fmt.formatCellValue(c, eval).trim();
    }

    static CellStyle createHeaderStyle(Workbook wb) {
        Font font = wb.createFont();
        font.setBold(true);

        CellStyle style = wb.createCellStyle();
        style.setFont(font);
        style.setFillForegroundColor(IndexedColors.GREY_25_PERCENT.getIndex());
        style.setFillPattern(FillPatternType.SOLID_FOREGROUND);

        style.setBorderBottom(BorderStyle.THIN);
        style.setBorderTop(BorderStyle.THIN);
        style.setBorderLeft(BorderStyle.THIN);
        style.setBorderRight(BorderStyle.THIN);
        style.setWrapText(false);
        return style;
    }

    static CellStyle createBodyStyleNoWrap(Workbook wb) {
        CellStyle style = wb.createCellStyle();
        style.setWrapText(false);
        style.setVerticalAlignment(VerticalAlignment.TOP);

        style.setBorderBottom(BorderStyle.THIN);
        style.setBorderTop(BorderStyle.THIN);
        style.setBorderLeft(BorderStyle.THIN);
        style.setBorderRight(BorderStyle.THIN);
        return style;
    }
}