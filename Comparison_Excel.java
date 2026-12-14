package Parser_changes;
import org.apache.poi.ss.SpreadsheetVersion;
import org.apache.poi.ss.usermodel.*;
import org.apache.poi.xssf.streaming.SXSSFWorkbook;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

import java.io.*;
import java.util.*;

public class Comparison_Excel {

    private static final Set<String> IGNORABLE_FIELDS = new HashSet<>(Arrays.asList(
          /*  "Invoice Number_D#INV","E-Ticket Indicator_D#ETKT",
            "CCSE Indicator_D#SE","Re-transmition Code_D#IN1",
            "FutureLn3_D#IN3 ","Fare Basis for all Passengers_D#IN4",
            "STP Ticket Issued_D#IN5","Type of ATB Coupons Issued_D#IN6",
            "FutureLN7_D#IN7","Fare Construction Data Present_D#IN9",
            "FutureLN18_D#IN18","Issuing Agent Sine_D#AF","Booking Agent Sine_D#AG",
            "Invoice Type Override('DSS-', 'BSP-','BSPD-', 'ARC-')_D#INVTOVR"*/
    ));

    private static final Object REPORT_LOCK = new Object();

    private static final String RUN_ID =
            java.time.LocalDateTime.now().format(java.time.format.DateTimeFormatter.ofPattern("yyyy-MM-dd_HH-mm-ss"));

    private static final String OUTPUT_PATH = "resources_parser_output\\compare_report_" + RUN_ID + ".xlsx";

    private static final String[] DIFF_HEADERS = {
            "BSCS", "ifhmitem",
            "ifhmpsgn-QA", "ifhmseqn-QA",
            "ifhmpsgn-PROD", "ifhmseqn-PROD",
            "Differences", "Ignorables",
            "AMOS-QA", "AMOS-PROD"
    };
    private static final String[] MATCH_HEADERS = {
            "BSCS", "ifhmitem",
            "ifhmpsgn-QA", "ifhmseqn-QA",
            "ifhmpsgn-PROD", "ifhmseqn-PROD",
            "Matches",
            "AMOS-QA", "AMOS-PROD"
    };

    // Excel's per-cell text limit. Checked while comparing, so an oversized value fails only its own
    // BSCS instead of the single report write at the end of the run.
    private static final int MAX_CELL_TEXT = SpreadsheetVersion.EXCEL2007.getMaxTextLength();

    public static void Comparison_File(String fileC1, String fileC2, int bscs) throws Exception {
        int fieldCol = 2; // C
        int valueCol = 3; // D
        int var2 = bscs;
        compareSheetsUpsertRows(fileC1, fileC2, fieldCol, valueCol, String.valueOf(var2), OUTPUT_PATH);
    }

    // -------------------------------------------------- core data classes --

    static class KV {
        final String key;
        final String value;

        KV(String key, String value) {
            this.key = key;
            this.value = value == null ? "" : value;
        }

        String asKeyValue() {
            return key + "=" + value;
        }
    }

    static class SheetPairNamed {
        final String displayName; // label used in output rows
        final String name1;       // actual sheet name in wb1 (null if missing)
        final String name2;       // actual sheet name in wb2 (null if missing)
        final boolean in1;
        final boolean in2;

        SheetPairNamed(String displayName, String name1, String name2) {
            this.displayName = displayName;
            this.name1 = name1;
            this.name2 = name2;
            this.in1 = name1 != null;
            this.in2 = name2 != null;
        }
    }

    /** One File C sheet: a parsed record's Field_Name=Value list plus ifhmpsgn/ifhmseqn from row 2. */
    static class Segment {
        final String sheetName;
        final String ifhmpsgn; // column A of row 2 ("" when the sheet has no rows)
        final String ifhmseqn; // column B of row 2
        final List<KV> fields;

        Segment(String sheetName, String ifhmpsgn, String ifhmseqn, List<KV> fields) {
            this.sheetName = sheetName;
            this.ifhmpsgn = ifhmpsgn;
            this.ifhmseqn = ifhmseqn;
            this.fields = fields;
        }

        /** Builds the segment from {Field_Name, Value} rows, reading them the same way File C is read back. */
        static Segment fromFieldRows(String sheetName, String ifhmpsgn, String ifhmseqn, List<String[]> fieldRows) {
            List<KV> fields = new ArrayList<>();
            for (String[] row : fieldRows) {
                String key = row[0].trim();
                if (key.isEmpty()) continue;
                fields.add(new KV(key, row[1].trim()));
            }
            boolean noRows = fieldRows.isEmpty();
            return new Segment(sheetName, noRows ? "" : ifhmpsgn, noRows ? "" : ifhmseqn, fields);
        }
    }

    /** Report rows for one BSCS, cells in report column order. */
    static class CompareResult {
        final List<String[]> differences = new ArrayList<>();
        final List<String[]> matches = new ArrayList<>();
        /** segments whose ONLY differences are ignorables (e.g. the ƞ / Æž end character): not real differences */
        final List<String[]> ignorableOnly = new ArrayList<>();
    }

    // -------------------------------------------------- main comparison ---

    static void compareSheetsUpsertRows(String file1Path,
                                        String file2Path,
                                        int fieldCol,
                                        int valueCol,
                                        String var2,
                                        String outputPath) throws Exception {

        CompareResult result;
        try (Workbook wb1 = WorkbookFactory.create(new FileInputStream(file1Path));
             Workbook wb2 = WorkbookFactory.create(new FileInputStream(file2Path))) {
            result = compareSegments(readSegments(wb1, fieldCol, valueCol),
                    readSegments(wb2, fieldCol, valueCol), var2);
        }

        synchronized (REPORT_LOCK) {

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
                Sheet diffSheet  = getOrCreateSheet(outWb, "Differences");
                Sheet matchSheet = getOrCreateSheet(outWb, "Matches");

                CellStyle headerStyle = createHeaderStyle(outWb);
                CellStyle bodyStyle   = createBodyStyleNoWrap(outWb);

                ensureHeader(diffSheet,  DIFF_HEADERS,  headerStyle);
                ensureHeader(matchSheet, MATCH_HEADERS, headerStyle);
                Sheet ignSheet = getOrCreateSheet(outWb, "IgnorablesOnly");
                ensureHeader(ignSheet, DIFF_HEADERS, headerStyle);
                upsertRows(ignSheet, result.ignorableOnly, bodyStyle);

                upsertRows(diffSheet,  result.differences, bodyStyle);
                upsertRows(matchSheet, result.matches,     bodyStyle);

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

    /** Compares the QA (1) and PROD (2) segments of one BSCS. */
    static CompareResult compareSegments(List<Segment> segments1, List<Segment> segments2, String var2) {
        CompareResult result = new CompareResult();

        // QA re-processing guard: only the FIRST occurrence of a segment is compared with PROD, repeats are dropped
        segments1 = dropRepeatedQaOccurrences(segments1, segments2, var2);

        Map<String, Segment> byName1 = new HashMap<>();
        List<String> names1 = new ArrayList<>();
        for (Segment s : segments1) {
            byName1.put(s.sheetName, s);
            names1.add(s.sheetName);
        }
        Map<String, Segment> byName2 = new HashMap<>();
        List<String> names2 = new ArrayList<>();
        for (Segment s : segments2) {
            byName2.put(s.sheetName, s);
            names2.add(s.sheetName);
        }

        for (SheetPairNamed sp : getAllSheetPairsInFile1OrderThenFile2Extras(names1, names2)) {

            String var1 = sp.displayName;
            Segment s1 = sp.in1 ? byName1.get(sp.name1) : null;
            Segment s2 = sp.in2 ? byName2.get(sp.name2) : null;

            String excel1A = (s1 != null) ? s1.ifhmpsgn : "";
            String excel1B = (s1 != null) ? s1.ifhmseqn : "";
            String excel2A = (s2 != null) ? s2.ifhmpsgn : "";
            String excel2B = (s2 != null) ? s2.ifhmseqn : "";

            // ---- one side missing: write WARNING ----
            if (!sp.in1 || !sp.in2) {
                String warning = (!sp.in1 && sp.in2)
                        ? "WARNING: Segment present in PROD but missing in QA"
                        : "WARNING: Segment present in QA but missing in PROD";

                result.differences.add(reportRow(var2, var1,
                        excel1A, excel1B, excel2A, excel2B,
                        warning, "", "", ""));
                continue;
            }

            // ---- both sides present: compare ----
            List<KV> list1 = s1.fields;
            List<KV> list2 = s2.fields;

            String all1 = joinAsCommaKeyValue(list1);
            String all2 = joinAsCommaKeyValue(list2);

            StringBuilder diffs      = new StringBuilder();
            StringBuilder matches    = new StringBuilder();
            StringBuilder ignorables = new StringBuilder();

            int max = Math.max(list1.size(), list2.size());
            for (int i = 0; i < max; i++) {
                KV kv1 = (i < list1.size()) ? list1.get(i) : null;
                KV kv2 = (i < list2.size()) ? list2.get(i) : null;

                String key = (kv1 != null) ? kv1.key : (kv2 != null ? kv2.key : "");
                String v1  = (kv1 != null) ? kv1.value : "";
                String v2  = (kv2 != null) ? kv2.value : "";

                boolean same = (kv1 != null && kv2 != null)
                        && Objects.equals(kv1.key, kv2.key)
                        && Objects.equals(kv1.value, kv2.value);

                if (same) {
                    appendComma(matches, kv1.asKeyValue());
                } else {
                    String msg = key + " {" + v1 + " : " + v2 + "}";
                    if (IGNORABLE_FIELDS.contains(key) || isAutoIgnorable(key, v1, v2)) {
                        appendComma(ignorables, msg);
                    } else {
                        appendComma(diffs, msg);
                    }
                }
            }

            if (diffs.length() > 0) {
                result.differences.add(reportRow(var2, var1,
                        excel1A, excel1B, excel2A, excel2B,
                        diffs.toString(), ignorables.toString(), all1, all2));
            } else if (ignorables.length() > 0) {
                // nothing real differs: keep it out of the Differences sheet (it used to show up there with an EMPTY Differences cell)
                result.ignorableOnly.add(reportRow(var2, var1,
                        excel1A, excel1B, excel2A, excel2B,
                        "", ignorables.toString(), all1, all2));
            }

            if (matches.length() > 0) {
                result.matches.add(reportRow(var2, var1,
                        excel1A, excel1B, excel2A, excel2B,
                        matches.toString(), all1, all2));
            }
        }
        return result;
    }

    // ---------------------------------------------------------------------------------------------
    // Repeated QA occurrences (the record was processed more than once in QA).
    // Trigger: the BSCS has MORE THAN ONE CONTROL segment in QA.
    // Then, walking the QA sheets in file order, an occurrence is dropped (no comparison, no
    // "present in QA but missing in PROD" warning) when an earlier QA occurrence of the same segment was already
    // compared and PROD does not hold that many occurrences:
    //   - CONTROL           : only the first one is kept (a later one may be an empty EMESSAGE shell, so content is ignored)
    //   - every other segment: same base name + psgn + seqn + identical field list = repeat
    // PROD is never touched, and a segment that PROD really has several times is kept as many times as PROD has it.
    // Because the repeats disappear, the remaining QA pages line up with PROD (REMARK, REMARK_2, ...).
    // Set DROP_REPEATED_QA_OCCURRENCES = false to get the old behaviour.
    // ---------------------------------------------------------------------------------------------
    static final boolean DROP_REPEATED_QA_OCCURRENCES = true;
    static { System.out.println("[Comparison_Excel] repeated QA occurrences are dropped when a BSCS has more than one CONTROL in QA: " + DROP_REPEATED_QA_OCCURRENCES); }

    private static boolean isControl(Segment s) {
        return "CONTROL".equalsIgnoreCase(getBaseName(s.sheetName));
    }

    private static String occurrenceSignature(Segment s) {
        if (isControl(s)) return "CONTROL";
        return getBaseName(s.sheetName).toUpperCase() + "|" + s.ifhmpsgn + "|" + s.ifhmseqn + "|" + joinAsCommaKeyValue(s.fields);
    }

    static List<Segment> dropRepeatedQaOccurrences(List<Segment> qa, List<Segment> prod, String bscs) {
        if (!DROP_REPEATED_QA_OCCURRENCES || qa == null) return qa;
        int controls = 0;
        for (Segment s : qa) if (isControl(s)) controls++;
        if (controls <= 1) return qa;

        Map<String, Integer> prodCount = new HashMap<>();
        if (prod != null) for (Segment s : prod) prodCount.merge(occurrenceSignature(s), 1, Integer::sum);

        Map<String, Integer> kept = new HashMap<>();
        List<Segment> out = new ArrayList<>();
        List<String> dropped = new ArrayList<>();
        for (Segment s : qa) {
            String sig = occurrenceSignature(s);
            int allowed = Math.max(1, prodCount.getOrDefault(sig, 0));
            int have = kept.getOrDefault(sig, 0);
            if (have >= allowed) { dropped.add(s.sheetName); continue; }
            kept.put(sig, have + 1);
            out.add(s);
        }
        if (!dropped.isEmpty()) {
            System.out.println("[Comparison_Excel] BSCS " + bscs + ": " + controls + " CONTROL segments in QA, first occurrences compared, "
                    + dropped.size() + " repeated QA sheet(s) ignored: " + dropped);
        }
        return out;
    }

    // ---------------------------------------------------------------------------------------------
    // Automatic ignorables (besides IGNORABLE_FIELDS): a difference matching one of these rules goes to the
    // "Ignorables" column instead of "Differences".
    //   Rule 1  Transaction Currency Code (AIRTCUR): value on the first side, blank on the second  -> {AUD : }
    //   Rule 2  the text is identical and only the special (non-ASCII) characters / spaces at the very END differ
    //           e.g. {D1380.36ENDÆž : D1380.36ENDƞ}
    // ---------------------------------------------------------------------------------------------
    static { System.out.println("[Comparison_Excel] auto-ignorable rules ACTIVE (currency blank + trailing special characters)"); }

    static boolean isAutoIgnorable(String key, String v1, String v2) {
        String a = v1 == null ? "" : v1.trim();
        String b = v2 == null ? "" : v2.trim();
        if (a.equals(b)) return false;

        // Rule 1
        String k = key == null ? "" : key.toUpperCase();
        if ((k.startsWith("TRANSACTION CURRENCY CODE") || k.contains("AIRTCUR")) && !a.isEmpty() && b.isEmpty()) {
            return true;
        }

        // Rule 2
        String sa = stripTrailingSpecial(a);
        String sb = stripTrailingSpecial(b);
        // equal after stripping - also when nothing is left: {ž : }, {Æž : ƞ} are the two halves of one odd character
        return sa.equals(sb);
    }

    /**
     * Removes the characters at the very end that are whitespace or non-ASCII (the odd characters such as Æž / ƞ).
     * ASCII punctuation is NOT removed, so a real difference like "100.00" vs "100.00-" (trailing minus) is still reported.
     */
    private static String stripTrailingSpecial(String s) {
        int end = s.length();
        while (end > 0) {
            char c = s.charAt(end - 1);
            if (c > 127 || Character.isWhitespace(c)) end--; else break;
        }
        return s.substring(0, end);
    }

    /** Writes the whole Differences / Matches report once, in the given BSCS order. Returns the report path. */
    static String writeReport(List<CompareResult> results) throws IOException {
        File outFile = new File(OUTPUT_PATH);
        File dir = outFile.getParentFile();
        if (dir != null) dir.mkdirs();

        // Streaming workbook: rows are flushed to a temp file instead of keeping the whole report in memory
        SXSSFWorkbook outWb = new SXSSFWorkbook(1000);
        try {
            Sheet diffSheet  = outWb.createSheet("Differences");
            Sheet matchSheet = outWb.createSheet("Matches");

            CellStyle headerStyle = createHeaderStyle(outWb);
            CellStyle bodyStyle   = createBodyStyleNoWrap(outWb);

            ensureHeader(diffSheet,  DIFF_HEADERS,  headerStyle);
            ensureHeader(matchSheet, MATCH_HEADERS, headerStyle);
            Sheet ignSheet = outWb.createSheet("IgnorablesOnly");
            ensureHeader(ignSheet, DIFF_HEADERS, headerStyle);
            int ignRowIdx = 1;

            int diffRowIdx = 1;
            int matchRowIdx = 1;
            for (CompareResult result : results) {
                for (String[] cells : result.differences) writeRow(diffSheet.createRow(diffRowIdx++), cells, bodyStyle);
                for (String[] cells : result.ignorableOnly) writeRow(ignSheet.createRow(ignRowIdx++), cells, bodyStyle);
                for (String[] cells : result.matches) writeRow(matchSheet.createRow(matchRowIdx++), cells, bodyStyle);
            }

            setWideColumns(diffSheet);
            setWideColumns(matchSheet);
            setWideColumns(ignSheet);

            try (OutputStream out = new FileOutputStream(outFile)) {
                outWb.write(out);
            }
        } finally {
            outWb.dispose();
            outWb.close();
        }
        return OUTPUT_PATH;
    }

    // -------------------------------------------------- sheet pairing ----

    /**
     * Strips trailing " (N)" or "_N" suffixes so that
     * "HOTEL_2", "HOTEL (1)", "HOTEL" all map to base name "HOTEL".
     */
    static String getBaseName(String sheetName) {
        String result = sheetName.replaceAll("\\s*\\(\\d+\\)$", "").trim();
        result = result.replaceAll("_\\d+$", "").trim();
        return result;
    }

    /**
     * Pairs sheets by base name + occurrence index.
     * 1st HOTEL in QA  <-> 1st HOTEL in PROD
     * 2nd HOTEL in QA  <-> 2nd HOTEL in PROD
     * Only fires WARNING when one workbook has more occurrences than the other.
     */
    static List<SheetPairNamed> getAllSheetPairsInFile1OrderThenFile2Extras(List<String> sheetNames1,
                                                                            List<String> sheetNames2) {

        // base name -> ordered list of actual sheet names
        LinkedHashMap<String, List<String>> wb1Groups = new LinkedHashMap<>();
        for (String name : sheetNames1) {
            wb1Groups.computeIfAbsent(getBaseName(name), k -> new ArrayList<>()).add(name);
        }

        LinkedHashMap<String, List<String>> wb2Groups = new LinkedHashMap<>();
        for (String name : sheetNames2) {
            wb2Groups.computeIfAbsent(getBaseName(name), k -> new ArrayList<>()).add(name);
        }

        List<SheetPairNamed> out = new ArrayList<>();
        Set<String> processedBases = new LinkedHashSet<>();

        // wb1 order first
        for (Map.Entry<String, List<String>> entry : wb1Groups.entrySet()) {
            String base = entry.getKey();
            processedBases.add(base);
            List<String> names1 = entry.getValue();
            List<String> names2 = wb2Groups.getOrDefault(base, Collections.emptyList());

            int max = Math.max(names1.size(), names2.size());
            for (int i = 0; i < max; i++) {
                String n1 = (i < names1.size()) ? names1.get(i) : null;
                String n2 = (i < names2.size()) ? names2.get(i) : null;
                // display label: prefer wb1 name, fall back to wb2 name
                String display = (n1 != null) ? n1 : n2;
                out.add(new SheetPairNamed(display, n1, n2));
            }
        }

        // extra base names only in wb2
        for (Map.Entry<String, List<String>> entry : wb2Groups.entrySet()) {
            if (processedBases.contains(entry.getKey())) continue;
            for (String n2 : entry.getValue()) {
                out.add(new SheetPairNamed(n2, null, n2));
            }
        }

        return out;
    }

    // -------------------------------------------------- helpers ----------

    /** Reads every sheet of a File C workbook as a Segment (row 2 columns A/B + Field_Name/Value list). */
    static List<Segment> readSegments(Workbook wb, int fieldCol, int valueCol) {
        DataFormatter fmt = new DataFormatter();
        FormulaEvaluator eval = wb.getCreationHelper().createFormulaEvaluator();
        int inputRowIndex = 1; // Excel row 2 (0-based)

        List<Segment> out = new ArrayList<>();
        for (int i = 0; i < wb.getNumberOfSheets(); i++) {
            Sheet s = wb.getSheetAt(i);
            out.add(new Segment(s.getSheetName(),
                    getCellText(s, inputRowIndex, 0, fmt, eval),
                    getCellText(s, inputRowIndex, 1, fmt, eval),
                    readKeyValueListAllowDuplicates(s, fieldCol, valueCol, true, fmt, eval)));
        }
        return out;
    }

    static void ensureHeader(Sheet sheet, String[] headers, CellStyle headerStyle) {
        if (sheet.getPhysicalNumberOfRows() > 0) return;
        Row h = sheet.createRow(0);
        for (int i = 0; i < headers.length; i++) {
            Cell cell = h.createCell(i);
            cell.setCellValue(headers[i]);
            cell.setCellStyle(headerStyle);
        }
    }

    private static void upsertRows(Sheet sheet, List<String[]> rows, CellStyle style) {
        for (String[] cells : rows) {
            Row row = findRowByVar1Var2(sheet, cells[1], cells[0]);
            if (row == null) row = sheet.createRow(sheet.getLastRowNum() + 1);
            writeRow(row, cells, style);
        }
    }

    static Row findRowByVar1Var2(Sheet sheet, String var1, String var2) {
        DataFormatter fmt = new DataFormatter();
        for (int r = 1; r <= sheet.getLastRowNum(); r++) {
            Row row = sheet.getRow(r);
            if (row == null) continue;
            String c0 = fmt.formatCellValue(row.getCell(0)).trim();
            String c1 = fmt.formatCellValue(row.getCell(1)).trim();
            if (Objects.equals(c0, var1) && Objects.equals(c1, var2)) return row;
        }
        return null;
    }

    static List<KV> readKeyValueListAllowDuplicates(Sheet sheet,
                                                    int keyCol,
                                                    int valCol,
                                                    boolean skipHeader,
                                                    DataFormatter fmt,
                                                    FormulaEvaluator eval) {
        List<KV> out = new ArrayList<>();
        int start = skipHeader ? sheet.getFirstRowNum() + 1 : sheet.getFirstRowNum();
        for (int r = start; r <= sheet.getLastRowNum(); r++) {
            Row row = sheet.getRow(r);
            if (row == null) continue;
            Cell kCell = row.getCell(keyCol, Row.MissingCellPolicy.RETURN_BLANK_AS_NULL);
            if (kCell == null) continue;
            String key = fmt.formatCellValue(kCell, eval).trim();
            if (key.isEmpty()) continue;
            Cell vCell = row.getCell(valCol, Row.MissingCellPolicy.RETURN_BLANK_AS_NULL);
            String value = (vCell == null) ? "" : fmt.formatCellValue(vCell, eval).trim();
            out.add(new KV(key, value));
        }
        return out;
    }

    static String joinAsCommaKeyValue(List<KV> list) {
        StringBuilder sb = new StringBuilder();
        for (KV kv : list) {
            if (sb.length() > 0) sb.append(", ");
            sb.append(kv.asKeyValue());
        }
        return sb.toString();
    }

    static void appendComma(StringBuilder sb, String item) {
        if (item == null || item.isBlank()) return;
        if (sb.length() > 0) sb.append(", ");
        sb.append(item);
    }

    private static String[] reportRow(String... cells) {
        for (String cell : cells) {
            if (cell != null && cell.length() > MAX_CELL_TEXT) {
                throw new IllegalArgumentException("The maximum length of cell contents (text) is "
                        + MAX_CELL_TEXT + " characters");
            }
        }
        return cells;
    }

    static void writeRow(Row row, String[] cells, CellStyle style) {
        for (int i = 0; i < cells.length; i++) {
            createCell(row, i, cells[i], style);
        }
    }

    static void setWideColumns(Sheet sheet) {
        sheet.setColumnWidth(0, 15 * 256);
        sheet.setColumnWidth(1, 15 * 256);
        sheet.setColumnWidth(2, 15 * 256);
        sheet.setColumnWidth(3, 15 * 256);
        sheet.setColumnWidth(4, 15 * 256);
        sheet.setColumnWidth(5, 15 * 256);
        sheet.setColumnWidth(6, 50 * 256);
        sheet.setColumnWidth(7, 30 * 256);//Ignorables
        sheet.setColumnWidth(8, 50 * 256); // Excel1 all
        sheet.setColumnWidth(9, 50 * 256); // Excel2 all
    }
    static Sheet getOrCreateSheet(Workbook wb, String name) {
        Sheet s = wb.getSheet(name);
        return (s != null) ? s : wb.createSheet(name);
    }
    static void createCell(Row row, int col, String value, CellStyle style) {
        Cell cell = row.getCell(col);
        if (cell == null) cell = row.createCell(col);
        cell.setCellValue(value);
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