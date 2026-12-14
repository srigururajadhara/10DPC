package Parser_changes;

import org.apache.poi.ss.usermodel.*;
import org.apache.poi.ss.util.CellAddress;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

import java.io.*;
import java.util.ArrayList;
import java.util.List;
import java.util.function.Predicate;

public class SMIR_Extract {
    private static final java.util.concurrent.ConcurrentHashMap<String, Object> FILE_LOCKS =
            new java.util.concurrent.ConcurrentHashMap<>();

    // Mapping_file layout: the raw record goes into Z1 of its sheet,
    // Field_Name is read from column O and the parsed value from column Y.
    static final int RECORD_ROW = 0;       // row 1
    static final int RECORD_COL = 25;      // Z
    static final int FIELD_NAME_COL = 14;  // O
    static final int FIELD_VALUE_COL = 24; // Y

    /** A cell value together with the type it was read as, so it can be written back unchanged. */
    static final class TypedValue {
        final CellType type;
        final Object value;

        TypedValue(CellType type, Object value) {
            this.type = type;
            this.value = value;
        }
    }

    /**
     * In-memory replacement for the File B / File C round trip of Data_Extract.
     * The Mapping_file workbook stays open; each record is written into Z1 of its sheet and that
     * sheet's formulas are re-evaluated in place. The template formulas only reference their own
     * sheet (MID($Z$1, ...)), so re-using one sheet per record type gives the same values as
     * cloning it (REMARK -> REMARK_2) in File B. Not thread-safe: use one instance per thread.
     */
    static final class InMemoryExtractor implements Closeable {
        private final Workbook template;
        private final FormulaEvaluator eval;
        private final DataFormatter fmt = new DataFormatter();

        InMemoryExtractor(byte[] templateBytes) throws IOException {
            template = WorkbookFactory.create(new ByteArrayInputStream(templateBytes));
            eval = template.getCreationHelper().createFormulaEvaluator();
        }

        /** Returns the {Field_Name, Value} rows for one raw record, the same rows segmentsToExcel writes to File C. */
        List<String[]> extract(String templateSheetName, TypedValue record) {
            Sheet sheet = template.getSheet(templateSheetName);
            if (sheet == null) throw new IllegalArgumentException("Target sheet not found: " + templateSheetName);
            Row row = sheet.getRow(RECORD_ROW);
            if (row == null) row = sheet.createRow(RECORD_ROW);
            writeTypedValue(row.getCell(RECORD_COL, Row.MissingCellPolicy.CREATE_NULL_AS_BLANK), record);
            eval.clearAllCachedResultValues(); // Z1 changed -> recalculate the sheet's formulas
            return readSegmentRows(sheet, FIELD_NAME_COL, FIELD_VALUE_COL, fmt, eval);
        }

        @Override
        public void close() throws IOException {
            template.close();
        }
    }

    //old public static void Data_Extract(String Segment_Name,int row, int bscs,int ifhmpsgn,int ifhmseqn) throws Exception {
    public static void Data_Extract(String driverFilePath,
                                    String fileBPath,
                                    String fileCPath,     // <-- NEW
                                    int excelRowNumber,
                                    int bValue,
                                    String effectiveSheet,
                                    int eValue,
                                    int fValue,
                                    int gValue,
                                    String hValue) throws Exception {

        // Source: Sheet1!H2
        String sourceSheetName = "Sheet1";
        int srcRow = excelRowNumber-1; // row 2 -> index 1
        int srcCol = 7; // H -> index 7
        // Target: Sheet1!Z1
        int dstRow = RECORD_ROW;
        int dstCol = RECORD_COL;
        Object lock = FILE_LOCKS.computeIfAbsent(new File(fileBPath).getAbsolutePath(), k -> new Object());
        synchronized (lock) {
            copyCellValue(driverFilePath, sourceSheetName, srcRow, srcCol,
                    fileBPath, effectiveSheet, dstRow, dstCol);
        }
        // System.out.println("Copied Sheet1!H2 -> Sheet1!Z1 successfully.");

        // -------------------- INPUTS (set these) --------------------
        String sourceSheetName1 = effectiveSheet;

        // Source columns to copy (0-based)
        // col1=14 and col2=24
        int col1 = FIELD_NAME_COL;
        int col2 = FIELD_VALUE_COL;
        // Output workbook path
        // Variables initialized in main
        String var1 = Integer.toString(eValue);
        String var2 = String.valueOf(gValue);
        // Target sheet name created as per variable
        // <-- sheet will be named "ABC"
        // Output headers
        String headerVar1 = "ifhmpsgn";
        String headerVar2 = "ifhmseqn";
        String headerA = "Field_Name";
        String headerB = "Value";
        // ------------------------------------------------------------
        /*  exportTwoColumnsWithVar1Var2(
                sourcePath, sourceSheetName, col1, col2,
                outputPath, Segment,
                headerVar1, headerVar2, headerA, headerB,
                var1, var2
        );*/
        // ---- variables to write into first two columns in target ----

        Object lock1 = FILE_LOCKS.computeIfAbsent(new File(fileCPath).getAbsolutePath(), k -> new Object());
        synchronized (lock1) {
            segmentsToExcel(fileBPath, effectiveSheet, col1, col2,
                    fileCPath, effectiveSheet,
                    headerVar1, headerVar2,
                    headerA, headerB,
                    var1, var2);
        }
    }

    /**
     * Creates/uses sheet named exactly outputSheetName (Segment).
     * Writes Var1/Var2 in first two columns, then copies source col1/col2.
     *
     * Output columns:
     *   A = var1
     *   B = var2
     *   C = value from source col1
     *   D = value from source col2
     */
    static void exportTwoColumnsWithVar1Var2(String sourcePath,
                                             String sourceSheetName,
                                             int col1,
                                             int col2,
                                             String outputPath,
                                             String outputSheetName,
                                             String headerVar1,
                                             String headerVar2,
                                             String headerA,
                                             String headerB,
                                             String var1,
                                             String var2) throws Exception {

        // ---- open source workbook ----
        try (InputStream in = new FileInputStream(sourcePath);
             Workbook srcWb = WorkbookFactory.create(in)) {

            Sheet srcSheet = srcWb.getSheet(sourceSheetName);
            if (srcSheet == null) throw new IllegalArgumentException("Source sheet not found: " + sourceSheetName);

            DataFormatter fmt = new DataFormatter();
            FormulaEvaluator eval = srcWb.getCreationHelper().createFormulaEvaluator();

            // ---- open existing output workbook if present; otherwise create new ----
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
                // ---- create OR reuse sheet exactly by variable name ----
                String sheetName = outputSheetName;
                if (sheetName.length() > 31) sheetName = sheetName.substring(0, 31); // Excel sheet name limit

                Sheet outSheet = outWb.getSheet(sheetName);
                if (outSheet == null) outSheet = outWb.createSheet(sheetName);

                // ---------- Header style ----------
                Font headerFont = outWb.createFont();
                headerFont.setBold(true);

                CellStyle headerStyle = outWb.createCellStyle();
                headerStyle.setFont(headerFont);
                headerStyle.setFillForegroundColor(IndexedColors.GREY_25_PERCENT.getIndex());
                headerStyle.setFillPattern(FillPatternType.SOLID_FOREGROUND);
                headerStyle.setBorderBottom(BorderStyle.THIN);
                headerStyle.setBorderTop(BorderStyle.THIN);
                headerStyle.setBorderLeft(BorderStyle.THIN);
                headerStyle.setBorderRight(BorderStyle.THIN);

                // ---- Create header if sheet is empty ----
                if (outSheet.getPhysicalNumberOfRows() == 0) {
                    Row headerRow = outSheet.createRow(0);

                    Cell hv1 = headerRow.createCell(0);
                    hv1.setCellValue(headerVar1);
                    hv1.setCellStyle(headerStyle);

                    Cell hv2 = headerRow.createCell(1);
                    hv2.setCellValue(headerVar2);
                    hv2.setCellStyle(headerStyle);

                    Cell h1 = headerRow.createCell(2);
                    h1.setCellValue(headerA);
                    h1.setCellStyle(headerStyle);

                    Cell h2 = headerRow.createCell(3);
                    h2.setCellValue(headerB);
                    h2.setCellStyle(headerStyle);
                }

                // ---- Append after last row ----
                int outRowIdx = outSheet.getLastRowNum() + 1;

                int firstRow = srcSheet.getFirstRowNum();
                int lastRow = srcSheet.getLastRowNum();

                // Skip source header row -> firstRow + 1
                for (int r = firstRow + 1; r <= lastRow; r++) {
                    Row srcRow = srcSheet.getRow(r);
                    if (srcRow == null) continue;

                    Cell c1 = srcRow.getCell(col1, Row.MissingCellPolicy.RETURN_BLANK_AS_NULL);
                    Cell c2 = srcRow.getCell(col2, Row.MissingCellPolicy.RETURN_BLANK_AS_NULL);

                    String v1 = (c1 == null) ? "" : fmt.formatCellValue(c1, eval).trim();
                    String v2 = (c2 == null) ? "" : fmt.formatCellValue(c2, eval).trim();

                    // skip fully empty lines
                    if (v1.isEmpty() && v2.isEmpty()) continue;

                    Row outRow = outSheet.createRow(outRowIdx++);

                    // A,B = var1,var2
                    outRow.createCell(0).setCellValue(var1);
                    outRow.createCell(1).setCellValue(var2);

                    // C,D = copied values
                    outRow.createCell(2).setCellValue(v1);
                    outRow.createCell(3).setCellValue(v2);
                }

                outSheet.autoSizeColumn(0);
                outSheet.autoSizeColumn(1);
                outSheet.autoSizeColumn(2);
                outSheet.autoSizeColumn(3);

                // ---- write back ----
                safeWriteWorkbook(outWb, outputPath);
            } finally {
                outWb.close();
            }
        }
    }


    static void segmentsToExcel(String sourcePath,
                                String sourceSheetName,
                                int col1,
                                int col2,
                                String outputPath,
                                String outputSheetName,
                                String headerVar1,
                                String headerVar2,
                                String headerA,
                                String headerB,
                                String var1,
                                String var2) throws Exception {

        File srcFile = new File(sourcePath);

        // Guard: if File B doesn't exist yet, skip this call
        if (!srcFile.exists() || srcFile.length() == 0) {
            System.out.println("segmentsToExcel SKIP: sourcePath not found/empty: " + srcFile.getAbsolutePath());
            return;
        }

        File outDir = new File(outputPath).getParentFile();
        if (outDir != null) outDir.mkdirs();

        // ---- open source workbook ----
        try (InputStream in = new FileInputStream(srcFile);
             Workbook srcWb = WorkbookFactory.create(in)) {

            Sheet srcSheet = srcWb.getSheet(sourceSheetName);
            if (srcSheet == null) throw new IllegalArgumentException("Source sheet not found: " + sourceSheetName);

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
                String finalSheetName = makeUniqueSheetName(outWb, outputSheetName);
                Sheet outSheet = outWb.createSheet(finalSheetName);

                DataFormatter fmt = new DataFormatter();
                FormulaEvaluator eval = srcWb.getCreationHelper().createFormulaEvaluator();

                Font headerFont = outWb.createFont();
                headerFont.setBold(true);

                CellStyle headerStyle = outWb.createCellStyle();
                headerStyle.setFont(headerFont);
                headerStyle.setFillForegroundColor(IndexedColors.GREY_25_PERCENT.getIndex());
                headerStyle.setFillPattern(FillPatternType.SOLID_FOREGROUND);

                headerStyle.setBorderBottom(BorderStyle.THIN);
                headerStyle.setBorderTop(BorderStyle.THIN);
                headerStyle.setBorderLeft(BorderStyle.THIN);
                headerStyle.setBorderRight(BorderStyle.THIN);

                Row headerRow = outSheet.createRow(0);

                Cell hv1 = headerRow.createCell(0);
                hv1.setCellValue(headerVar1);
                hv1.setCellStyle(headerStyle);

                Cell hv2 = headerRow.createCell(1);
                hv2.setCellValue(headerVar2);
                hv2.setCellStyle(headerStyle);

                Cell h1 = headerRow.createCell(2);
                h1.setCellValue(headerA);
                h1.setCellStyle(headerStyle);

                Cell h2 = headerRow.createCell(3);
                h2.setCellValue(headerB);
                h2.setCellStyle(headerStyle);

                int outRowIdx = 1;
                for (String[] field : readSegmentRows(srcSheet, col1, col2, fmt, eval)) {
                    Row outRow = outSheet.createRow(outRowIdx++);
                    outRow.createCell(0).setCellValue(var1);
                    outRow.createCell(1).setCellValue(var2);
                    outRow.createCell(2).setCellValue(field[0]);
                    outRow.createCell(3).setCellValue(field[1]);
                }

                safeWriteWorkbook(outWb, outputPath);
            } finally {
                outWb.close();
            }
        }
    }

    /**
     * Reads the {Field_Name, Value} rows of one parsed segment sheet.
     * Field_Name is the col1 (O) value combined with column F; rows where both O and col2 (Y) are empty are skipped.
     */
    static List<String[]> readSegmentRows(Sheet srcSheet, int col1, int col2,
                                          DataFormatter fmt, FormulaEvaluator eval) {
        List<String[]> rows = new ArrayList<>();

        int firstRow = srcSheet.getFirstRowNum();
        int lastRow = srcSheet.getLastRowNum();

        // Column F (0-based) used as the discriminator that gets combined
        // with the Column O value (col1) to form a unique Field_Name.
        int colF = 5; // F

        for (int r = firstRow ; r <= lastRow; r++) {
            Row srcRow = srcSheet.getRow(r);
            if (srcRow == null) continue;

            Cell c1 = srcRow.getCell(col1, Row.MissingCellPolicy.RETURN_BLANK_AS_NULL);
            Cell c2 = srcRow.getCell(col2, Row.MissingCellPolicy.RETURN_BLANK_AS_NULL);
            Cell cF = srcRow.getCell(colF, Row.MissingCellPolicy.RETURN_BLANK_AS_NULL);

            String v1 = (c1 == null) ? "" : fmt.formatCellValue(c1, eval).trim();
            String v2 = (c2 == null) ? "" : fmt.formatCellValue(c2, eval).trim();
            String vF = (cF == null) ? "" : fmt.formatCellValue(cF, eval).trim();

            if (v1.isEmpty() && v2.isEmpty()) continue;

            // Composite Field_Name: ColumnO_value + "_" + ColumnF_value
            // Falls back to the plain O value if F is blank (avoids trailing "_").
            String fieldName = vF.isEmpty() ? v1 : (v1 + "_" + vF);
            rows.add(new String[]{fieldName, v2});
        }
        return rows;
    }

    // Makes sure we don't overwrite an existing sheet; appends " (1)", " (2)", etc.
    private static String makeUniqueSheetName(Workbook wb, String baseName) {
        return makeUniqueSheetName(name -> wb.getSheet(name) != null, baseName);
    }

    static String makeUniqueSheetName(Predicate<String> sheetExists, String baseName) {
        String safeBase = baseName;
        if (safeBase.length() > 31) safeBase = safeBase.substring(0, 31);

        if (!sheetExists.test(safeBase)) return safeBase;

        for (int i = 1; i < 1000; i++) {
            String suffix = " (" + i + ")";
            int maxBaseLen = 31 - suffix.length();
            String trimmedBase = safeBase.length() > maxBaseLen ? safeBase.substring(0, maxBaseLen) : safeBase;
            String candidate = trimmedBase + suffix;

            if (!sheetExists.test(candidate)) return candidate;
        }
        throw new IllegalStateException("Could not create a unique sheet name for: " + baseName);
    }
    static void copyCellValue(
            String sourcePath, String sourceSheetName, int srcRow, int srcCol,
            String targetPath, String targetSheetName, int dstRow, int dstCol
    ) throws Exception {

        // ---- lock by target file so multiple writes don't overwrite each other ----
        Object lock = FILE_LOCKS.computeIfAbsent(new File(targetPath).getAbsolutePath(), k -> new Object());

        synchronized (lock) {
            TypedValue value;
            // ---- Read from source ----
            try (InputStream srcIn = new FileInputStream(sourcePath);
                 Workbook srcWb = WorkbookFactory.create(srcIn)) {

                Sheet srcSheet = srcWb.getSheet(sourceSheetName);
                if (srcSheet == null) throw new IllegalArgumentException("Source sheet not found: " + sourceSheetName);

                Row r = srcSheet.getRow(srcRow);
                if (r == null) throw new IllegalArgumentException("Source row not found: " + (srcRow + 1));

                Cell c = r.getCell(srcCol, Row.MissingCellPolicy.RETURN_BLANK_AS_NULL);
                if (c == null) throw new IllegalArgumentException("Source cell not found at row=" + (srcRow + 1) + " col=" + (srcCol + 1));

                value = readTypedValue(c, srcWb.getCreationHelper().createFormulaEvaluator());
            }

            // ---- Write to target (safe open/overwrite) ----
            File targetFile = new File(targetPath);
            if (!targetFile.exists()) {
                throw new FileNotFoundException("Target file not found: " + targetFile.getAbsolutePath());
            }

            // Use OPCPackage for .xlsx for safer read/write cycles
            try (org.apache.poi.openxml4j.opc.OPCPackage pkg =
                         org.apache.poi.openxml4j.opc.OPCPackage.open(
                                 targetFile,
                                 org.apache.poi.openxml4j.opc.PackageAccess.READ_WRITE
                         );
                 Workbook dstWb = new XSSFWorkbook(pkg)) {

                Sheet dstSheet = dstWb.getSheet(targetSheetName);
                if (dstSheet == null) throw new IllegalArgumentException("Target sheet not found: " + targetSheetName);
                Row dr = dstSheet.getRow(dstRow);
                if (dr == null) dr = dstSheet.createRow(dstRow);
                Cell dc = dr.getCell(dstCol, Row.MissingCellPolicy.CREATE_NULL_AS_BLANK);
                writeTypedValue(dc, value);
                // Recalc on open
                dstWb.setForceFormulaRecalculation(true);
                // Optional "click somewhere else" behavior when opening Excel
                int sheetIndex = dstWb.getSheetIndex(dstSheet);
                dstWb.setActiveSheet(sheetIndex);
                dstWb.setSelectedTab(sheetIndex);
                dstSheet.setActiveCell(new CellAddress("Z2"));
                // Write back to same file
                safeWriteWorkbook(dstWb, targetPath);
            }
        }
    }

    /** Reads a cell's value keeping its type; formula cells are evaluated. */
    static TypedValue readTypedValue(Cell c, FormulaEvaluator eval) {
        Object value;
        CellType type = c.getCellType();

        if (type == CellType.FORMULA) {
            CellValue cv = eval.evaluate(c);
            type = cv.getCellType();
            value = switch (type) {
                case STRING -> cv.getStringValue();
                case BOOLEAN -> cv.getBooleanValue();
                case NUMERIC -> cv.getNumberValue();
                case BLANK -> "";
                default -> cv.formatAsString();
            };
        } else {
            value = switch (type) {
                case STRING -> c.getStringCellValue();
                case BOOLEAN -> c.getBooleanCellValue();
                case NUMERIC -> c.getNumericCellValue();
                case BLANK -> "";
                default -> c.toString();
            };
        }
        return new TypedValue(type, value);
    }

    static void writeTypedValue(Cell dc, TypedValue v) {
        // If target cell contains a formula and you want to overwrite it with a value, clear formula first
        if (dc.getCellType() == CellType.FORMULA) {
            dc.setBlank();
        }
        switch (v.type) {
            case STRING -> dc.setCellValue(String.valueOf(v.value));
            case BOOLEAN -> dc.setCellValue((Boolean) v.value);
            case NUMERIC -> dc.setCellValue(((Number) v.value).doubleValue());
            case BLANK -> dc.setBlank();
            default -> dc.setCellValue(String.valueOf(v.value));
        }
    }

    static void safeWriteWorkbook(Workbook wb, String targetPath) throws IOException {
        File target = new File(targetPath);
        File dir = target.getParentFile();
        if (dir != null) dir.mkdirs();

        File tmp = new File(targetPath + "." + System.nanoTime() + ".tmp");

        try (OutputStream out = new FileOutputStream(tmp)) {
            wb.write(out);
        }

        if (target.exists() && !target.delete()) {
            throw new IOException("Cannot delete existing file: " + target.getAbsolutePath());
        }
        if (!tmp.renameTo(target)) {
            throw new IOException("Cannot rename tmp to target: " + tmp.getAbsolutePath() + " -> " + target.getAbsolutePath());
        }
    }
}
