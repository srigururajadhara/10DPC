package Parser_changes;

import org.apache.poi.ss.usermodel.*;

import java.io.*;
import java.nio.file.*;
import java.util.*;
import java.util.regex.*;

/**
 * Reads the compare_report_*.xlsx (Differences + Matches sheets) and writes
 * a Pass/Fail summary workbook with two sheets: "Fail" and "Pass".
 *
 * Rule for Pass/Fail (per RecordSequence / BSCS):
 *   - Column G "Differences" can list multiple field diffs per segment row,
 *     e.g. "FieldA_D#X {qa : prod}, FieldB_D#Y {qa : prod}"
 *   - Column H "Ignorables" lists which of those exact diff items are OK to
 *     ignore (same text).
 *   - For each segment row, remove any diff item that also appears in
 *     Ignorables. If anything is left over for ANY segment under that
 *     RecordSequence -> FAIL.
 *   - If a RecordSequence has no diff rows at all (only appears in Matches),
 *     or every diff item across all its segments was ignorable -> PASS.
 *
 * Output columns:
 *   Fail sheet: RecordSequence_ScenarioName | Differences (non-ignorable only)
 *   Pass sheet: RecordSequence_ScenarioName | Ignored Differences (informational,
 *               blank if the record had zero diffs at all)
 *
 * Paths are hardcoded below - update them for your environment.
 * Output file name includes a timestamp, so every run produces a new file.
 */
public class TestCase {

    private static final String DIFFERENCES_SHEET = "Differences";
    private static final String MATCHES_SHEET     = "Matches";

    private static final int COL_RECORD_SEQUENCE = 0; // A - BSCS
    private static final int COL_SEGMENT_NAME     = 1; // B - ifhmitem
    private static final int COL_DIFFERENCES      = 6; // G - Differences
    private static final int COL_IGNORABLES       = 7; // H - Ignorables (Differences sheet only)

    // Matches "7609138_Sale_ BSP_ ... .txt" -> group1=7609138, group2=rest (no extension)
    private static final Pattern SCENARIO_FILE_PATTERN =
            Pattern.compile("^(\\d+)_(.+?)(\\.[A-Za-z0-9]+)?$");

    // 1 cm = 28.3465 points (Excel row height is stored in points)
    private static final float ROW_HEIGHT_POINTS = 28.35f;

    // Column width in "character units" (POI's setColumnWidth takes 1/256 of a
    // character width). No true "% of screen" unit exists in Excel, so this is
    // a fixed approximation of roughly half a normal window at default zoom.
    private static final int COLUMN_WIDTH_CHARACTERS = 90;

    public static void main(String[] args) throws Exception {

        String compareReportPath = "C:\\Users\\rsachd6\\Downloads\\compare_report_2026-08-20_22-41-14_0_Set3.xlsx";
        String scenarioFolder    = "C:\\Users\\rsachd6\\Downloads\\Set3";
        String outputFolder      = "C:\\Users\\rsachd6\\Downloads";

        String timestamp = new java.text.SimpleDateFormat("yyyy-MM-dd_HH-mm-ss")
                .format(new java.util.Date());
        String outputXlsxPath = outputFolder + File.separator
                + "pass_fail_summary" + timestamp + ".xlsx";

        Map<String, String> recordSequenceToScenario = buildScenarioLookup(scenarioFolder);

        try (InputStream is = new FileInputStream(compareReportPath);
             Workbook workbook = WorkbookFactory.create(is)) {

            LinkedHashSet<String> allRecordSequences = new LinkedHashSet<>();
            LinkedHashMap<String, List<String>> failDiffsByRecord = new LinkedHashMap<>();
            LinkedHashMap<String, List<String>> ignoredDiffsByRecord = new LinkedHashMap<>();

            // Pull every RecordSequence from Matches sheet first (these are
            // fully clean unless also referenced in Differences below).
            Sheet matchesSheet = workbook.getSheet(MATCHES_SHEET);
            if (matchesSheet != null) {
                collectRecordSequences(matchesSheet, allRecordSequences);
            }

            Sheet diffSheet = workbook.getSheet(DIFFERENCES_SHEET);
            if (diffSheet == null) {
                throw new IllegalStateException("Sheet '" + DIFFERENCES_SHEET + "' not found in " + compareReportPath);
            }

            DataFormatter formatter = new DataFormatter();
            int lastRow = diffSheet.getLastRowNum();

            for (int r = 1; r <= lastRow; r++) { // skip header row 0
                Row row = diffSheet.getRow(r);
                if (row == null) continue;

                String recordSequence = getCell(row, COL_RECORD_SEQUENCE, formatter);
                if (recordSequence.isEmpty()) continue;
                allRecordSequences.add(recordSequence);

                String segmentName = getCell(row, COL_SEGMENT_NAME, formatter);
                String differences = getCell(row, COL_DIFFERENCES, formatter);
                String ignorables  = getCell(row, COL_IGNORABLES, formatter);

                if (differences.isEmpty()) {
                    // No diff on this segment at all. If there's still an
                    // Ignorables value sitting here, surface it as
                    // informational-only on the Pass sheet - it never counts
                    // toward Fail either way.
                    if (!ignorables.isEmpty()) {
                        List<String> ignorableOnly = splitDiffItems(ignorables);
                        if (!ignorableOnly.isEmpty()) {
                            String line = "**" + segmentName + "** - " + String.join(", ", ignorableOnly);
                            ignoredDiffsByRecord.computeIfAbsent(recordSequence, k -> new ArrayList<>()).add(line);
                        }
                    }
                    continue;
                }

                List<String> diffItems = splitDiffItems(differences);
                Set<String> ignorableItems = new HashSet<>(splitDiffItems(ignorables));

                List<String> realDiffs = new ArrayList<>();
                List<String> ignoredDiffs = new ArrayList<>();
                for (String item : diffItems) {
                    if (ignorableItems.contains(item)) {
                        ignoredDiffs.add(item);
                    } else {
                        realDiffs.add(item);
                    }
                }

                if (!realDiffs.isEmpty()) {
                    String line = "**" + segmentName + "** - " + String.join(", ", realDiffs);
                    failDiffsByRecord.computeIfAbsent(recordSequence, k -> new ArrayList<>()).add(line);
                }
                if (!ignoredDiffs.isEmpty()) {
                    String line = "**" + segmentName + "** - " + String.join(", ", ignoredDiffs);
                    ignoredDiffsByRecord.computeIfAbsent(recordSequence, k -> new ArrayList<>()).add(line);
                }
            }

            writePassFailXlsx(outputXlsxPath, allRecordSequences, failDiffsByRecord,
                    ignoredDiffsByRecord, recordSequenceToScenario);

            System.out.println("Done. Total records: " + allRecordSequences.size()
                    + " | Fail: " + failDiffsByRecord.size()
                    + " | Pass: " + (allRecordSequences.size() - failDiffsByRecord.size())
                    + " -> " + outputXlsxPath);
        }
    }

    /** Adds every distinct RecordSequence found in column A of the given sheet. */
    private static void collectRecordSequences(Sheet sheet, Set<String> target) {
        DataFormatter formatter = new DataFormatter();
        int lastRow = sheet.getLastRowNum();
        for (int r = 1; r <= lastRow; r++) {
            Row row = sheet.getRow(r);
            if (row == null) continue;
            String recordSequence = getCell(row, COL_RECORD_SEQUENCE, formatter);
            if (!recordSequence.isEmpty()) target.add(recordSequence);
        }
    }

    /**
     * Splits a "Differences"/"Ignorables" cell into individual diff items.
     * Items are separated by "}," (a closing curly brace followed by a
     * comma) so that commas inside field descriptions, e.g.
     * "Invoice Type Override('DSS-', 'BSP-','BSPD-', 'ARC-')_D#INVTOVR {BSP- : 1}",
     * are NOT treated as separators.
     */
    private static List<String> splitDiffItems(String text) {
        List<String> items = new ArrayList<>();
        if (text == null || text.trim().isEmpty()) return items;
        String[] parts = text.split("\\},\\s*");
        for (String part : parts) {
            String trimmed = part.trim();
            if (trimmed.isEmpty()) continue;
            if (!trimmed.endsWith("}")) trimmed = trimmed + "}";
            items.add(trimmed);
        }
        return items;
    }

    /** Scans the scenario-files folder and builds RecordSequence -> ScenarioName. */
    private static Map<String, String> buildScenarioLookup(String folderPath) throws IOException {
        Map<String, String> map = new HashMap<>();
        Path dir = Paths.get(folderPath);
        if (!Files.isDirectory(dir)) {
            System.err.println("Warning: scenario folder not found: " + folderPath
                    + " (Column 1 will fall back to RecordSequence only)");
            return map;
        }
        try (DirectoryStream<Path> stream = Files.newDirectoryStream(dir)) {
            for (Path p : stream) {
                if (Files.isDirectory(p)) continue;
                String fileName = p.getFileName().toString();
                Matcher m = SCENARIO_FILE_PATTERN.matcher(fileName);
                if (m.matches()) {
                    map.put(m.group(1), m.group(2));
                }
            }
        }
        return map;
    }

    private static String getCell(Row row, int col, DataFormatter formatter) {
        Cell cell = row.getCell(col);
        if (cell == null) return "";
        return formatter.formatCellValue(cell).trim();
    }

    private static void writePassFailXlsx(String outputPath,
                                          LinkedHashSet<String> allRecordSequences,
                                          LinkedHashMap<String, List<String>> failDiffsByRecord,
                                          LinkedHashMap<String, List<String>> ignoredDiffsByRecord,
                                          Map<String, String> recordSequenceToScenario) throws IOException {

        try (Workbook workbook = new org.apache.poi.xssf.usermodel.XSSFWorkbook()) {

            CellStyle wrapStyle = workbook.createCellStyle();
            wrapStyle.setWrapText(true);
            wrapStyle.setVerticalAlignment(VerticalAlignment.TOP);

            Font boldFont = workbook.createFont();
            boldFont.setBold(true);
            CellStyle headerStyle = workbook.createCellStyle();
            headerStyle.setFont(boldFont);

            Sheet failSheet = workbook.createSheet("Fail");
            setupSheet(failSheet, headerStyle, "RecordSequence_ScenarioName", "Differences");

            Sheet passSheet = workbook.createSheet("Pass");
            setupSheet(passSheet, headerStyle, "RecordSequence_ScenarioName", "Ignored Differences (informational)");

            int failRowIndex = 1;
            int passRowIndex = 1;

            for (String recordSequence : allRecordSequences) {
                String scenarioName = recordSequenceToScenario.get(recordSequence);
                String col1 = (scenarioName != null)
                        ? recordSequence + "_" + scenarioName
                        : recordSequence;

                List<String> failLines = failDiffsByRecord.get(recordSequence);
                boolean isFail = failLines != null && !failLines.isEmpty();

                if (isFail) {
                    writeRow(failSheet, failRowIndex++, col1, String.join("\n", failLines), wrapStyle);
                } else {
                    List<String> ignoredLines = ignoredDiffsByRecord.get(recordSequence);
                    String col2 = (ignoredLines != null && !ignoredLines.isEmpty())
                            ? String.join("\n", ignoredLines)
                            : "";
                    writeRow(passSheet, passRowIndex++, col1, col2, wrapStyle);
                }
            }

            try (OutputStream os = new FileOutputStream(outputPath)) {
                workbook.write(os);
            }
        }
    }

    private static void setupSheet(Sheet sheet, CellStyle headerStyle, String col1Header, String col2Header) {
        sheet.setColumnWidth(0, COLUMN_WIDTH_CHARACTERS * 256);
        sheet.setColumnWidth(1, COLUMN_WIDTH_CHARACTERS * 256);

        Row header = sheet.createRow(0);
        header.setHeightInPoints(ROW_HEIGHT_POINTS);
        Cell h1 = header.createCell(0);
        h1.setCellValue(col1Header);
        h1.setCellStyle(headerStyle);
        Cell h2 = header.createCell(1);
        h2.setCellValue(col2Header);
        h2.setCellStyle(headerStyle);
    }

    private static void writeRow(Sheet sheet, int rowIndex, String col1, String col2, CellStyle wrapStyle) {
        Row row = sheet.createRow(rowIndex);
        row.setHeightInPoints(ROW_HEIGHT_POINTS); // 1 cm

        Cell c1 = row.createCell(0);
        c1.setCellValue(col1);
        c1.setCellStyle(wrapStyle);

        Cell c2 = row.createCell(1);
        c2.setCellValue(col2);
        c2.setCellStyle(wrapStyle);
    }
}
