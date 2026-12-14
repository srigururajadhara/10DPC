package Parser_changes;

import java.sql.*;
import java.util.*;
import org.apache.poi.ss.usermodel.*;

/**
 * RecordDeleter
 * ---------------------------------------------------------------------
 * Deletes rows across ~50 tables using three kinds of keys:
 *   - TRNR            (transaction number, e.g. INTRNR, TKTRNR, ...)
 *   - BSCS             (e.g. IFSMBSCS, DEBSCS, ...)
 *   - RECORD_LOCATOR   (e.g. AEIFLKPF.IFLKALRL, matched via TRIM(...) = ?)
 *
 * Input sources (all read automatically from the Excel file produced by
 * the earlier Read_Excel / TicketDataExtractor program):
 *   - TRNR            <- "tktrnr" column
 *   - BSCS             <- "record_sequence" column (bscs = record_sequence)
 *   - RECORD_LOCATOR   <- "recordLocator" column
 *
 * SAFETY:
 *   - DRY_RUN = true by default. In dry-run mode, every delete is
 *     printed (table, column, key type, values) but NOTHING is executed
 *     against the database.
 *   - When DRY_RUN = false, all deletes run inside a SINGLE transaction.
 *     If anything fails partway through, the whole transaction is rolled
 *     back — you never end up with a half-deleted set of tables.
 *   - Values are batched into chunks (CHUNK_SIZE) inside IN (...) clauses
 *     instead of one query per value, to keep the number of round trips
 *     sane when there are many trnr/bscs values.
 *   - Before running for real, re-check the rule list against your
 *     actual queries — some tables (demstp, iemstp, icmstp) intentionally
 *     appear twice with two different key columns.
 * ---------------------------------------------------------------------
 */
public class RecordDeleter {

    // ---- Configure these for your environment -----------------------
    private static final String DB_URL      = "jdbc:postgresql://pgsql14-amos-qa-01-use1.cluster-cy9gxelbnudo.us-east-1.rds.amazonaws.com:8715/amos_gbt";
    private static final String DB_USER     = "amos_gbt_rw_user";
    private static final String DB_PASSWORD = "Gbt@rw123";
    private static final String JDBC_DRIVER = "org.postgresql.Driver";

    // Path to the Excel file produced by the earlier extraction step
    private static final String INPUT_XLSX = "C:\\Users\\rsachd6\\OneDrive - Global Business Travel\\Desktop\\ticket_extract_output.xlsx";
    private static final String INPUT_SHEET_NAME = "TicketData";

    // bscs = record_sequence, read automatically from the same Excel file
    // (see readKeysFromExcel below) — no manual list needed anymore.

    // Flip to false only when you're ready to actually delete.
    private static final boolean DRY_RUN = false;

    // How many values to put in a single IN (...) clause per DELETE.
    private static final int CHUNK_SIZE = 500;

    enum KeyType { TRNR, BSCS, RECORD_LOCATOR }

    /** One row of the "list of queries" you provided: which table/column to delete by which key. */
    static class DeleteRule {
        final String table;
        final String column;
        final KeyType keyType;

        DeleteRule(String table, String column, KeyType keyType) {
            this.table = table;
            this.column = column;
            this.keyType = keyType;
        }
    }

    // ---------------------------------------------------------------
    // Full rule set, transcribed from the supplied DELETE statements.
    // Duplicates (e.g. INMSTP/INTRNR, RMMSTPCC/RMCTRNR appearing twice)
    // are collapsed to a single rule. Tables that legitimately need
    // deleting by two different columns (demstp, iemstp, icmstp) keep
    // both rules.
    // ---------------------------------------------------------------
    static final List<DeleteRule> RULES = Arrays.asList(
            // ---- keyed by transaction number (trnr) ----
            new DeleteRule("INMSTP",     "INTRNR",   KeyType.TRNR),
            new DeleteRule("MPMSTP",     "MPTRNR",   KeyType.TRNR),
            new DeleteRule("TKMSTP",     "TKTRNR",   KeyType.TRNR),
            new DeleteRule("URMSTP",     "URTRNR",   KeyType.TRNR),
            new DeleteRule("ASMSTP",     "ASTRNR",   KeyType.TRNR),
            new DeleteRule("CRMSTP",     "CRTRNR",   KeyType.TRNR),
            new DeleteRule("HTMSTP",     "HTTRNR",   KeyType.TRNR),
            new DeleteRule("TUMSTP",     "TUTRNR",   KeyType.TRNR),
            new DeleteRule("PSMSTP",     "PSTRNR",   KeyType.TRNR),
            new DeleteRule("UDMSTP",     "UDTRNR",   KeyType.TRNR),
            new DeleteRule("TAMSTP",     "TATRNR",   KeyType.TRNR),
            new DeleteRule("TDMSTP",     "TDTRNR",   KeyType.TRNR),
            new DeleteRule("RMMSTP",     "RMTRNR",   KeyType.TRNR),
            new DeleteRule("RMMSTPCC",   "RMCTRNR",  KeyType.TRNR),
            new DeleteRule("IHMSTP",     "IHTRNR",   KeyType.TRNR),
            new DeleteRule("RNMSTP",     "RNTRNR",   KeyType.TRNR),
            new DeleteRule("ICMSTP",     "ICTRNR",   KeyType.TRNR),
            new DeleteRule("AEVPEXPF",   "VPTRNR",   KeyType.TRNR),
            new DeleteRule("PNMSTP",     "PNTRNR",   KeyType.TRNR),
            new DeleteRule("TXMSTP",     "TXTRNR",   KeyType.TRNR),
            new DeleteRule("UDMSTPE",    "UETRNR",   KeyType.TRNR),
            new DeleteRule("IXMSTP",     "IXTRNR",   KeyType.TRNR),
            new DeleteRule("AEGFIVPF",   "TITRNR",   KeyType.TRNR),
            new DeleteRule("AEGFCAPF",   "TCTRNR",   KeyType.TRNR),
            new DeleteRule("AEGFHOPF",   "THTRNR",   KeyType.TRNR),
            new DeleteRule("AEGFTUPF",   "TRTRNR",   KeyType.TRNR),
            new DeleteRule("AEGFIRPF",   "TPTRNR",   KeyType.TRNR),
            new DeleteRule("AEGFCOPF1",  "CO1TRNR",  KeyType.TRNR),
            new DeleteRule("AEGFCOPF2",  "GF2TRNR",  KeyType.TRNR),
            new DeleteRule("AEGTRCOPF",  "GTTRNR",   KeyType.TRNR),
            new DeleteRule("AEDSTCOPF",  "DTTRNR",   KeyType.TRNR),
            new DeleteRule("AEGFFNPF",   "FNTRNR",   KeyType.TRNR),
            new DeleteRule("AEGFMSPF",   "MSTRNR",   KeyType.TRNR),
            new DeleteRule("AEGFCOPF",   "GFTRNR",   KeyType.TRNR),
            new DeleteRule("AEGFFDPF",   "TFTRNR",   KeyType.TRNR),
            new DeleteRule("AEGFFPPF",   "GPTRNR",   KeyType.TRNR),
            new DeleteRule("AEGFRSPF",   "GRTRNR",   KeyType.TRNR),
            new DeleteRule("AEGFRSPF1",  "GR1TRNR",  KeyType.TRNR),
            new DeleteRule("AEGFRSPF2",  "GR2TRNR",  KeyType.TRNR),
            new DeleteRule("AENSCOPF",   "NSTRNR",   KeyType.TRNR),
            new DeleteRule("AENSCOPF1",  "NS1TRNR",  KeyType.TRNR),
            new DeleteRule("AENSEXPF",   "EXTRNR",   KeyType.TRNR),
            new DeleteRule("IEMSTP",     "IETRNR",   KeyType.TRNR),
            new DeleteRule("DEMSTP",     "DETRNR",   KeyType.TRNR),
            new DeleteRule("EHMSTP",     "EHTRNR",   KeyType.TRNR),
            new DeleteRule("EDMSTP",     "EDTRNR",   KeyType.TRNR),
            new DeleteRule("TPMSTP",     "TPTRNR",   KeyType.TRNR),
            new DeleteRule("PAMSTP",     "PATRNR",   KeyType.TRNR),
            new DeleteRule("PYMSTP",     "PYTRNR",   KeyType.TRNR),
            new DeleteRule("AEGFDQPF",   "DQTRNR",   KeyType.TRNR),
            new DeleteRule("LKMSTP",   "LKTRNR",   KeyType.TRNR),

            // ---- keyed by bscs ----
            new DeleteRule("AEIFSMPF",   "IFSMBSCS", KeyType.BSCS),
            new DeleteRule("AEIFHMPF",   "IFHMBSCS", KeyType.BSCS),
            new DeleteRule("DEMSTP",     "DEBSCS",   KeyType.BSCS),
            new DeleteRule("IEMSTP",     "IEBSCS",   KeyType.BSCS),
            new DeleteRule("ICMSTP",     "ICBSCS",   KeyType.BSCS),
            new DeleteRule("AESTMSTP",   "STMBSCS",  KeyType.BSCS),


            // ---- keyed by record locator ----
            new DeleteRule("AEIFLKPF",   "IFLKALRL", KeyType.RECORD_LOCATOR)
    );

    public static void main(String[] args) {
        try {
            Class.forName(JDBC_DRIVER);
        } catch (ClassNotFoundException e) {
            System.err.println("JDBC driver not found on classpath: " + JDBC_DRIVER);
            return;
        }

        // Step 1: read trnr, bscs (record_sequence), and recordLocator values from the
        // earlier extractor's Excel output
        List<Long> trnrValues;
        List<Long> bscsValues;
        List<String> recordLocators;
        try {
            Object[] loaded = readKeysFromExcel(INPUT_XLSX, INPUT_SHEET_NAME);
            trnrValues = (List<Long>) loaded[0];
            bscsValues = (List<Long>) loaded[1];
            recordLocators = (List<String>) loaded[2];
        } catch (Exception e) {
            System.err.println("Failed to read input Excel file: " + e.getMessage());
            e.printStackTrace();
            return;
        }

        System.out.println("Loaded " + trnrValues.size() + " trnr value(s), "
                + bscsValues.size() + " bscs (record_sequence) value(s), and "
                + recordLocators.size() + " record locator(s) from " + INPUT_XLSX);

        if (trnrValues.isEmpty() && bscsValues.isEmpty() && recordLocators.isEmpty()) {
            System.out.println("No key values available (trnr / bscs / record locator are all empty). Nothing to delete.");
            return;
        }

        if (DRY_RUN) {
            System.out.println("\n=== DRY RUN — no statements will be executed against the database ===\n");
            for (DeleteRule rule : RULES) {
                previewRule(rule, trnrValues, bscsValues, recordLocators);
            }
            System.out.println("\nDry run complete. Set DRY_RUN = false to actually delete.");
            return;
        }

        // Step 2: real run — everything in one transaction, rollback on any failure
        try (Connection conn = DriverManager.getConnection(DB_URL, DB_USER, DB_PASSWORD)) {
            conn.setAutoCommit(false);
            long totalDeleted = 0;

            try {
                for (DeleteRule rule : RULES) {
                    totalDeleted += executeRule(conn, rule, trnrValues, bscsValues, recordLocators);
                }
                conn.commit();
                System.out.println("\nAll deletes committed successfully. Total rows deleted: " + totalDeleted);
            } catch (SQLException e) {
                System.err.println("Error during delete — rolling back entire transaction: " + e.getMessage());
                conn.rollback();
                throw e;
            }

        } catch (SQLException e) {
            System.err.println("Database error: " + e.getMessage());
            e.printStackTrace();
        }
    }

    /**
     * Reads "tktrnr" (trnr), "record_sequence" (bscs), and "recordLocator" columns
     * from the earlier extractor's output Excel file.
     * Returns {List<Long> trnrValues, List<Long> bscsValues, List<String> recordLocators}.
     */
    @SuppressWarnings("unchecked")
    private static Object[] readKeysFromExcel(String filePath, String sheetName) throws Exception {
        List<Long> trnrValues = new ArrayList<>();
        List<Long> bscsValues = new ArrayList<>();
        List<String> recordLocators = new ArrayList<>();

        try (java.io.FileInputStream fis = new java.io.FileInputStream(filePath);
             Workbook workbook = WorkbookFactory.create(fis)) {

            Sheet sheet = workbook.getSheet(sheetName);
            if (sheet == null) {
                throw new IllegalStateException("Sheet '" + sheetName + "' not found in " + filePath);
            }

            Row headerRow = sheet.getRow(0);
            int tktrnrCol = -1;
            int recordSequenceCol = -1;
            int recordLocatorCol = -1;
            for (Cell cell : headerRow) {
                String header = cell.getStringCellValue().trim();
                if (header.equalsIgnoreCase("tktrnr")) {
                    tktrnrCol = cell.getColumnIndex();
                } else if (header.equalsIgnoreCase("record_sequence")) {
                    recordSequenceCol = cell.getColumnIndex();
                } else if (header.equalsIgnoreCase("recordLocator")) {
                    recordLocatorCol = cell.getColumnIndex();
                }
            }
            if (tktrnrCol == -1) {
                throw new IllegalStateException("Column 'tktrnr' not found in header row of " + filePath);
            }
            if (recordSequenceCol == -1) {
                throw new IllegalStateException("Column 'record_sequence' not found in header row of " + filePath);
            }
            if (recordLocatorCol == -1) {
                throw new IllegalStateException("Column 'recordLocator' not found in header row of " + filePath);
            }

            DataFormatter formatter = new DataFormatter();
            for (int r = 1; r <= sheet.getLastRowNum(); r++) {
                Row row = sheet.getRow(r);
                if (row == null) {
                    continue;
                }

                Cell trnrCell = row.getCell(tktrnrCol);
                String trnrText = trnrCell != null ? formatter.formatCellValue(trnrCell).trim() : "";
                if (!trnrText.isEmpty()) {
                    try {
                        trnrValues.add(Long.parseLong(trnrText));
                    } catch (NumberFormatException nfe) {
                        System.err.println("Skipping non-numeric tktrnr value on row " + (r + 1) + ": " + trnrText);
                    }
                }

                Cell bscsCell = row.getCell(recordSequenceCol);
                String bscsText = bscsCell != null ? formatter.formatCellValue(bscsCell).trim() : "";
                if (!bscsText.isEmpty()) {
                    try {
                        bscsValues.add(Long.parseLong(bscsText));
                    } catch (NumberFormatException nfe) {
                        System.err.println("Skipping non-numeric record_sequence value on row " + (r + 1) + ": " + bscsText);
                    }
                }

                Cell locatorCell = row.getCell(recordLocatorCol);
                String locatorText = locatorCell != null ? formatter.formatCellValue(locatorCell).trim() : "";
                if (!locatorText.isEmpty()) {
                    recordLocators.add(locatorText);
                }
            }
        }

        return new Object[]{trnrValues, bscsValues, recordLocators};
    }

    /** Prints what WOULD be executed for a given rule, without touching the database. */
    private static void previewRule(DeleteRule rule, List<Long> trnrValues, List<Long> bscsValues, List<String> recordLocators) {
        switch (rule.keyType) {
            case TRNR:
                if (trnrValues.isEmpty()) {
                    return;
                }
                for (List<Long> chunk : chunkList(trnrValues, CHUNK_SIZE)) {
                    System.out.println("DELETE FROM " + rule.table + " WHERE " + rule.column
                            + " IN (" + chunk.size() + " value(s)) -- e.g. " + sample(chunk));
                }
                break;
            case BSCS:
                if (bscsValues.isEmpty()) {
                    return;
                }
                for (List<Long> chunk : chunkList(bscsValues, CHUNK_SIZE)) {
                    System.out.println("DELETE FROM " + rule.table + " WHERE " + rule.column
                            + " IN (" + chunk.size() + " value(s)) -- e.g. " + sample(chunk));
                }
                break;
            case RECORD_LOCATOR:
                if (recordLocators.isEmpty()) {
                    return;
                }
                for (String locator : recordLocators) {
                    System.out.println("DELETE FROM " + rule.table + " WHERE TRIM(" + rule.column + ") = '" + locator + "'");
                }
                break;
        }
    }

    /** Executes a rule for real, returns number of rows deleted. */
    static long executeRule(Connection conn, DeleteRule rule, List<Long> trnrValues,
                            List<Long> bscsValues, List<String> recordLocators) throws SQLException {
        long t0 = System.nanoTime();
        long deleted = 0;

        switch (rule.keyType) {
            case TRNR:
                deleted += deleteByLongList(conn, rule.table, rule.column, trnrValues);
                break;
            case BSCS:
                deleted += deleteByLongList(conn, rule.table, rule.column, bscsValues);
                break;
            case RECORD_LOCATOR:
                deleted += deleteByLocatorList(conn, rule.table, rule.column, recordLocators);
                break;
        }

        double secs = (System.nanoTime() - t0) / 1e9;
        if (deleted > 0 || secs >= 2.0) {
            System.out.println(rule.table + "." + rule.column + " -> " + deleted + " row(s) deleted ("
                    + String.format(Locale.ROOT, "%.1f", secs) + "s)");
        }
        return deleted;
    }

    /** All record locators go in ONE statement up to this many (one table scan); more are split into several. */
    private static final int LOCATOR_BATCH = 5000;

    /**
     * Record-locator delete. The column is wrapped in TRIM(), so no index can be used and EVERY statement is a full
     * table scan. The old code ran one DELETE per locator (2,500+ scans = hours); this runs one DELETE for all of them
     * (PostgreSQL 14 hashes the array, so the cost is one scan of the table).
     */
    private static long deleteByLocatorList(Connection conn, String table, String column, List<String> locators) throws SQLException {
        if (locators == null || locators.isEmpty()) {
            return 0;
        }
        System.out.println("  " + table + "." + column + ": deleting " + locators.size()
                + " record locator(s) with ONE scan of the table" + estimatedRows(conn, table) + " ...");
        long deleted = 0;
        String sql = "DELETE FROM " + table + " WHERE TRIM(" + column + ") = ANY(?)";
        for (List<String> chunk : chunkList(locators, LOCATOR_BATCH)) {
            long t0 = System.nanoTime();
            try (PreparedStatement ps = conn.prepareStatement(sql)) {
                ps.setArray(1, conn.createArrayOf("text", chunk.toArray()));
                long n = ps.executeUpdate();
                deleted += n;
                System.out.println("  " + table + ": batch of " + chunk.size() + " locator(s) -> " + n + " row(s) in "
                        + String.format(Locale.ROOT, "%.1f", (System.nanoTime() - t0) / 1e9) + "s");
            }
        }
        return deleted;
    }

    /** " (about N rows)" from the planner statistics - only to explain how long a scan takes. Never fails. */
    private static String estimatedRows(Connection conn, String table) {
        try (PreparedStatement ps = conn.prepareStatement("SELECT reltuples::bigint FROM pg_class WHERE relname = lower(?)")) {
            ps.setString(1, table);
            try (ResultSet rs = ps.executeQuery()) {
                if (rs.next() && rs.getLong(1) > 0) {
                    return " (about " + String.format(Locale.ROOT, "%,d", rs.getLong(1)) + " rows)";
                }
            }
        } catch (SQLException ignored) { }
        return "";
    }

    private static long deleteByLongList(Connection conn, String table, String column, List<Long> values) throws SQLException {
        if (values.isEmpty()) {
            return 0;
        }
        long deleted = 0;
        for (List<Long> chunk : chunkList(values, CHUNK_SIZE)) {
            String placeholders = String.join(",", Collections.nCopies(chunk.size(), "?"));
            String sql = "DELETE FROM " + table + " WHERE " + column + " IN (" + placeholders + ")";
            try (PreparedStatement ps = conn.prepareStatement(sql)) {
                for (int i = 0; i < chunk.size(); i++) {
                    ps.setLong(i + 1, chunk.get(i));
                }
                deleted += ps.executeUpdate();
            }
        }
        return deleted;
    }

    private static <T> List<List<T>> chunkList(List<T> list, int chunkSize) {
        List<List<T>> chunks = new ArrayList<>();
        for (int i = 0; i < list.size(); i += chunkSize) {
            chunks.add(list.subList(i, Math.min(i + chunkSize, list.size())));
        }
        return chunks;
    }

    private static String sample(List<Long> values) {
        int n = Math.min(5, values.size());
        StringBuilder sb = new StringBuilder();
        for (int i = 0; i < n; i++) {
            if (i > 0) sb.append(", ");
            sb.append(values.get(i));
        }
        if (values.size() > n) {
            sb.append(", ...");
        }
        return sb.toString();
    }
}