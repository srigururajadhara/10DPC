package Parser_changes;

import java.sql.*;
import java.util.*;
import org.apache.poi.ss.usermodel.*;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import java.io.FileOutputStream;

/**
 * TicketDataExtractor
 * ---------------------------------------------------------------------
 * Workflow implemented:
 *
 *  1. Query tbl_inbound_raw_stg for the given record_sequence list,
 *     with any status (no status filter).
 *  2. Parse the JSON_OBJECT column of each qualifying row and pull out
 *     "ticketDocument" and "recordLocator", alongside the row's own
 *     record_sequence.
 *  3. For each such record, look up ALL matching rows in tkmstp
 *     (trim(tktkt) = ticketDocument) and pull tktrnr from each — a single
 *     ticket number can map to more than one transaction number.
 *  4. If at least one match is found in tkmstp, confirm the ticketDocument
 *     also exists in inmstp (incomp = '7' AND trim(intkt) = ticketDocument).
 *     This check is done once per ticketDocument, not per tktrnr.
 *  5. Only records that pass BOTH checks are written to the output — ONE
 *     ROW PER tktrnr MATCH. So if a single (record_sequence, ticketDocument)
 *     pair matches 3 different tktrnr values in tkmstp, the output sheet
 *     will contain 3 rows for that record_sequence/ticket number, one per
 *     tktrnr, all other columns repeated identically.
 *  6. Write record_sequence, recordLocator, ticket number, tktrnr to an Excel file.
 *
 * NOTE / ASSUMPTIONS (please adjust to match your real schema):
 *  - Column name holding the JSON payload is assumed to be "JSON_OBJECT".
 *  - DB connection details (URL/driver/user/password) are placeholders —
 *    fill in DB_URL, DB_USER, DB_PASSWORD, and the JDBC driver class for
 *    your actual database (Oracle/SQL Server/etc.).
 *  - No org.json / Jackson dependency is used — JSON fields are pulled
 *    out with a small hand-written extractor (extractJsonStringValue)
 *    so nothing new needs to be installed.
 *
 * Required libraries (add to your classpath / pom.xml):
 *  - org.apache.poi:poi-ooxml      (Excel writing)
 *  - Your DB's JDBC driver jar
 * ---------------------------------------------------------------------
 */
public class Read_Excel {

    // ---- Configure these for your environment -----------------------
    private static final String DB_URL      = "jdbc:postgresql://pgsql14-amos-qa-01-use1.cluster-cy9gxelbnudo.us-east-1.rds.amazonaws.com:8715/amos_gbt";
    private static final String DB_USER     = "amos_gbt_rw_user";
    private static final String DB_PASSWORD = "Gbt@rw123";
    private static final String JDBC_DRIVER = "org.postgresql.Driver";

    private static final String JSON_COLUMN = "JSON_OBJECT"; // adjust if actual column name differs

    private static final List<Long> RECORD_SEQUENCES = Arrays.asList(
            19117853L,
            13579973L,
            10983423L,
            17681306L,
            18848846L,
            17068268L,
            18418953L,
            13657686L,
            11152984L,
            274394266L,
            19117853L,
            18721724L,
            16571348L,
            267450658L
    );

    private static final String OUTPUT_XLSX = "C:\\Users\\rsachd6\\OneDrive - Global Business Travel\\Desktop\\ticket_extract_output.xlsx";

    /** Simple holder for one candidate record pulled from tbl_inbound_raw_stg. */
    private static class RawRecord {
        final long recordSequence;
        final String recordLocator;
        final String ticketDocument;

        RawRecord(long recordSequence, String recordLocator, String ticketDocument) {
            this.recordSequence = recordSequence;
            this.recordLocator = recordLocator;
            this.ticketDocument = ticketDocument;
        }
    }

    public static void main(String[] args) {
        try {
            Class.forName(JDBC_DRIVER);
        } catch (ClassNotFoundException e) {
            System.err.println("JDBC driver not found on classpath: " + JDBC_DRIVER);
            return;
        }

        List<Object[]> outputRows = new ArrayList<>(); // each entry: {record_sequence, recordLocator, ticketDocument, tktrnr}

        try (Connection conn = DriverManager.getConnection(DB_URL, DB_USER, DB_PASSWORD)) {

            // Step 1 + 2: pull qualifying rows and extract recordLocator/ticketDocument
            List<RawRecord> rawRecords = fetchRawRecords(conn);
            System.out.println("Candidate records found: " + rawRecords.size());

            for (RawRecord rec : rawRecords) {
                if (rec.ticketDocument == null || rec.ticketDocument.trim().isEmpty()) {
                    continue;
                }

                // Step 3: find ALL tktrnr matches in tkmstp for this ticketDocument
                // (a single ticket number can map to multiple transaction numbers)
                List<String> tktrnrValues = fetchAllTktrnrFromTkmstp(conn, rec.ticketDocument);
                if (tktrnrValues.isEmpty()) {
                    continue;
                }

                // Step 4: must exist in inmstp with incomp = '7'
                // (checked once per ticketDocument - not tktrnr-specific)
                if (!existsInInmstp(conn, rec.ticketDocument)) {
                    continue;
                }

                // Step 5: passed both checks -> one output row PER tktrnr match
                for (String tktrnr : tktrnrValues) {
                    outputRows.add(new Object[]{rec.recordSequence, rec.recordLocator, rec.ticketDocument, tktrnr});
                }
            }

        } catch (SQLException e) {
            System.err.println("Database error: " + e.getMessage());
            e.printStackTrace();
            return;
        }

        // Step 6: write results to Excel
        writeToExcel(outputRows, OUTPUT_XLSX);
        System.out.println("Done. Wrote " + outputRows.size() + " row(s) to " + OUTPUT_XLSX);
    }

    /**
     * Step 1 & 2: Query tbl_inbound_raw_stg for the target record_sequence values,
     * regardless of status, and extract "recordLocator" and
     * "ticketDocument" from the JSON_OBJECT column of each qualifying row.
     */
    private static List<RawRecord> fetchRawRecords(Connection conn) throws SQLException {
        List<RawRecord> results = new ArrayList<>();

        String placeholders = String.join(",", Collections.nCopies(RECORD_SEQUENCES.size(), "?"));
        String sql = "SELECT status, record_sequence, " + JSON_COLUMN +
                " FROM tbl_inbound_raw_stg " +
                " WHERE record_sequence IN (" + placeholders + ")";

        try (PreparedStatement ps = conn.prepareStatement(sql)) {
            int idx = 1;
            for (Long seq : RECORD_SEQUENCES) {
                ps.setLong(idx++, seq);
            }

            try (ResultSet rs = ps.executeQuery()) {
                while (rs.next()) {
                    long recordSequence = rs.getLong("record_sequence");
                    String jsonText = rs.getString(JSON_COLUMN);
                    if (jsonText == null || jsonText.trim().isEmpty()) {
                        continue;
                    }
                    try {
                        String recordLocator = extractJsonStringValue(jsonText, "recordLocator");
                        String ticketDocument = extractJsonStringValue(jsonText, "ticketDocument");
                        results.add(new RawRecord(recordSequence, recordLocator, ticketDocument));
                    } catch (Exception jsonEx) {
                        System.err.println("Failed to parse JSON for record_sequence="
                                + recordSequence + ": " + jsonEx.getMessage());
                    }
                }
            }
        }

        return results;
    }

    /**
     * Minimal, dependency-free JSON field extractor.
     * Pulls the value of a single top-level key ("key": "value" or "key": 123)
     * out of a JSON object string without needing any external JSON library.
     *
     * NOTE: this is intentionally simple — it assumes a flat/shallow JSON
     * object and that the key does not repeat nested under a different
     * object with the same name. If your JSON_OBJECT payloads are more
     * complex (nested objects/arrays containing a same-named key), let me
     * know and I can swap this for a small proper recursive-descent parser
     * instead — still with no external dependency.
     */
    static String extractJsonStringValue(String json, String key) {
        if (json == null) {
            return null;
        }

        String searchKey = "\"" + key + "\"";
        int keyIdx = json.indexOf(searchKey);
        if (keyIdx == -1) {
            return null;
        }

        int colonIdx = json.indexOf(':', keyIdx + searchKey.length());
        if (colonIdx == -1) {
            return null;
        }

        int i = colonIdx + 1;
        int len = json.length();

        // skip whitespace
        while (i < len && Character.isWhitespace(json.charAt(i))) {
            i++;
        }
        if (i >= len) {
            return null;
        }

        StringBuilder value = new StringBuilder();

        if (json.charAt(i) == '"') {
            // quoted string value - read until the closing unescaped quote
            i++; // move past opening quote
            while (i < len) {
                char c = json.charAt(i);
                if (c == '\\' && i + 1 < len) {
                    // handle simple escape sequences
                    char next = json.charAt(i + 1);
                    switch (next) {
                        case '"':  value.append('"');  break;
                        case '\\': value.append('\\'); break;
                        case '/':  value.append('/');  break;
                        case 'n':  value.append('\n'); break;
                        case 't':  value.append('\t'); break;
                        case 'r':  value.append('\r'); break;
                        default:   value.append(next);
                    }
                    i += 2;
                } else if (c == '"') {
                    break; // end of string value
                } else {
                    value.append(c);
                    i++;
                }
            }
        } else {
            // unquoted value (number, true/false/null) - read until , or } or whitespace
            while (i < len) {
                char c = json.charAt(i);
                if (c == ',' || c == '}' || Character.isWhitespace(c)) {
                    break;
                }
                value.append(c);
                i++;
            }
        }

        String result = value.toString().trim();
        return result.isEmpty() ? null : result;
    }

    /**
     * Step 3: SELECT tktrnr FROM tkmstp WHERE TRIM(tktkt) = ?
     * Returns ALL matching tktrnr values for this ticketDocument (a single
     * ticket number can legitimately map to multiple transaction numbers
     * in tkmstp), or an empty list if there's no match at all.
     */
    static List<String> fetchAllTktrnrFromTkmstp(Connection conn, String ticketDocument) throws SQLException {
        List<String> tktrnrValues = new ArrayList<>();
        String sql = "SELECT tktrnr FROM tkmstp WHERE TRIM(tktkt) = ?";
        try (PreparedStatement ps = conn.prepareStatement(sql)) {
            ps.setString(1, ticketDocument);
            try (ResultSet rs = ps.executeQuery()) {
                while (rs.next()) {
                    tktrnrValues.add(rs.getString("tktrnr"));
                }
            }
        }
        return tktrnrValues;
    }

    /**
     * Step 4: SELECT * FROM inmstp WHERE incomp = '7' AND TRIM(intkt) = ?
     * Returns true if at least one row is present.
     */
    static boolean existsInInmstp(Connection conn, String ticketDocument) throws SQLException {
        String sql = "SELECT 1 FROM inmstp WHERE incomp = '7' AND TRIM(intkt) = ?";
        try (PreparedStatement ps = conn.prepareStatement(sql)) {
            ps.setString(1, ticketDocument);
            try (ResultSet rs = ps.executeQuery()) {
                return rs.next();
            }
        }
    }

    /**
     * Step 6: write record_sequence, recordLocator, ticket number, tktrnr to an Excel (.xlsx) file.
     */
    private static void writeToExcel(List<Object[]> rows, String filePath) {
        try (Workbook workbook = new XSSFWorkbook()) {
            Sheet sheet = workbook.createSheet("TicketData");

            Row header = sheet.createRow(0);
            header.createCell(0).setCellValue("record_sequence");
            header.createCell(1).setCellValue("recordLocator");
            header.createCell(2).setCellValue("ticket number");
            header.createCell(3).setCellValue("tktrnr");

            int rowIdx = 1;
            for (Object[] data : rows) {
                Row row = sheet.createRow(rowIdx++);
                row.createCell(0).setCellValue(((Long) data[0]).doubleValue());
                row.createCell(1).setCellValue(data[1] != null ? (String) data[1] : "");
                row.createCell(2).setCellValue(data[2] != null ? (String) data[2] : "");
                row.createCell(3).setCellValue(data[3] != null ? (String) data[3] : "");
            }

            for (int i = 0; i < 4; i++) {
                sheet.autoSizeColumn(i);
            }

            try (FileOutputStream fos = new FileOutputStream(filePath)) {
                workbook.write(fos);
            }
        } catch (Exception e) {
            System.err.println("Failed to write Excel file: " + e.getMessage());
            e.printStackTrace();
        }
    }
}