package Parser_changes;
import java.io.*;
import java.nio.charset.StandardCharsets;
import java.nio.file.*;
import java.sql.*;
import java.util.*;
import java.util.regex.*;

/**
 * TrnrPsgnInvUpdater
 * ------------------
 * Reads a config file full of lines like:
 *
 *   INMSTP_DBCOMPARE_BSCS=SELECT DISTINCT STMBSCS AS "STMBSCS", ... FROM INMSTP INNER JOIN AESTMSTP ON INTRNR=STMTRNR WHERE ...
 *   INMSTP_KEY_BSCS=STMBSCS,INCUST,INTKT,INAMTI,INARCF
 *   INMSTP_IGNORE_BSCS=INTRNR,INPSGN,ININV
 *
 * For every "<PREFIX>_DBCOMPARE_BSCS" line it:
 *   1. Finds the join column used against AESTMSTP (e.g. INTRNR=STMTRNR) to derive the
 *      table's column prefix (e.g. "IN").
 *   2. Looks up the real table's columns via JDBC DatabaseMetaData.
 *   3. Checks whether <PREFIX>TRNR, <PREFIX>PSGN, <PREFIX>INV actually exist as columns
 *      in that table.
 *   4. For any that exist and are not already selected, appends them to the SELECT list
 *      (as "COL AS \"COL\"") and to the matching *_IGNORE_BSCS= line.
 *
 * Everything else in the file (comments, section banners, blank lines, KEY_BSCS lines)
 * is left completely untouched.
 *
 * USAGE (no arguments needed — paths and DB details are hardcoded below):
 *   javac TrnrPsgnInvUpdater.java
 *   java -cp .:postgresql-42.7.3.jar TrnrPsgnInvUpdater
 *
 * Notes:
 *   - The PostgreSQL JDBC driver jar (postgresql-42.x.x.jar) must be on the classpath.
 *   - SCHEMA defaults to "public" (Postgres default) — change DB_SCHEMA below if your
 *     tables live under a different schema.
 *   - The tool is defensive: any table it can't confidently parse (no clean *TRNR join
 *     column found) is reported in the log as SKIPPED so you can handle it by hand.
 *   - Column-name matching is case-insensitive, which covers Postgres's default behavior
 *     of folding unquoted identifiers to lowercase.
 *
 * SECURITY NOTE: DB_PASSWORD below is a live credential. Don't commit this file to
 * version control as-is — swap it for an environment variable (e.g. System.getenv("DB_PASSWORD"))
 * before checking in, or keep this file out of git entirely.
 */
public class TrnrPsgnInvUpdater {

    // ---- Hardcoded file paths ----
    private static final String INPUT_FILE  = "C:\\Users\\rsachd6\\OneDrive - Global Business Travel\\Desktop\\Input.txt";
    private static final String OUTPUT_FILE = "C:\\Users\\rsachd6\\OneDrive - Global Business Travel\\Desktop\\Output.txt";

    // ---- Hardcoded DB connection defaults ----
    private static final String DB_URL      = "jdbc:postgresql://pgsql14-amos-qa-01-use1.cluster-cy9gxelbnudo.us-east-1.rds.amazonaws.com:8715/amos_gbt";
    private static final String DB_USER     = "amos_gbt_rw_user";
    private static final String DB_PASSWORD = "Gbt@rw123";
    private static final String JDBC_DRIVER = "org.postgresql.Driver";
    private static final String DB_SCHEMA   = "public";

    private static final Pattern PROP_LINE = Pattern.compile(
            "^([A-Za-z0-9]+)_(DBCOMPARE_BSCS|KEY_BSCS|IGNORE_BSCS)\\s*=\\s*(.*)$");

    // Captures the two sides of the join condition against AESTMSTP, e.g.
    //   ON INTRNR=STMTRNR   or   ON STMTRNR=DITRNR   or  ON GFTRNR = STMTRNR
    private static final Pattern JOIN_COND = Pattern.compile(
            "ON\\s+([A-Za-z0-9_]+)\\s*=\\s*([A-Za-z0-9_]+)", Pattern.CASE_INSENSITIVE);

    private static final Pattern FROM_TABLE = Pattern.compile(
            "FROM\\s+([A-Za-z0-9_]+)", Pattern.CASE_INSENSITIVE);

    public static void main(String[] args) throws Exception {
        String inputFile = INPUT_FILE;
        String outputFile = OUTPUT_FILE;
        String jdbcUrl = DB_URL;
        String dbUser  = DB_USER;
        String dbPass  = DB_PASSWORD;
        String schema  = DB_SCHEMA;

        Class.forName(JDBC_DRIVER);

        List<String> lines = Files.readAllLines(Paths.get(inputFile), StandardCharsets.UTF_8);

        // Index: table name -> line index of its DBCOMPARE_BSCS and IGNORE_BSCS lines
        Map<String, Integer> dbCompareLineIdx = new LinkedHashMap<>();
        Map<String, Integer> ignoreLineIdx = new LinkedHashMap<>();

        for (int i = 0; i < lines.size(); i++) {
            Matcher m = PROP_LINE.matcher(lines.get(i));
            if (!m.matches()) continue;
            String table = m.group(1);
            String kind = m.group(2);
            if (kind.equals("DBCOMPARE_BSCS")) dbCompareLineIdx.put(table, i);
            else if (kind.equals("IGNORE_BSCS")) ignoreLineIdx.put(table, i);
        }

        try (Connection conn = DriverManager.getConnection(jdbcUrl, dbUser, dbPass)) {
            StringBuilder report = new StringBuilder();
            report.append("=== TrnrPsgnInvUpdater run report ===\n");

            for (Map.Entry<String, Integer> entry : dbCompareLineIdx.entrySet()) {
                String table = entry.getKey();
                int lineIdx = entry.getValue();
                String line = lines.get(lineIdx);

                Matcher pm = PROP_LINE.matcher(line);
                if (!pm.matches()) continue; // shouldn't happen
                String sql = pm.group(3);

                String prefix = derivePrefix(sql);
                if (prefix == null) {
                    report.append(String.format("[SKIP] %-15s no clean *TRNR join column found — check manually%n", table));
                    continue;
                }

                String actualTable = extractFromTable(sql, table);

                Set<String> dbColumns;
                try {
                    dbColumns = getTableColumns(conn, schema, actualTable);
                } catch (SQLException e) {
                    report.append(String.format("[ERROR] %-15s failed to read metadata: %s%n", table, e.getMessage()));
                    continue;
                }

                if (dbColumns.isEmpty()) {
                    report.append(String.format("[SKIP] %-15s table not found in DB (checked as '%s')%n", table, actualTable));
                    continue;
                }

                // Read the current ignore list up front so we can decide independently
                // whether each found column needs to be added to SELECT, to IGNORE, both, or neither.
                Set<String> currentIgnoreSet = new LinkedHashSet<>();
                Integer ignoreIdx = ignoreLineIdx.get(table);
                if (ignoreIdx != null) {
                    Matcher im0 = PROP_LINE.matcher(lines.get(ignoreIdx));
                    if (im0.matches()) {
                        for (String part : im0.group(3).trim().split(",")) {
                            String t = part.trim();
                            if (!t.isEmpty()) currentIgnoreSet.add(t.toUpperCase());
                        }
                    }
                }

                // Check each of the three candidates INDEPENDENTLY. It is completely normal
                // for a table to have only one or two of {TRNR, PSGN, INV} — e.g. some tables
                // only carry PSGN, some only TRNR+INV. We never require all three to be
                // present, and never treat a partial (or zero) match as an error.
                //
                // SELECT and IGNORE are tracked as two SEPARATE lists: a column that's already
                // selected still needs to be added to IGNORE if it isn't there yet, and vice versa.
                String[] candidateCols = { prefix + "TRNR", prefix + "PSGN", prefix + "INV" };
                List<String> found = new ArrayList<>();          // exists in DB at all
                List<String> toAddSelect = new ArrayList<>();    // exists in DB, not yet in SELECT
                List<String> toAddIgnore = new ArrayList<>();    // exists in DB, not yet in IGNORE
                for (String col : candidateCols) {
                    if (dbColumns.contains(col.toUpperCase())) {
                        found.add(col);
                        if (!alreadySelected(sql, col)) {
                            toAddSelect.add(col);
                        }
                        if (!currentIgnoreSet.contains(col.toUpperCase())) {
                            toAddIgnore.add(col);
                        }
                    }
                }

                if (toAddSelect.isEmpty() && toAddIgnore.isEmpty()) {
                    if (found.isEmpty()) {
                        report.append(String.format("[OK]   %-15s none of TRNR/PSGN/INV exist on this table (prefix=%s) — nothing to add%n", table, prefix));
                    } else {
                        report.append(String.format("[OK]   %-15s %s already selected and already ignored — nothing to add%n", table, String.join(",", found)));
                    }
                    continue;
                }

                // 1. Update the DBCOMPARE_BSCS line (only if there's something new to select)
                if (!toAddSelect.isEmpty()) {
                    String newSql = insertColumnsBeforeFrom(sql, toAddSelect);
                    lines.set(lineIdx, table + "_DBCOMPARE_BSCS=" + newSql);
                }

                // 2. Update the matching IGNORE_BSCS line (only if there's something new to ignore)
                if (!toAddIgnore.isEmpty()) {
                    if (ignoreIdx != null) {
                        String ignoreLine = lines.get(ignoreIdx);
                        Matcher im = PROP_LINE.matcher(ignoreLine);
                        if (im.matches()) {
                            String currentIgnore = im.group(3).trim();
                            String merged = mergeIgnoreList(currentIgnore, toAddIgnore);
                            lines.set(ignoreIdx, table + "_IGNORE_BSCS=" + merged);
                        }
                    } else {
                        report.append(String.format("[WARN] %-15s no matching IGNORE_BSCS line found to update%n", table));
                    }
                }

                report.append(String.format("[UPDATED] %-15s found %d/3 (%s) — added to SELECT: %s | added to IGNORE: %s%n",
                        table, found.size(), String.join(",", found),
                        toAddSelect.isEmpty() ? "(none, already present)" : String.join(",", toAddSelect),
                        toAddIgnore.isEmpty() ? "(none, already present)" : String.join(",", toAddIgnore)));
            }

            Files.write(Paths.get(outputFile), lines, StandardCharsets.UTF_8);

            System.out.println(report);
            System.out.println("Updated file written to: " + outputFile);
        }
    }

    /**
     * Derives the column prefix (e.g. "IN" for INTRNR) from the join condition against
     * AESTMSTP's STMTRNR column. Handles both orderings: "ON XXTRNR=STMTRNR" and
     * "ON STMTRNR=XXTRNR".
     */
    private static String derivePrefix(String sql) {
        Matcher jm = JOIN_COND.matcher(sql);
        while (jm.find()) {
            String left = jm.group(1);
            String right = jm.group(2);
            String other = null;
            if (left.equalsIgnoreCase("STMTRNR") && !right.equalsIgnoreCase("STMTRNR")) other = right;
            else if (right.equalsIgnoreCase("STMTRNR") && !left.equalsIgnoreCase("STMTRNR")) other = left;
            if (other == null) continue;

            String upper = other.toUpperCase();
            if (upper.endsWith("TRNR")) {
                return upper.substring(0, upper.length() - "TRNR".length());
            }
            // Fallback for typo'd columns like "TUETRN" (missing trailing R)
            if (upper.endsWith("TRN")) {
                return upper.substring(0, upper.length() - "TRN".length());
            }
        }
        return null;
    }

    /** Pulls the table name right after FROM; falls back to the property name if parsing fails. */
    private static String extractFromTable(String sql, String fallback) {
        Matcher fm = FROM_TABLE.matcher(sql);
        if (fm.find()) return fm.group(1);
        return fallback;
    }

    /** Checks whether a column is already present in the SELECT list (as an alias or raw ref). */
    private static boolean alreadySelected(String sql, String col) {
        String upperSql = sql.toUpperCase();
        String upperCol = col.toUpperCase();
        // matches e.g.  INTRNR AS "INTRNR"   or   INTRNR,   or  "INTRNR"
        return upperSql.matches("(?s).*\\b" + Pattern.quote(upperCol) + "\\b.*")
                && (upperSql.contains(upperCol + " AS") || upperSql.contains("\"" + upperCol + "\""));
    }

    /** Inserts ", COL AS \"COL\"" entries just before the first " FROM " keyword. */
    private static String insertColumnsBeforeFrom(String sql, List<String> cols) {
        StringBuilder addition = new StringBuilder();
        for (String c : cols) {
            addition.append(", ").append(c).append(" AS \"").append(c).append("\"");
        }
        // Find first standalone " FROM " (case-sensitive match on the exact keyword used in these files)
        int idx = sql.indexOf(" FROM ");
        if (idx < 0) {
            // fall back to case-insensitive search
            Matcher fm = Pattern.compile("\\sFROM\\s", Pattern.CASE_INSENSITIVE).matcher(sql);
            if (fm.find()) idx = fm.start();
        }
        if (idx < 0) {
            // couldn't find FROM — just append at the end (shouldn't happen with these files)
            return sql + addition;
        }
        return sql.substring(0, idx) + addition + sql.substring(idx);
    }

    /** Merges new column names into an existing comma-separated ignore list, avoiding duplicates. */
    private static String mergeIgnoreList(String currentIgnore, List<String> toAdd) {
        LinkedHashSet<String> combined = new LinkedHashSet<>();
        if (currentIgnore != null && !currentIgnore.isEmpty()) {
            for (String part : currentIgnore.split(",")) {
                String trimmed = part.trim();
                if (!trimmed.isEmpty()) combined.add(trimmed);
            }
        }
        combined.addAll(toAdd);
        return String.join(",", combined);
    }

    /** Fetches the set of column names (uppercased) that exist for a given table via JDBC metadata. */
    private static Set<String> getTableColumns(Connection conn, String schema, String table) throws SQLException {
        Set<String> cols = new HashSet<>();
        DatabaseMetaData meta = conn.getMetaData();

        // Try a few case variants since some DBs are case-sensitive about metadata lookups
        String[] tableVariants = { table, table.toUpperCase(), table.toLowerCase() };
        for (String t : tableVariants) {
            try (ResultSet rs = meta.getColumns(null, schema, t, null)) {
                while (rs.next()) {
                    cols.add(rs.getString("COLUMN_NAME").toUpperCase());
                }
            }
            if (!cols.isEmpty()) break;
        }
        return cols;
    }
}