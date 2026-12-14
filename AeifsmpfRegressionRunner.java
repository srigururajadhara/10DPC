package Parser_changes;

import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.CellType;
import org.apache.poi.ss.usermodel.DataFormatter;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.ss.usermodel.WorkbookFactory;
import org.apache.poi.xssf.streaming.SXSSFWorkbook;

import java.io.InputStream;
import java.io.OutputStream;
import java.net.URI;
import java.net.URLEncoder;
import java.net.http.HttpClient;
import java.net.http.HttpRequest;
import java.net.http.HttpResponse;
import java.nio.charset.StandardCharsets;
import java.nio.file.Files;
import java.nio.file.Path;
import java.nio.file.Paths;
import java.sql.*;
import java.util.*;
import java.util.concurrent.*;

/**
 * AeifsmpfRegressionRunner
 * ---------------------------------------------------------------------
 * End-to-end QA vs UAT(PROD) AEIFSMPF comparison.
 * For the record_sequence list below, QA and UAT run in parallel (one thread each).
 *
 * EXECUTION SEQUENCE (per environment, strictly in this order):
 *
 *   STEP 1/6  Clean up IFMSTP
 *               UPDATE ifmstp SET ifbscc = ifbsco ...  then keep ONE row per (ifbscs, ifbscq)
 *   STEP 2/6  Clean up TBL_INBOUND_RAW_STG
 *               delete all existing rows of the record sequences, insert exactly ONE fresh row each
 *               (new unique_id, status NM) and verify 1 row per record_sequence
 *   STEP 3/6  Delete from ALL DB tables
 *               DELETE FROM AEIFSMPF, then every RecordDeleter rule (TRNR / BSCS / record locator tables)
 *               -> steps 1-3 run in ONE transaction and are COMMITTED together
 *                  (DRY_RUN = true rolls them back and stops)
 *   STEP 4/6  Push to RabbitMQ
 *               one message (body = the record_sequence) per record_sequence, via the management HTTP API
 *               QA -> vhost Amos-GBT-QA / SABPARSERQ,   UAT -> vhost Amos-GBT-UAT / TRANSAA2
 *   STEP 5/6  Capture AEIFSMPF
 *               wait (no time limit) until every record_sequence is completely written, then export
 *               QA -> AEIFSMPF_QA.xlsx,  UAT -> AEIFSMPF_Prod.xlsx   (prints "SMPF captured")
 *   STEP 6/6  Run the comparison tool (Read_Excel_Test via TestNG) -> compare report
 *               runs ONCE, after BOTH environments finished step 5
 *
 *   (QA: PROCESS_QA = false -> QA is not touched at all and AEIFSMPF_QA.xlsx stays as it is.)
 *   (PRE-CHECK, UAT, before everything: AEIFSMPF_Prod.xlsx is read. Every requested record_sequence that is ALREADY
 *    in that file with at least one segment (EMESSAGE rows count too) is considered captured: it is NOT cleaned up, NOT
 *    re-pushed and NOT waited for. Only the MISSING ones go through steps 1-5, and their rows are ADDED to the file;
 *    every row already in the file is kept.)
 *   (STEP 6 compares ONLY the record sequences listed in RECORD_SEQUENCES.)
 *
 *   (PREP, before step 1, read-only: the TRNR / record-locator keys needed by step 3 are read from
 *    tbl_inbound_raw_stg FIRST, because step 2 replaces those rows.)
 *
 * Run from the project working directory (Read_Excel_Test uses relative TestData\... paths).
 * Passwords: edit the four constants in the PASSWORDS block below (this is the only file that needs them).
 * ---------------------------------------------------------------------
 */
public class AeifsmpfRegressionRunner {

    // ---------------- INPUT ----------------
    private static final List<Long> RECORD_SEQUENCES = Arrays.asList(
            4518574L,
            15033525L,
            15316946L,
            15780829L,
            15832924L,
            15838829L,
            15843081L,
            15854447L,
            15899672L,
            19117853L,
            13579973L,
            13657686L,
            17068268L,
            18418953L,
            274394266L,
            10983423L,
            16571348L,
            18848846L,
            18721724L,
            11152984L
            // , add more
    );

    /**
     * false = QA is NOT touched at all: no cleanup, no deletes, no RabbitMQ push, AEIFSMPF_QA.xlsx stays exactly as it is.
     * (Only UAT is processed; the comparison then uses the existing QA file.)
     */
    private static final boolean PROCESS_QA = false;

    /** true = run steps 1-3, then ROLL BACK. Nothing is published/exported/compared. */
    private static final boolean DRY_RUN = false;

    // ---------------- timing (STEP 5) ----------------
    private static final int INITIAL_WAIT_MIN_SEC = 60;
    private static final int INITIAL_WAIT_MAX_SEC = 180;   // first pause before polling starts
    private static final int POLL_INTERVAL_SEC    = 10;
    /**
     * Completeness rules (segments are written one by one, and UAT handles records one after another):
     *  - every record_sequence needs rows (and the CONTROL segment) and its AEIFSMPF row count must be
     *    unchanged for OTHER_STABLE_FOR_SEC;
     *  - the LAST record_sequence in RECORD_SEQUENCES must be unchanged for LAST_STABLE_FOR_SEC
     *    (5-10 minutes) so that no further segments can still be arriving.
     * There is NO overall time limit: the runner waits for as long as it takes (stop it manually if needed).
     */
    private static final int OTHER_STABLE_FOR_SEC = 60;
    private static final int LAST_STABLE_FOR_SEC  = 300;   // 5 min; use 600 for 10 min
    /**
     * If tbl_inbound_raw_stg.status of a record_sequence reaches one of these, the service is finished with it:
     * the record is treated as complete IMMEDIATELY (no stability wait, no CONTROL requirement) and whatever
     * AEIFSMPF holds for it is fetched and written to the export file.
     */
    private static final Set<String> DONE_STATUSES = new HashSet<>(Arrays.asList("SMIRERROR", "SMIRCREATED"));
    /** Also require the CONTROL segment (first segment written) to be present. */
    private static final boolean REQUIRE_CONTROL_SEGMENT = true;
    /** While waiting, print diagnostics for records that have not appeared at all, this often. */
    private static final int DIAGNOSE_EVERY_SEC = 300;

    /**
     * true = SKIP steps 1-4 (cleanup, deletes, publish); only STEP 5 (wait + export) and STEP 6 (compare).
     * Use after a run that was stopped while waiting, so the records already published are not wiped again.
     */
    private static final boolean RESUME_FROM_WAIT = false;

    // ---------------- export files (same names Read_Excel_Test reads) ----------------
    private static final Path QA_FILE   = Paths.get("TestData", "AEIFSMPF_Input", "AEIFSMPF_QA.xlsx");
    private static final Path PROD_FILE = Paths.get("TestData", "AEIFSMPF_Input", "AEIFSMPF_Prod.xlsx");
    private static final String SHEET   = "Sheet1";
    private static final String AEIFSMPF_BSCS_COL = "ifsmbscs";
    /** PRE-CHECK: a record already in the export file only counts as captured if it has a segment OTHER than this. */
    private static final String IGNORE_ITEM = null;   // null = every item counts, EMESSAGE included

    // ---------------- RabbitMQ payload ----------------
    /** Message body = just the record_sequence (placeholders: {record_sequence}, {unique_id}). */
    private static final String PAYLOAD_TEMPLATE = "{record_sequence}";

    private static final String RABBIT_HOST = "https://b-baa48ce3-8b45-457e-b4d1-46b851d6b1f9.mq.us-east-1.amazonaws.com";
    private static final String RABBIT_USER = "amosgbtuser";

    // ============ PASSWORDS - UPDATE THESE FOUR VALUES (only place they are needed) ============
    private static final String QA_DB_PASSWORD      = "Gbt@rw123";
    private static final String UAT_DB_PASSWORD     = "Rsa!234QasC*";
    private static final String QA_RABBIT_PASSWORD  = "amosgbtuser";
    private static final String UAT_RABBIT_PASSWORD = "amosgbtuser";
    // ===========================================================================================

    // ---------------- environments ----------------
    static class Env {
        final String name, jdbcUrl, dbUser, dbPwd;
        final String rabbitUrl, rabbitVhost, rabbitExchange, rabbitRoutingKey, rabbitUser, rabbitPwd;
        final Path exportFile;
        /** true = PRE-CHECK this environment's existing export file and skip records already captured in it. */
        final boolean reuseExistingExport;

        Env(String name, String jdbcUrl, String dbUser, String dbPwd,
            String rabbitUrl, String rabbitVhost, String rabbitExchange, String rabbitRoutingKey,
            String rabbitUser, String rabbitPwd, Path exportFile, boolean reuseExistingExport) {
            this.name = name; this.jdbcUrl = jdbcUrl; this.dbUser = dbUser; this.dbPwd = dbPwd;
            this.rabbitUrl = rabbitUrl; this.rabbitVhost = rabbitVhost; this.rabbitExchange = rabbitExchange;
            this.rabbitRoutingKey = rabbitRoutingKey; this.rabbitUser = rabbitUser; this.rabbitPwd = rabbitPwd;
            this.exportFile = exportFile;
            this.reuseExistingExport = reuseExistingExport;
        }
        String dbPassword()     { return checkSet(dbPwd, name + " DB password"); }
        String rabbitPassword() { return checkSet(rabbitPwd, name + " RabbitMQ password"); }
    }

    static final List<Env> ENVS = Arrays.asList(
            new Env("QA",
                    "jdbc:postgresql://pgsql14-amos-qa-01-use1.cluster-cy9gxelbnudo.us-east-1.rds.amazonaws.com:8715/amos_gbt",
                    "amos_gbt_rw_user", QA_DB_PASSWORD,
                    RABBIT_HOST, "Amos-GBT-QA", "amq.default", "SABPARSERQ",
                    RABBIT_USER, QA_RABBIT_PASSWORD, QA_FILE, false),
            new Env("UAT",
                    "jdbc:postgresql://pgsql14-amos-qa-02-use1-instance-1.cy9gxelbnudo.us-east-1.rds.amazonaws.com:8715/amos_gbt",
                    "rsachd1", UAT_DB_PASSWORD,
                    RABBIT_HOST, "Amos-GBT-UAT", "amq.default", "TRANSAA2",
                    RABBIT_USER, UAT_RABBIT_PASSWORD, PROD_FILE, true)
    );

    // =====================================================================
    //  MAIN: runs STEPS 1-5 for every environment in parallel, then STEP 6 once
    // =====================================================================
    public static void main(String[] args) throws Exception {
        Class.forName("org.postgresql.Driver");
        List<Long> seqs = new ArrayList<>(new LinkedHashSet<>(RECORD_SEQUENCES));
        System.out.println((DRY_RUN ? "[DRY RUN - steps 1-3 rolled back, nothing published/exported/compared] " : "[LIVE] ")
                + seqs.size() + " record sequence(s)");

        List<Env> active = new ArrayList<>();
        for (Env env : ENVS) if (PROCESS_QA || !"QA".equals(env.name)) active.add(env);
        System.out.println("Environments processed: " + active.stream().map(e -> e.name).toList()
                + (PROCESS_QA ? "" : "  (QA untouched, AEIFSMPF_QA.xlsx kept as is)"));

        ExecutorService pool = Executors.newFixedThreadPool(active.size());
        Map<Env, Future<?>> futures = new LinkedHashMap<>();
        for (Env env : active) futures.put(env, pool.submit(() -> { runEnv(env, seqs); return null; }));
        pool.shutdown();

        boolean failed = false;
        for (Map.Entry<Env, Future<?>> e : futures.entrySet()) {
            try { e.getValue().get(); }
            catch (ExecutionException ex) {
                failed = true;
                System.err.println("[" + e.getKey().name + "] FAILED: " + ex.getCause());
                ex.getCause().printStackTrace();
            }
        }
        if (failed) { System.err.println("Aborting: STEP 6 (comparison) NOT run."); System.exit(1); }
        if (DRY_RUN) { System.out.println("Dry run complete. Set DRY_RUN = false to execute for real."); return; }

        System.out.println("SMPF captured");
        step6_runComparison(seqs);
    }

    // =====================================================================
    //  ONE ENVIRONMENT: steps 1 -> 5, in order
    // =====================================================================
    private static void runEnv(Env env, List<Long> allSeqs) throws Exception {
        List<Long> seqs = allSeqs;                      // the record sequences this environment still has to process
        List<Object[]> preservedRows = Collections.emptyList();   // rows already in the export file that we keep

        // ---- PRE-CHECK (UAT): skip records already captured in AEIFSMPF_Prod.xlsx ----
        if (env.reuseExistingExport) {
            ExistingExport existing = readExistingExport(env, allSeqs);
            preservedRows = existing.preservedRows;
            seqs = new ArrayList<>(allSeqs);
            seqs.removeAll(existing.capturedSeqs);
            logStep(env, "PRE-CHECK - " + env.exportFile.getFileName() + " already holds " + existing.capturedSeqs.size()
                    + " of " + allSeqs.size() + " record sequence(s) with at least one segment"
                    + (IGNORE_ITEM == null ? " (EMESSAGE counts too)" : " other than " + IGNORE_ITEM));
            log(env, "skipping cleanup/push for (already captured): " + existing.capturedSeqs);
            log(env, "will process: " + seqs);
            if (seqs.isEmpty()) {
                logStep(env, "nothing to process - every record sequence is already captured, file left unchanged");
                return;
            }
        }

        Map<Long, String> uniqueIds = null;

        if (RESUME_FROM_WAIT) {
            logStep(env, "RESUME_FROM_WAIT = true -> skipping STEPS 1-4, going straight to STEP 5");
        } else {
            // ---- STEPS 1-3: one DB transaction, committed together ----
            try (Connection conn = DriverManager.getConnection(env.jdbcUrl, env.dbUser, env.dbPassword())) {
                conn.setAutoCommit(false);
                try {
                    Keys keys = prepKeys(env, conn, seqs);                   // PREP (read-only)
                    step1_cleanIfmstp(env, conn, seqs);                      // STEP 1
                    uniqueIds = step2_cleanStaging(env, conn, seqs);         // STEP 2
                    step3_deleteFromAllTables(env, conn, seqs, keys);        // STEP 3

                    if (DRY_RUN) { conn.rollback(); logStep(env, "DRY RUN -> steps 1-3 rolled back, stopping"); return; }
                    conn.commit();
                    logStep(env, "STEPS 1-3 committed");
                } catch (Exception ex) {
                    conn.rollback();
                    throw ex;
                }
            }
            step4_pushToRabbitMq(env, seqs, uniqueIds);                      // STEP 4
        }
        step5_captureAeifsmpf(env, seqs, preservedRows);                      // STEP 5
    }

    // ---------------- PREP: TRNR / locator keys (read-only, mirrors Read_Excel) ----------------
    private static class Keys {
        final Set<Long> trnrSet = new LinkedHashSet<>();
        final Set<String> locatorSet = new LinkedHashSet<>();
        List<Long> trnr; List<String> locators;
    }

    /** Must run BEFORE step 2, because step 2 replaces the tbl_inbound_raw_stg rows that hold the JSON. */
    private static Keys prepKeys(Env env, Connection conn, List<Long> seqs) throws SQLException {
        Keys keys = new Keys();
        String sql = "SELECT record_sequence, json_object FROM tbl_inbound_raw_stg " +
                "WHERE record_sequence = ANY(?)";   // any status
        try (PreparedStatement ps = conn.prepareStatement(sql)) {
            ps.setArray(1, conn.createArrayOf("bigint", seqs.toArray()));
            try (ResultSet rs = ps.executeQuery()) {
                while (rs.next()) {
                    String json = rs.getString("json_object");
                    if (json == null || json.trim().isEmpty()) continue;
                    String ticket  = Read_Excel.extractJsonStringValue(json, "ticketDocument");
                    String locator = Read_Excel.extractJsonStringValue(json, "recordLocator");
                    if (ticket == null || ticket.trim().isEmpty()) continue;

                    List<String> trnrs = Read_Excel.fetchAllTktrnrFromTkmstp(conn, ticket);
                    if (trnrs.isEmpty() || !Read_Excel.existsInInmstp(conn, ticket)) continue;

                    for (String t : trnrs) {
                        try { keys.trnrSet.add(Long.parseLong(t.trim())); }
                        catch (NumberFormatException ignore) { System.err.println("Skipping non-numeric tktrnr: " + t); }
                    }
                    if (locator != null && !locator.trim().isEmpty()) keys.locatorSet.add(locator.trim());
                }
            }
        }
        keys.trnr = new ArrayList<>(keys.trnrSet);
        keys.locators = new ArrayList<>(keys.locatorSet);
        log(env, "PREP (read-only): found " + keys.trnr.size() + " trnr, " + keys.locators.size()
                + " record locator(s) for the table deletes in step 3");
        return keys;
    }

    // =====================================================================
    //  STEP 1/6 - clean up IFMSTP
    // =====================================================================
    private static void step1_cleanIfmstp(Env env, Connection conn, List<Long> seqs) throws SQLException {
        logStep(env, "STEP 1/6 - cleaning up IFMSTP (ifbscc = ifbsco, one row per ifbscs+ifbscq)");
        int[] c = IfmstpCleanup.cleanIfmstp(conn, seqs);
        log(env, "ifmstp: updated=" + c[0] + ", duplicate rows deleted=" + c[1]);
    }

    // =====================================================================
    //  STEP 2/6 - clean up TBL_INBOUND_RAW_STG
    // =====================================================================
    private static Map<Long, String> step2_cleanStaging(Env env, Connection conn, List<Long> seqs) throws SQLException {
        logStep(env, "STEP 2/6 - cleaning up TBL_INBOUND_RAW_STG (delete old rows, insert exactly 1 new row per record_sequence)");
        int oldStg = IfmstpCleanup.deleteStaging(conn, seqs);
        Map<Long, String> uniqueIds = IfmstpCleanup.insertStaging(conn, seqs);
        IfmstpCleanup.verifyOneStagingRowEach(conn, seqs);   // throws -> rollback
        log(env, "tbl_inbound_raw_stg: removed " + oldStg + " old row(s), inserted " + uniqueIds.size()
                + ", verified 1 row per record_sequence");
        return uniqueIds;
    }

    // =====================================================================
    //  STEP 3/6 - delete from ALL DB tables
    // =====================================================================
    private static void step3_deleteFromAllTables(Env env, Connection conn, List<Long> seqs, Keys keys) throws SQLException {
        logStep(env, "STEP 3/6 - deleting from ALL DB tables (AEIFSMPF + every RecordDeleter rule)");

        try (PreparedStatement ps = conn.prepareStatement("DELETE FROM aeifsmpf WHERE ifsmbscs = ANY(?)")) {
            ps.setArray(1, conn.createArrayOf("bigint", seqs.toArray()));
            log(env, "aeifsmpf: deleted=" + ps.executeUpdate());
        }

        long total = 0;
        for (RecordDeleter.DeleteRule rule : RecordDeleter.RULES) {   // includes AEIFSMPF again - harmless
            total += RecordDeleter.executeRule(conn, rule, keys.trnr, seqs, keys.locators);
        }
        log(env, "RecordDeleter: total rows deleted=" + total);
    }

    // =====================================================================
    //  STEP 4/6 - push to RabbitMQ (management HTTP API)
    // =====================================================================
    private static void step4_pushToRabbitMq(Env env, List<Long> seqs, Map<Long, String> uniqueIds) throws Exception {
        logStep(env, "STEP 4/6 - pushing " + seqs.size() + " message(s) to RabbitMQ (vhost " + env.rabbitVhost
                + ", queue " + env.rabbitRoutingKey + ")");
        HttpClient http = HttpClient.newHttpClient();
        String auth = Base64.getEncoder().encodeToString(
                (env.rabbitUser + ":" + env.rabbitPassword()).getBytes(StandardCharsets.UTF_8));
        String url = env.rabbitUrl + "/api/exchanges/" + enc(env.rabbitVhost) + "/" + enc(env.rabbitExchange) + "/publish";

        for (Long seq : seqs) {
            String payload = PAYLOAD_TEMPLATE
                    .replace("{record_sequence}", String.valueOf(seq))
                    .replace("{unique_id}", uniqueIds.get(seq));
            String body = "{\"properties\":{},\"routing_key\":" + jsonString(env.rabbitRoutingKey)
                    + ",\"payload\":" + jsonString(payload) + ",\"payload_encoding\":\"string\"}";
            HttpRequest req = HttpRequest.newBuilder(URI.create(url))
                    .header("Authorization", "Basic " + auth)
                    .header("Content-Type", "application/json")
                    .POST(HttpRequest.BodyPublishers.ofString(body)).build();
            HttpResponse<String> resp = http.send(req, HttpResponse.BodyHandlers.ofString());
            // management API answers {"routed":true|false}; false = exchange/routing key matched no queue
            if (resp.statusCode() / 100 != 2 || !resp.body().contains("\"routed\":true")) {
                throw new IllegalStateException("RabbitMQ publish failed for " + seq + ": HTTP "
                        + resp.statusCode() + " " + resp.body());
            }
        }
        log(env, "published " + seqs.size() + " message(s)");
    }

    private static String enc(String s) { return URLEncoder.encode(s, StandardCharsets.UTF_8); }

    private static String jsonString(String s) {
        StringBuilder sb = new StringBuilder("\"");
        for (char c : s.toCharArray()) {
            switch (c) {
                case '"'  -> sb.append("\\\"");
                case '\\' -> sb.append("\\\\");
                case '\n' -> sb.append("\\n");
                case '\r' -> sb.append("\\r");
                case '\t' -> sb.append("\\t");
                default   -> sb.append(c);
            }
        }
        return sb.append('"').toString();
    }

    // =====================================================================
    //  STEP 5/6 - capture AEIFSMPF (wait until complete, then export)
    // =====================================================================
    private static void step5_captureAeifsmpf(Env env, List<Long> seqs, List<Object[]> preservedRows) throws Exception {
        logStep(env, "STEP 5/6 - capturing AEIFSMPF (waiting until every record_sequence is completely written)");
        long[] waitResult = waitForAeifsmpf(env, seqs);       // {total rows counted, records completed by status}
        long expectedRows = waitResult[0];
        int rows = exportAeifsmpf(env, seqs, preservedRows);
        log(env, "exported " + rows + " AEIFSMPF row(s) -> " + env.exportFile.toAbsolutePath());
        if (rows != expectedRows) {
            String msg = "Export has " + rows + " rows but " + expectedRows + " were counted when capture was declared complete";
            if (waitResult[1] > 0) log(env, "WARNING: " + msg + " (" + waitResult[1] + " record(s) were completed by status, rows may still have been arriving)");
            else throw new IllegalStateException(msg + " - rows were still arriving; re-run with RESUME_FROM_WAIT = true");
        }
        logStep(env, "STEP 5/6 done - AEIFSMPF captured");
    }

    /**
     * Returns only when, for every record_sequence, rows + CONTROL exist and the row count has been unchanged for
     * OTHER_STABLE_FOR_SEC - and for the LAST record_sequence for LAST_STABLE_FOR_SEC - or the record's staging
     * status is in DONE_STATUSES. No timeout. Returns {total row count, number of records completed by status}.
     */
    private static long[] waitForAeifsmpf(Env env, List<Long> seqs) throws Exception {
        int initial = Math.max(INITIAL_WAIT_MIN_SEC, Math.min(INITIAL_WAIT_MAX_SEC, INITIAL_WAIT_MIN_SEC + 2 * seqs.size()));
        log(env, "waiting " + initial + "s for the service to start writing AEIFSMPF ...");
        Thread.sleep(initial * 1000L);
        long startMs = System.currentTimeMillis() - initial * 1000L;
        long lastDiagnoseMs = System.currentTimeMillis();
        Long lastSeq = seqs.get(seqs.size() - 1);

        Map<Long, Long> lastCount = new HashMap<>();
        Map<Long, Long> lastChangeMs = new HashMap<>();
        Set<Long> announced = new HashSet<>();

        try (Connection conn = DriverManager.getConnection(env.jdbcUrl, env.dbUser, env.dbPassword())) {
            while (true) {
                // staging status per record_sequence: SMIRERROR / SMIRCREATED = service is done with it
                Map<Long, String> statuses = new HashMap<>();
                try (PreparedStatement ps = conn.prepareStatement(
                        "SELECT record_sequence, status FROM tbl_inbound_raw_stg WHERE record_sequence = ANY(?)")) {
                    ps.setArray(1, conn.createArrayOf("bigint", seqs.toArray()));
                    try (ResultSet rs = ps.executeQuery()) {
                        while (rs.next()) {
                            String st = rs.getString(2);
                            statuses.put(rs.getLong(1), st == null ? "" : st.trim().toUpperCase());
                        }
                    }
                }

                Map<Long, Long> counts = new HashMap<>();
                Set<Long> withControl = new HashSet<>();
                Set<Long> withEmessage = new HashSet<>();
                try (PreparedStatement ps = conn.prepareStatement(
                        "SELECT ifsmbscs, COUNT(*), BOOL_OR(TRIM(ifsmitem) = 'CONTROL'), BOOL_OR(TRIM(ifsmitem) = 'EMESSAGE') " +
                                "FROM aeifsmpf WHERE ifsmbscs = ANY(?) GROUP BY ifsmbscs")) {
                    ps.setArray(1, conn.createArrayOf("bigint", seqs.toArray()));
                    try (ResultSet rs = ps.executeQuery()) {
                        while (rs.next()) {
                            counts.put(rs.getLong(1), rs.getLong(2));
                            if (rs.getBoolean(3)) withControl.add(rs.getLong(1));
                            if (rs.getBoolean(4)) withEmessage.add(rs.getLong(1));
                        }
                    }
                }

                long now = System.currentTimeMillis();
                List<Long> missing = new ArrayList<>();
                List<String> notStable = new ArrayList<>();
                long total = 0;
                long doneByStatus = 0;
                for (Long seq : seqs) {
                    Long c = counts.get(seq);
                    String st = statuses.get(seq);
                    if (st != null && DONE_STATUSES.contains(st)) {
                        doneByStatus++;
                        total += (c == null ? 0 : c);
                        if (announced.add(seq)) {
                            log(env, seq + " status=" + st + " -> treated as complete, " + (c == null ? 0 : c)
                                    + " AEIFSMPF row(s) will be exported"
                                    + (c == null ? "  [WARNING: nothing in AEIFSMPF for this record]" : ""));
                        }
                        continue;
                    }
                    if (c == null) { missing.add(seq); continue; }
                    total += c;
                    if (!c.equals(lastCount.get(seq))) { lastCount.put(seq, c); lastChangeMs.put(seq, now); }
                    long stableSec = (now - lastChangeMs.get(seq)) / 1000;
                    int requiredSec = seq.equals(lastSeq) ? LAST_STABLE_FOR_SEC : OTHER_STABLE_FOR_SEC;
                    // a record made only of EMESSAGE segments (no CONTROL) is captured like any other record
                    boolean controlOk = !REQUIRE_CONTROL_SEGMENT || withControl.contains(seq) || withEmessage.contains(seq);
                    if (stableSec < requiredSec || !controlOk) {
                        notStable.add(seq + " (" + c + " rows, unchanged " + stableSec + "s of " + requiredSec + "s"
                                + (controlOk ? "" : ", no CONTROL/EMESSAGE yet") + ")");
                    }
                }

                if (missing.isEmpty() && notStable.isEmpty()) {
                    log(env, "AEIFSMPF fully captured: " + total + " rows for all " + seqs.size()
                            + " record sequence(s); last record_sequence " + lastSeq + " unchanged for >= "
                            + LAST_STABLE_FOR_SEC + "s (or completed by status; " + doneByStatus + " record(s) via "
                            + DONE_STATUSES + ")");
                    return new long[]{total, doneByStatus};
                }

                long elapsedSec = (now - startMs) / 1000;
                log(env, "not complete yet (" + elapsedSec + "s) - missing: " + missing + " | still writing: " + notStable);
                if (!missing.isEmpty() && now - lastDiagnoseMs >= DIAGNOSE_EVERY_SEC * 1000L) {
                    diagnose(env, conn, new ArrayList<>(missing));
                    lastDiagnoseMs = now;
                }
                Thread.sleep(POLL_INTERVAL_SEC * 1000L);
            }
        }
    }

    /** Prints why a record sequence is still missing: staging status, ifmstp rows, aeifsmpf rows (text match). */
    private static void diagnose(Env env, Connection conn, List<Long> missing) {
        for (Long seq : missing) {
            try {
                try (PreparedStatement ps = conn.prepareStatement(
                        "SELECT status, retry_count FROM tbl_inbound_raw_stg WHERE record_sequence = ?")) {
                    ps.setLong(1, seq);
                    try (ResultSet rs = ps.executeQuery()) {
                        boolean any = false;
                        while (rs.next()) { any = true; log(env, seq + " staging: status=" + rs.getString(1) + ", retry_count=" + rs.getInt(2)); }
                        if (!any) log(env, seq + " staging: NO ROW");
                    }
                }
                try (PreparedStatement ps = conn.prepareStatement("SELECT COUNT(*) FROM ifmstp WHERE ifbscs = ?")) {
                    ps.setLong(1, seq);
                    try (ResultSet rs = ps.executeQuery()) { rs.next(); log(env, seq + " ifmstp rows=" + rs.getLong(1)); }
                }
                try (PreparedStatement ps = conn.prepareStatement(
                        "SELECT COUNT(*) FROM aeifsmpf WHERE TRIM(CAST(ifsmbscs AS text)) = ?")) {
                    ps.setString(1, String.valueOf(seq));
                    try (ResultSet rs = ps.executeQuery()) { rs.next(); log(env, seq + " aeifsmpf rows (text match)=" + rs.getLong(1)); }
                }
            } catch (SQLException e) {
                log(env, seq + " diagnostics failed: " + e.getMessage());
            }
        }
    }

    /**
     * Writes SELECT * in table column order, header on row 1, to Sheet1.
     * Read_Excel_Test expects B=BSCS, C=segment, E,F,G, H=record - so the table's column order must
     * match your earlier manual exports (a warning is printed if ifsmbscs is not column B).
     * Text is written untrimmed (H must keep its trailing spaces).
     */
    private static int exportAeifsmpf(Env env, List<Long> seqs, List<Object[]> preservedRows) throws Exception {
        Files.createDirectories(env.exportFile.toAbsolutePath().getParent());
        int rowCount = 0;

        try (Connection conn = DriverManager.getConnection(env.jdbcUrl, env.dbUser, env.dbPassword())) {
            conn.setAutoCommit(false);                       // required by the pg driver for fetchSize streaming
            try (PreparedStatement ps = conn.prepareStatement(
                    "SELECT * FROM aeifsmpf WHERE ifsmbscs = ANY(?) ORDER BY ifsmbscs")) {
                ps.setFetchSize(1000);
                ps.setArray(1, conn.createArrayOf("bigint", seqs.toArray()));

                try (ResultSet rs = ps.executeQuery();
                     SXSSFWorkbook wb = new SXSSFWorkbook(500)) {
                    ResultSetMetaData md = rs.getMetaData();
                    int cols = md.getColumnCount();
                    if (cols < 2 || !AEIFSMPF_BSCS_COL.equalsIgnoreCase(md.getColumnName(2))) {
                        log(env, "WARNING: column B of the export is '" + (cols >= 2 ? md.getColumnName(2) : "?")
                                + "', Read_Excel_Test expects the BSCS there");
                    }

                    Sheet sheet = wb.createSheet(SHEET);
                    Row header = sheet.createRow(0);
                    for (int i = 1; i <= cols; i++) header.createCell(i - 1).setCellValue(md.getColumnName(i));

                    int r = 1;
                    while (rs.next()) {
                        Row row = sheet.createRow(r++);
                        for (int i = 1; i <= cols; i++) {
                            Object o = rs.getObject(i);
                            if (o == null) continue;
                            Cell cell = row.createCell(i - 1);
                            if (o instanceof Number n)       cell.setCellValue(n.doubleValue());
                            else if (o instanceof Boolean b) cell.setCellValue(b);
                            else                             cell.setCellValue(rs.getString(i));
                        }
                    }
                    rowCount = r - 1;                                  // rows fetched from the DB

                    // rows kept from the previous export file (records skipped by the PRE-CHECK)
                    for (Object[] vals : preservedRows) {
                        Row row = sheet.createRow(r++);
                        for (int i = 0; i < vals.length; i++) {
                            Object o = vals[i];
                            if (o == null) continue;
                            Cell cell = row.createCell(i);
                            if (o instanceof Number n)       cell.setCellValue(n.doubleValue());
                            else if (o instanceof Boolean b) cell.setCellValue(b);
                            else                             cell.setCellValue(o.toString());
                        }
                    }
                    if (!preservedRows.isEmpty()) {
                        log(env, "kept " + preservedRows.size() + " existing row(s) from the previous file; file now has " + (r - 1) + " data row(s)");
                    }
                    try (OutputStream out = Files.newOutputStream(env.exportFile)) { wb.write(out); }
                    wb.dispose();
                }
            }
            conn.rollback(); // read-only; just closes the cursor transaction
        }
        return rowCount;
    }

    // =====================================================================
    //  PRE-CHECK - read the existing export file (UAT)
    // =====================================================================
    private static class ExistingExport {
        final Set<Long> capturedSeqs = new LinkedHashSet<>();            // requested records already in the file (non-EMESSAGE segment)
        final List<Object[]> preservedRows = new ArrayList<>();          // every row of the file that is kept
    }

    /**
     * Reads the existing export file WITHOUT disturbing it. A requested record_sequence counts as captured when it
     * has at least one row whose ifsmitem (column C) is something other than IGNORE_ITEM.
     * Everything in the file is kept (including records that are not in RECORD_SEQUENCES) EXCEPT the old rows of a
     * requested record that is present only as EMESSAGE - that record is processed again and its new rows replace them.
     * If the file does not exist, nothing is skipped. If it exists but cannot be read (e.g. open in Excel) the run
     * stops, rather than silently re-processing everything.
     */
    private static ExistingExport readExistingExport(Env env, List<Long> seqs) throws Exception {
        ExistingExport result = new ExistingExport();
        if (!Files.exists(env.exportFile)) {
            log(env, "PRE-CHECK: " + env.exportFile.toAbsolutePath() + " does not exist - nothing to skip");
            return result;
        }
        Set<Long> wanted = new HashSet<>(seqs);
        List<Long> rowBscs = new ArrayList<>();
        List<Object[]> allRows = new ArrayList<>();
        Set<Long> hasRealItem = new HashSet<>();
        DataFormatter fmt = new DataFormatter();

        try (InputStream is = Files.newInputStream(env.exportFile);
             Workbook wb = WorkbookFactory.create(is)) {
            Sheet sh = wb.getSheet(SHEET) != null ? wb.getSheet(SHEET) : wb.getSheetAt(0);
            for (int r = 1; r <= sh.getLastRowNum(); r++) {          // row 0 = header
                Row row = sh.getRow(r);
                if (row == null) continue;

                Long bscs = null;                                     // column B = ifsmbscs
                Cell bCell = row.getCell(1);
                if (bCell != null) {
                    try {
                        bscs = bCell.getCellType() == CellType.NUMERIC
                                ? Long.valueOf((long) bCell.getNumericCellValue())
                                : Long.valueOf(fmt.formatCellValue(bCell).trim());
                    } catch (NumberFormatException e) { bscs = null; }
                }

                Cell cCell = row.getCell(2);                          // column C = ifsmitem
                String item = cCell == null ? "" : fmt.formatCellValue(cCell).trim();
                if (bscs != null && wanted.contains(bscs) && !item.isEmpty() && (IGNORE_ITEM == null || !item.equalsIgnoreCase(IGNORE_ITEM))) {
                    hasRealItem.add(bscs);
                }

                int n = Math.max(row.getLastCellNum(), 0);
                Object[] vals = new Object[n];
                for (int c = 0; c < n; c++) {
                    Cell cell = row.getCell(c);
                    if (cell == null || cell.getCellType() == CellType.BLANK) continue;
                    switch (cell.getCellType()) {
                        case NUMERIC -> vals[c] = cell.getNumericCellValue();
                        case BOOLEAN -> vals[c] = cell.getBooleanCellValue();
                        case STRING  -> vals[c] = cell.getStringCellValue();
                        default      -> vals[c] = fmt.formatCellValue(cell);
                    }
                }
                rowBscs.add(bscs);
                allRows.add(vals);
            }
        } catch (java.io.IOException | RuntimeException e) {
            throw new IllegalStateException("PRE-CHECK could not read " + env.exportFile.toAbsolutePath()
                    + " (is it open in Excel?): " + e.getMessage(), e);
        }

        for (Long seq : seqs) if (hasRealItem.contains(seq)) result.capturedSeqs.add(seq);   // keep the input order

        int dropped = 0;
        for (int i = 0; i < allRows.size(); i++) {
            Long b = rowBscs.get(i);
            boolean stale = b != null && wanted.contains(b) && !result.capturedSeqs.contains(b);  // EMESSAGE-only leftovers
            if (stale) dropped++; else result.preservedRows.add(allRows.get(i));
        }
        log(env, "PRE-CHECK: file has " + allRows.size() + " data row(s); keeping " + result.preservedRows.size()
                + " untouched" + (dropped > 0 ? ", replacing " + dropped + " old row(s) of records processed again" : ""));
        return result;
    }

    // =====================================================================
    //  STEP 6/6 - run the comparison tool (once, after BOTH environments finished step 5)
    // =====================================================================
    private static void step6_runComparison(List<Long> seqs) {
        System.out.println("STEP 6/6 - running the comparison tool (Read_Excel_Test) for ONLY the " + seqs.size()
                + " record sequence(s) in RECORD_SEQUENCES");
        warnIfMissingInFile(QA_FILE, seqs, "AEIFSMPF_QA.xlsx");
        warnIfMissingInFile(PROD_FILE, seqs, "AEIFSMPF_Prod.xlsx");
        Read_Excel_Test.ONLY_BSCS = new HashSet<>(seqs);          // comparison tool filters on this
        org.testng.TestNG testng = new org.testng.TestNG();
        testng.setTestClasses(new Class[]{Read_Excel_Test.class});
        testng.run();
        System.out.println("STEP 6/6 done - Read_Excel_Test finished, TestNG status = " + testng.getStatus()
                + " (compare report path is printed above)");
    }

    /** Prints which of the requested record sequences have no rows at all in the given export file. */
    private static void warnIfMissingInFile(Path file, List<Long> seqs, String label) {
        try (InputStream is = Files.newInputStream(file); Workbook wb = WorkbookFactory.create(is)) {
            Sheet sh = wb.getSheet(SHEET) != null ? wb.getSheet(SHEET) : wb.getSheetAt(0);
            DataFormatter fmt = new DataFormatter();
            Set<Long> present = new HashSet<>();
            for (int r = 1; r <= sh.getLastRowNum(); r++) {
                Row row = sh.getRow(r);
                if (row == null || row.getCell(1) == null) continue;
                try { present.add(Long.parseLong(fmt.formatCellValue(row.getCell(1)).trim())); }
                catch (NumberFormatException ignore) { }
            }
            List<Long> missing = new ArrayList<>(seqs);
            missing.removeAll(present);
            if (!missing.isEmpty()) System.out.println("WARNING: " + label + " has NO rows for " + missing
                    + " - these will show as missing in the comparison");
        } catch (Exception e) {
            System.out.println("WARNING: could not check " + label + ": " + e.getMessage());
        }
    }

    // ---------------- helpers ----------------
    static String checkSet(String value, String what) {
        if (value == null || value.isEmpty() || value.startsWith("<"))
            throw new IllegalStateException(what + " has not been filled in (see the PASSWORDS block in AeifsmpfRegressionRunner)");
        return value;
    }

    private static void log(Env env, String msg) { System.out.println("[" + env.name + "] " + msg); }

    /** Same as log(), with a blank-line-free banner so each step stands out in the console. */
    private static void logStep(Env env, String msg) { System.out.println("[" + env.name + "] ===== " + msg + " ====="); }
}
