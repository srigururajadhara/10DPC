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
import java.time.Duration;
import java.util.*;
import java.util.concurrent.*;
import java.util.concurrent.atomic.AtomicBoolean;
import java.util.concurrent.atomic.AtomicInteger;

/**
 * EnvPrepAndPush  (shared engine - do not run this class directly)
 * ---------------------------------------------------------------------
 * Prepares ONE environment, pushes the records and (optionally) captures AEIFSMPF.
 * Run it through the launchers:  QaPrepAndPush (QA)  /  UatPrepAndPush (UAT).
 *
 * Sequence, in this order:
 *   STEP 1/5  clean up IFMSTP        (ifbscc = ifbsco, one row per ifbscs+ifbscq)
 *   STEP 2/5  clean up TBL_INBOUND_RAW_STG  (delete old rows, insert exactly ONE fresh row per record_sequence)
 *   STEP 3/5  delete from ALL DB tables     (AEIFSMPF + every RecordDeleter rule)
 *             steps 1-3 = ONE transaction, committed together (dry run = rolled back)
 *   STEP 4/5  push to RabbitMQ       (one message per record_sequence, body = the record_sequence)
 *   STEP 5/5  capture AEIFSMPF       ONLY IF the launcher's CAPTURE_AEIFSMPF flag is true:
 *             wait (no time limit) until every record is completely written, then export to the environment's file.
 *             UAT (skipIfAlreadyInFile = true) : records already in the file are skipped; only the missing ones are
 *                                                captured and ADDED - every row already in the file is kept.
 *             QA  (skipIfAlreadyInFile = false): nothing is skipped; the WHOLE export file is erased and rewritten
 *                                                with the records of this run.
 *
 * CAPTURE_AEIFSMPF = false -> the run ends after step 4 (cleanup + push only, AEIFSMPF is not captured).
 * CLEANUP_AND_PUSH  = false -> steps 1-4 are skipped (nothing is cleaned or pushed again); only step 5 runs.
 *                              Use it to capture later what an earlier run already pushed.
 * The comparison tool is never run from here. At the start of every run the requested record sequences are
 * written to TestData/AEIFSMPF_Input/compare_bscs_<ENV>.txt so that Read_Excel_Test, when you run it yourself,
 * compares exactly those record sequences.
 *
 * Optional PRE-CHECK (Config.skipIfAlreadyInFile): the export file is read first and every record_sequence already
 * in it with at least one segment is skipped completely (no cleanup, no push, no capture). EMESSAGE rows count as
 * captured too, unless Config.ignoreItem names an ifsmitem to ignore (null = ignore nothing).
 * ---------------------------------------------------------------------
 */
public class EnvPrepAndPush {

    /** Connection + RabbitMQ + export-file settings of one environment. */
    public static class Config {
        final String name, jdbcUrl, dbUser, dbPassword;
        final String rabbitUrl, rabbitVhost, rabbitExchange, rabbitRoutingKey, rabbitUser, rabbitPassword;
        final Path exportFile;               // AEIFSMPF_QA.xlsx / AEIFSMPF_Prod.xlsx
        final boolean skipIfAlreadyInFile;   // PRE-CHECK on/off
        final String ignoreItem;             // ifsmitem that does NOT count as "captured"; null = every item counts (EMESSAGE included)
        final StagingProfile staging;        // source / country / device / created_user of the tbl_inbound_raw_stg row

        public Config(String name, String jdbcUrl, String dbUser, String dbPassword,
                      String rabbitUrl, String rabbitVhost, String rabbitExchange, String rabbitRoutingKey,
                      String rabbitUser, String rabbitPassword, Path exportFile,
                      boolean skipIfAlreadyInFile, String ignoreItem, StagingProfile staging) {
            this.name = name; this.jdbcUrl = jdbcUrl; this.dbUser = dbUser; this.dbPassword = dbPassword;
            this.rabbitUrl = rabbitUrl; this.rabbitVhost = rabbitVhost; this.rabbitExchange = rabbitExchange;
            this.rabbitRoutingKey = rabbitRoutingKey; this.rabbitUser = rabbitUser; this.rabbitPassword = rabbitPassword;
            this.exportFile = exportFile; this.skipIfAlreadyInFile = skipIfAlreadyInFile; this.ignoreItem = ignoreItem;
            this.staging = staging;
        }

        /** Same as above with the default staging row (Sabre, country 7). */
        public Config(String name, String jdbcUrl, String dbUser, String dbPassword,
                      String rabbitUrl, String rabbitVhost, String rabbitExchange, String rabbitRoutingKey,
                      String rabbitUser, String rabbitPassword, Path exportFile,
                      boolean skipIfAlreadyInFile, String ignoreItem) {
            this(name, jdbcUrl, dbUser, dbPassword, rabbitUrl, rabbitVhost, rabbitExchange, rabbitRoutingKey,
                    rabbitUser, rabbitPassword, exportFile, skipIfAlreadyInFile, ignoreItem, StagingProfile.SABRE_DEFAULT);
        }
    }

    /** Message body template. Placeholders: {record_sequence}, {unique_id}. */
    private static final String PAYLOAD_TEMPLATE = "{record_sequence}";

    // ---------------- capture settings (STEP 5, only used when capture is on) ----------------
    private static final int INITIAL_WAIT_MIN_SEC = 60;
    private static final int INITIAL_WAIT_MAX_SEC = 180;
    private static final int POLL_INTERVAL_SEC    = 10;
    private static final int OTHER_STABLE_FOR_SEC = 60;     // row count unchanged this long = record complete
    private static final int LAST_STABLE_FOR_SEC  = 300;    // the LAST record of the list needs this long (5 min)
    private static final boolean REQUIRE_CONTROL_SEGMENT = true;
    private static final int DIAGNOSE_EVERY_SEC = 300;
    /**
     * ABORT RULE for a record that is not finished in AEIFSMPF (missing entirely, or still incomplete):
     * once the run has waited longer than max(ABORT_MIN_OVERDUE_SEC, ABORT_OVERDUE_FACTOR x the average
     * time the OTHER records took to appear), ifmstp is checked for every such record (every ABORT_CHECK_EVERY_SEC):
     *   - no ifmstp row at all, or no row with ifbscq = 1       -> record is ABORTED
     *   - the ifbscq = 1 row has ifbscc = 'ER'                   -> record is ABORTED
     *   - anything else (ifmstp looks fine)                      -> keep waiting, the record is just slow
     * ABORTED = stop waiting for it. AEIFSMPF is looked at first: whatever rows it already holds for that record are
     * captured and exported as they are; if it holds nothing, nothing is captured for it. Either way the run carries on
     * with the remaining records.
     */
    private static final int    ABORT_MIN_OVERDUE_SEC  = 180;
    private static final double ABORT_OVERDUE_FACTOR   = 2.0;
    private static final int    ABORT_CHECK_EVERY_SEC  = 60;
    /** staging status that means the service is finished with the record -> complete immediately */
    private static final Set<String> DONE_STATUSES = new HashSet<>(Arrays.asList("SMIRERROR", "SMIRCREATED"));
    private static final String SHEET = "Sheet1";
    private static final String AEIFSMPF_BSCS_COL = "ifsmbscs";

    // =====================================================================
    /** Full run: cleanup + push, and capture only when captureAeifsmpf is true. */
    public static void run(Config cfg, List<Long> input, boolean dryRun, boolean captureAeifsmpf) throws Exception {
        run(cfg, input, dryRun, captureAeifsmpf, true);
    }

    public static void run(Config cfg, List<Long> input, boolean dryRun, boolean captureAeifsmpf, boolean cleanupAndPush) throws Exception {
        checkSet(cfg.dbPassword, cfg.name + " DB password");
        checkSet(cfg.rabbitPassword, cfg.name + " RabbitMQ password");
        Class.forName("org.postgresql.Driver");

        List<Long> all = new ArrayList<>(new LinkedHashSet<>(input));
        if (all.isEmpty()) throw new IllegalStateException("RECORD_SEQUENCES is empty");
        System.out.println((dryRun ? "[DRY RUN - steps 1-3 will be rolled back, nothing pushed] " : "[LIVE] ")
                + cfg.name + ": " + all.size() + " record sequence(s) | CLEANUP_AND_PUSH = " + cleanupAndPush
                + " | CAPTURE_AEIFSMPF = " + captureAeifsmpf
                + (!cleanupAndPush ? " (capture only)" : captureAeifsmpf ? "" : " (cleanup + push only)"));

        if (!cleanupAndPush && !captureAeifsmpf)
            throw new IllegalStateException("CLEANUP_AND_PUSH = false and CAPTURE_AEIFSMPF = false: nothing to do");

        // remember which record sequences this environment was asked for - Read_Excel_Test compares exactly those
        if (!dryRun) writeCompareList(cfg, all);

        // ---- read the existing export file ONCE, before anything is changed - only in "skip already captured" mode (UAT).
        //      In QA mode (skipIfAlreadyInFile = false) the file is erased and rewritten, so its content is not needed. ----
        FileSnapshot snap = cfg.skipIfAlreadyInFile ? readSnapshot(cfg, all) : new FileSnapshot();

        // fail fast (before any cleanup/push/wait) if the export file is locked, e.g. open in Excel
        if (captureAeifsmpf && !dryRun) checkExportFileWritable(cfg);

        // ---- optional PRE-CHECK ----
        List<Long> seqs = all;
        if (cfg.skipIfAlreadyInFile) {
            Set<Long> captured = new LinkedHashSet<>();
            for (Long s : all) if (snap.hasRealItem.contains(s)) captured.add(s);
            seqs = new ArrayList<>(all);
            seqs.removeAll(captured);
            banner(cfg, "PRE-CHECK - " + cfg.exportFile.getFileName() + " already holds " + captured.size() + " of "
                    + all.size() + " record sequence(s) with at least one segment"
                    + (cfg.ignoreItem == null ? " (EMESSAGE counts too)" : " other than " + cfg.ignoreItem));
            log(cfg, "skipping (already captured): " + captured);
            log(cfg, "will process: " + seqs);
            if (seqs.isEmpty()) { banner(cfg, "nothing to do - every record sequence is already captured"); return; }
        }
        final List<Long> todo = seqs;

        // rows of the export file that stay exactly as they are:
        //   UAT (skipIfAlreadyInFile = true)  -> every row except those of the records processed now (they are added/replaced)
        //   QA  (skipIfAlreadyInFile = false) -> none: the whole file is erased and rewritten
        List<Object[]> preservedRows = (captureAeifsmpf && cfg.skipIfAlreadyInFile)
                ? snap.rowsExcept(new HashSet<>(todo)) : Collections.emptyList();
        if (captureAeifsmpf && !cfg.skipIfAlreadyInFile) {
            log(cfg, "export file " + cfg.exportFile.getFileName() + " will be ERASED and rewritten with the " + todo.size()
                    + " record(s) of this run (nothing is kept from the old file)");
        }

        // ---- capture only: no cleanup, no push ----
        if (!cleanupAndPush) {
            if (dryRun) { banner(cfg, "DRY RUN -> capture-only run not executed"); return; }
            banner(cfg, "CLEANUP_AND_PUSH = false -> STEPS 1-4 skipped, capturing AEIFSMPF only for " + todo.size() + " record(s)");
            step5_captureAeifsmpf(cfg, todo, preservedRows);                 // STEP 5
            banner(cfg, "DONE - captured " + todo.size() + " record(s) -> " + cfg.exportFile.toAbsolutePath());
            return;
        }

        // ---- the service must not be consuming leftovers of an earlier run while we delete from its tables ----
        checkQueueEmpty(cfg, dryRun);

        // ---- STEPS 1-3: one DB transaction ----
        Map<Long, String> uniqueIds;
        log(cfg, "connecting to the database ...");
        DriverManager.setLoginTimeout(30);                      // fail after 30s instead of hanging if the DB is unreachable
        try (Connection conn = openConnection(cfg)) {
            log(cfg, "connected");
            conn.setAutoCommit(false);
            try (Statement st = conn.createStatement()) {
                // a delete blocked by another session fails after 2 minutes with a clear error instead of hanging for ever
                st.execute("SET LOCAL lock_timeout = '" + LOCK_TIMEOUT_SEC + "s'");
            }
            try {
                Keys keys = prepKeys(cfg, conn, todo);                   // read-only prep (before step 2 replaces the stg rows)
                step1_cleanIfmstp(cfg, conn, todo);                      // STEP 1
                uniqueIds = step2_cleanStaging(cfg, conn, todo);         // STEP 2
                step3_deleteFromAllTables(cfg, conn, todo, keys);        // STEP 3

                if (dryRun) { conn.rollback(); banner(cfg, "DRY RUN -> steps 1-3 rolled back, nothing pushed"); return; }
                conn.commit();
                banner(cfg, "STEPS 1-3 committed");
            } catch (Exception ex) {
                conn.rollback();
                throw ex;
            }
        }

        step4_pushToRabbitMq(cfg, todo, uniqueIds);                      // STEP 4

        if (!captureAeifsmpf) {
            banner(cfg, "DONE - " + todo.size() + " record(s) cleaned up and pushed. CAPTURE_AEIFSMPF = false, so AEIFSMPF is NOT captured.");
            return;
        }
        step5_captureAeifsmpf(cfg, todo, preservedRows);                 // STEP 5
        banner(cfg, "DONE - cleaned up, pushed and captured " + todo.size() + " record(s) -> " + cfg.exportFile.toAbsolutePath());
    }

    // ---------------- read-only prep: TRNR / locator keys (mirrors Read_Excel) ----------------
    private static class Keys {
        final Set<Long> trnrSet = new LinkedHashSet<>();
        final Set<String> locatorSet = new LinkedHashSet<>();
        List<Long> trnr; List<String> locators;
    }

    private static final int PREP_BATCH = 1000;      // tickets looked up per query (one table scan per batch, not per ticket)

    private static Keys prepKeys(Config cfg, Connection conn, List<Long> seqs) throws SQLException {
        Keys keys = new Keys();
        long t0 = System.currentTimeMillis();

        // 1. every staging row of the requested records -> (ticketDocument, recordLocator)
        log(cfg, "PREP (read-only): reading tbl_inbound_raw_stg for " + seqs.size() + " record(s) ...");
        List<String[]> recs = new ArrayList<>();             // {ticket, locator}
        Set<String> tickets = new LinkedHashSet<>();
        try (PreparedStatement ps = conn.prepareStatement(
                "SELECT record_sequence, json_object FROM tbl_inbound_raw_stg WHERE record_sequence = ANY(?)")) {
            ps.setArray(1, conn.createArrayOf("bigint", seqs.toArray()));
            try (ResultSet rs = ps.executeQuery()) {
                while (rs.next()) {
                    String json = rs.getString("json_object");
                    if (json == null || json.trim().isEmpty()) continue;
                    String ticket  = Read_Excel.extractJsonStringValue(json, "ticketDocument");
                    String locator = Read_Excel.extractJsonStringValue(json, "recordLocator");
                    if (ticket == null || ticket.trim().isEmpty()) continue;
                    ticket = ticket.trim();
                    recs.add(new String[]{ticket, locator});
                    tickets.add(ticket);
                }
            }
        }
        log(cfg, "PREP: " + recs.size() + " staging row(s) with a ticket, " + tickets.size() + " distinct ticket(s) ("
                + (System.currentTimeMillis() - t0) / 1000 + "s)");

        // 2. tkmstp + inmstp looked up in batches instead of two queries per ticket
        Map<String, List<String>> trnrByTicket = new HashMap<>();
        Set<String> inInmstp = new HashSet<>();
        List<String> all = new ArrayList<>(tickets);
        int batches = (all.size() + PREP_BATCH - 1) / PREP_BATCH;
        for (int i = 0; i < batches; i++) {
            List<String> batch = all.subList(i * PREP_BATCH, Math.min(all.size(), (i + 1) * PREP_BATCH));
            Array arr = conn.createArrayOf("text", batch.toArray());
            try (PreparedStatement ps = conn.prepareStatement(
                    "SELECT TRIM(tktkt), tktrnr FROM tkmstp WHERE TRIM(tktkt) = ANY(?)")) {
                ps.setArray(1, arr);
                try (ResultSet rs = ps.executeQuery()) {
                    while (rs.next()) trnrByTicket.computeIfAbsent(rs.getString(1), k -> new ArrayList<>()).add(rs.getString(2));
                }
            }
            try (PreparedStatement ps = conn.prepareStatement(
                    "SELECT DISTINCT TRIM(intkt) FROM inmstp WHERE incomp = '7' AND TRIM(intkt) = ANY(?)")) {
                ps.setArray(1, arr);
                try (ResultSet rs = ps.executeQuery()) {
                    while (rs.next()) inInmstp.add(rs.getString(1));
                }
            }
            log(cfg, "PREP: ticket lookup batch " + (i + 1) + " / " + batches + " done (" + (System.currentTimeMillis() - t0) / 1000 + "s)");
        }

        // 3. same rule as Read_Excel: ticket must be in tkmstp AND in inmstp (incomp = '7')
        for (String[] r : recs) {
            List<String> trnrs = trnrByTicket.get(r[0]);
            if (trnrs == null || trnrs.isEmpty() || !inInmstp.contains(r[0])) continue;
            for (String t : trnrs) {
                try { keys.trnrSet.add(Long.parseLong(t.trim())); }
                catch (NumberFormatException ignore) { System.err.println("Skipping non-numeric tktrnr: " + t); }
            }
            if (r[1] != null && !r[1].trim().isEmpty()) keys.locatorSet.add(r[1].trim());
        }
        keys.trnr = new ArrayList<>(keys.trnrSet);
        keys.locators = new ArrayList<>(keys.locatorSet);
        log(cfg, "PREP (read-only) done in " + (System.currentTimeMillis() - t0) / 1000 + "s: found " + keys.trnr.size()
                + " trnr, " + keys.locators.size() + " record locator(s) for the table deletes in step 3");
        return keys;
    }

    // ---------------- STEP 1/5 ----------------
    private static void step1_cleanIfmstp(Config cfg, Connection conn, List<Long> seqs) throws SQLException {
        banner(cfg, "STEP 1/5 - cleaning up IFMSTP (ifbscc = ifbsco, one row per ifbscs+ifbscq)");
        int[] c = IfmstpCleanup.cleanIfmstp(conn, seqs);
        log(cfg, "ifmstp: updated=" + c[0] + ", duplicate rows deleted=" + c[1]);
    }

    // ---------------- STEP 2/5 ----------------
    private static Map<Long, String> step2_cleanStaging(Config cfg, Connection conn, List<Long> seqs) throws SQLException {
        banner(cfg, "STEP 2/5 - cleaning up TBL_INBOUND_RAW_STG (delete old rows, insert exactly 1 new row per record_sequence)");
        log(cfg, "staging row to insert: " + cfg.staging);
        int old = IfmstpCleanup.deleteStaging(conn, seqs);
        Map<Long, String> ids = IfmstpCleanup.insertStaging(conn, seqs, cfg.staging);
        IfmstpCleanup.verifyOneStagingRowEach(conn, seqs);   // throws -> rollback
        log(cfg, "tbl_inbound_raw_stg: removed " + old + " old row(s), inserted " + ids.size() + ", verified 1 row per record_sequence");
        return ids;
    }

    // ---------------- guards before the deletes ----------------
    private static final int LOCK_TIMEOUT_SEC = 120;
    /** true = stop when the queue still holds messages (the service would write into the tables being deleted). */
    private static final boolean REQUIRE_EMPTY_QUEUE = true;

    private static void checkQueueEmpty(Config cfg, boolean dryRun) throws Exception {
        try {
            HttpClient http = HttpClient.newBuilder().connectTimeout(Duration.ofSeconds(15)).build();
            String auth = Base64.getEncoder().encodeToString(
                    (cfg.rabbitUser + ":" + cfg.rabbitPassword).getBytes(StandardCharsets.UTF_8));
            HttpRequest req = HttpRequest.newBuilder(URI.create(
                            cfg.rabbitUrl + "/api/queues/" + enc(cfg.rabbitVhost) + "/" + enc(cfg.rabbitRoutingKey)))
                    .timeout(Duration.ofSeconds(30)).header("Authorization", "Basic " + auth).GET().build();
            HttpResponse<String> resp = http.send(req, HttpResponse.BodyHandlers.ofString());
            if (resp.statusCode() != 200) {
                log(cfg, "queue check skipped (HTTP " + resp.statusCode() + ")");
                return;
            }
            java.util.regex.Matcher m = java.util.regex.Pattern.compile("\"messages\"\\s*:\\s*(\\d+)").matcher(resp.body());
            if (!m.find()) { log(cfg, "queue check skipped (no message count in the answer)"); return; }
            long n = Long.parseLong(m.group(1));
            log(cfg, "queue " + cfg.rabbitRoutingKey + " holds " + n + " message(s) before the cleanup");
            if (n > 0 && REQUIRE_EMPTY_QUEUE && !dryRun) {
                throw new IllegalStateException("queue " + cfg.rabbitRoutingKey + " still holds " + n
                        + " message(s) from an earlier run - the service is still writing to the tables that STEP 3 deletes from. "
                        + "Wait until the queue is empty (or purge it in the RabbitMQ console), then run again.");
            }
        } catch (IllegalStateException e) {
            throw e;
        } catch (Exception e) {
            log(cfg, "queue check skipped (" + e.getMessage() + ")");
        }
    }

    // ---------------- STEP 3/5 ----------------
    private static void step3_deleteFromAllTables(Config cfg, Connection conn, List<Long> seqs, Keys keys) throws SQLException {
        banner(cfg, "STEP 3/5 - deleting from ALL DB tables (AEIFSMPF + every RecordDeleter rule)");
        try (PreparedStatement ps = conn.prepareStatement("DELETE FROM aeifsmpf WHERE ifsmbscs = ANY(?)")) {
            ps.setArray(1, conn.createArrayOf("bigint", seqs.toArray()));
            log(cfg, "aeifsmpf: deleted=" + ps.executeUpdate());
        }
        long total = 0;
        int n = 0;
        for (RecordDeleter.DeleteRule rule : RecordDeleter.RULES) {
            n++;
            if (rule.keyType == RecordDeleter.KeyType.RECORD_LOCATOR) {
                log(cfg, "rule " + n + "/" + RecordDeleter.RULES.size() + ": " + rule.table + "." + rule.column + " (record locators)");
            }
            total += RecordDeleter.executeRule(conn, rule, keys.trnr, seqs, keys.locators);
        }
        log(cfg, "RecordDeleter: total rows deleted=" + total);
    }

    // ---------------- STEP 4/5 ----------------
    /** Parallel HTTP calls for the push. 1 = strictly one after another, in list order (default). e.g. 8 = faster. */
    private static final int PUSH_THREADS = 1;
    private static final int PUSH_LOG_EVERY = 100;       // progress line every N messages
    private static final int PUSH_TIMEOUT_SEC = 60;      // one publish call taking longer than this fails the run

    private static void step4_pushToRabbitMq(Config cfg, List<Long> seqs, Map<Long, String> uniqueIds) throws Exception {
        banner(cfg, "STEP 4/5 - pushing " + seqs.size() + " message(s) to RabbitMQ (vhost " + cfg.rabbitVhost
                + ", queue " + cfg.rabbitRoutingKey + ", " + PUSH_THREADS + " parallel call(s))");
        HttpClient http = HttpClient.newBuilder().connectTimeout(Duration.ofSeconds(15)).build();
        String auth = Base64.getEncoder().encodeToString(
                (cfg.rabbitUser + ":" + cfg.rabbitPassword).getBytes(StandardCharsets.UTF_8));
        String url = cfg.rabbitUrl + "/api/exchanges/" + enc(cfg.rabbitVhost) + "/" + enc(cfg.rabbitExchange) + "/publish";

        int total = seqs.size();
        AtomicInteger done = new AtomicInteger();
        AtomicBoolean abort = new AtomicBoolean(false);
        Set<Long> published = ConcurrentHashMap.newKeySet();
        long startMs = System.currentTimeMillis();

        ExecutorService pool = Executors.newFixedThreadPool(PUSH_THREADS);
        List<Future<?>> futures = new ArrayList<>();
        for (Long seq : seqs) {                                   // submitted in list order
            futures.add(pool.submit(() -> {
                if (abort.get()) return null;                     // an earlier call failed: stop sending
                try {
                    String payload = PAYLOAD_TEMPLATE
                            .replace("{record_sequence}", String.valueOf(seq))
                            .replace("{unique_id}", uniqueIds.get(seq));
                    String body = "{\"properties\":{},\"routing_key\":" + jsonString(cfg.rabbitRoutingKey)
                            + ",\"payload\":" + jsonString(payload) + ",\"payload_encoding\":\"string\"}";
                    HttpRequest req = HttpRequest.newBuilder(URI.create(url))
                            .timeout(Duration.ofSeconds(PUSH_TIMEOUT_SEC))
                            .header("Authorization", "Basic " + auth)
                            .header("Content-Type", "application/json")
                            .POST(HttpRequest.BodyPublishers.ofString(body)).build();
                    HttpResponse<String> resp = http.send(req, HttpResponse.BodyHandlers.ofString());
                    if (resp.statusCode() / 100 != 2 || !resp.body().contains("\"routed\":true")) {
                        throw new IllegalStateException("RabbitMQ publish failed for " + seq + ": HTTP "
                                + resp.statusCode() + " " + resp.body());
                    }
                    published.add(seq);
                    int n = done.incrementAndGet();
                    if (n % PUSH_LOG_EVERY == 0 || n == total) {
                        long sec = Math.max(1, (System.currentTimeMillis() - startMs) / 1000);
                        log(cfg, "published " + n + " / " + total + "  (" + sec + "s elapsed, about " + (n / sec) + " msg/s)");
                    }
                } catch (Exception e) {
                    abort.set(true);
                    throw e;
                }
                return null;
            }));
        }
        pool.shutdown();

        Exception firstError = null;
        for (Future<?> f : futures) {
            try { f.get(); }
            catch (ExecutionException e) { if (firstError == null) firstError = (Exception) e.getCause(); }
        }

        if (firstError != null) {
            List<Long> notPublished = new ArrayList<>(seqs);
            notPublished.removeAll(published);
            log(cfg, "PUSH FAILED after " + published.size() + " of " + total + " message(s): " + firstError);
            log(cfg, published.size() + " message(s) ARE already in the queue - do not push those again (duplicates).");
            log(cfg, "NOT published (" + notPublished.size() + "): " + notPublished);
            throw new IllegalStateException("RabbitMQ push stopped: " + firstError.getMessage(), firstError);
        }
        log(cfg, "published " + total + " message(s)");
    }

    // =====================================================================
    //  STEP 5/5 - capture AEIFSMPF (only when CAPTURE_AEIFSMPF = true)
    // =====================================================================
    private static void step5_captureAeifsmpf(Config cfg, List<Long> seqs, List<Object[]> preservedRows) throws Exception {
        banner(cfg, "STEP 5/5 - capturing AEIFSMPF (waiting until every record_sequence is completely written)");
        long[] waitResult = waitForAeifsmpf(cfg, seqs);       // {total rows counted, records completed by status}
        long expectedRows = waitResult[0];
        int rows = exportAeifsmpf(cfg, seqs, preservedRows);
        log(cfg, "exported " + rows + " fresh AEIFSMPF row(s) -> " + cfg.exportFile.toAbsolutePath());
        if (rows != expectedRows) {
            String msg = "Export has " + rows + " rows but " + expectedRows + " were counted when capture was declared complete";
            if (waitResult[1] > 0) log(cfg, "WARNING: " + msg + " (" + waitResult[1] + " record(s) were completed by status, rows may still have been arriving)");
            else throw new IllegalStateException(msg + " - rows were still arriving; capture them again");
        }
    }

    private static long[] waitForAeifsmpf(Config cfg, List<Long> seqs) throws Exception {
        int initial = Math.max(INITIAL_WAIT_MIN_SEC, Math.min(INITIAL_WAIT_MAX_SEC, INITIAL_WAIT_MIN_SEC + 2 * seqs.size()));
        log(cfg, "waiting " + initial + "s for the service to start writing AEIFSMPF ...");
        Thread.sleep(initial * 1000L);
        long startMs = System.currentTimeMillis() - initial * 1000L;
        long lastDiagnoseMs = System.currentTimeMillis();
        Map<Long, String> aborted = new LinkedHashMap<>();   // record_sequence -> reason it was aborted
        Map<Long, Long> firstSeenMs = new HashMap<>();       // when each record's first AEIFSMPF row appeared
        long lastAbortCheckMs = 0;

        Map<Long, Long> lastCount = new HashMap<>();
        Map<Long, Long> lastChangeMs = new HashMap<>();
        Set<Long> announced = new HashSet<>();

        Connection conn = openConnection(cfg);
        try {
            while (true) {
              try {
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
                Long lastSeq = null;                                   // last record that is still being waited for
                for (int i = seqs.size() - 1; i >= 0; i--) {
                    if (!aborted.containsKey(seqs.get(i))) { lastSeq = seqs.get(i); break; }
                }
                List<Long> missing = new ArrayList<>();
                Map<Long, String> notStable = new LinkedHashMap<>();   // record_sequence -> description
                long total = 0;
                long doneByStatus = 0;
                for (Long seq : seqs) {
                    if (aborted.containsKey(seq)) {                    // given up on: no more waiting, rows already in AEIFSMPF are still exported
                        Long ac = counts.get(seq);
                        total += (ac == null ? 0 : ac);
                        continue;
                    }
                    Long c = counts.get(seq);
                    if (c != null) firstSeenMs.putIfAbsent(seq, now);
                    String st = statuses.get(seq);
                    if (st != null && DONE_STATUSES.contains(st)) {
                        doneByStatus++;
                        total += (c == null ? 0 : c);
                        if (announced.add(seq)) {
                            log(cfg, seq + " status=" + st + " -> treated as complete, " + (c == null ? 0 : c)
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
                        notStable.put(seq, seq + " (" + c + " rows, unchanged " + stableSec + "s of " + requiredSec + "s"
                                + (controlOk ? "" : ", no CONTROL/EMESSAGE yet") + ")");
                    }
                }

                // ---- ABORT RULE: records that never appeared, checked against ifmstp ----
                if (!missing.isEmpty() && now - lastAbortCheckMs >= ABORT_CHECK_EVERY_SEC * 1000L) {
                    double avgSec = 0;
                    if (!firstSeenMs.isEmpty()) {
                        long sum = 0;
                        for (long t : firstSeenMs.values()) sum += (t - startMs);
                        avgSec = sum / 1000.0 / firstSeenMs.size();
                    }
                    double thresholdSec = Math.max(ABORT_MIN_OVERDUE_SEC, ABORT_OVERDUE_FACTOR * avgSec);
                    double waitedSec = (now - startMs) / 1000.0;
                    if (waitedSec >= thresholdSec) {
                        lastAbortCheckMs = now;
                        List<Long> candidates = new ArrayList<>(missing);
                        candidates.addAll(notStable.keySet());
                        Map<Long, String> toAbort = checkIfmstpForAbort(conn, candidates);
                        for (Map.Entry<Long, String> e : toAbort.entrySet()) {
                            Long rowsNow = counts.get(e.getKey());           // AEIFSMPF is checked first
                            String outcome = (rowsNow == null || rowsNow == 0)
                                    ? "nothing in AEIFSMPF - nothing to capture"
                                    : rowsNow + " AEIFSMPF row(s) found - captured as they are, no more waiting";
                            aborted.put(e.getKey(), e.getValue() + "; " + outcome);
                            log(cfg, e.getKey() + " ABORTED - " + e.getValue() + "; " + outcome + "  (waited " + Math.round(waitedSec)
                                    + "s; other records took " + Math.round(avgSec) + "s on average to appear)");
                        }
                        missing.removeAll(toAbort.keySet());
                        notStable.keySet().removeAll(toAbort.keySet());      // rows of these were already counted in total above
                    }
                }

                if (missing.isEmpty() && notStable.isEmpty()) {
                    log(cfg, "AEIFSMPF fully captured: " + total + " rows for all " + seqs.size()
                            + " record sequence(s); last record_sequence " + lastSeq + " unchanged for >= "
                            + LAST_STABLE_FOR_SEC + "s (or completed by status; " + doneByStatus + " record(s) via "
                            + DONE_STATUSES + ")");
                    if (!aborted.isEmpty()) {
                        log(cfg, "ABORTED " + aborted.size() + " record(s) (no more waiting; any rows they had were captured): " + aborted);
                        writeAbortedList(cfg, aborted);
                    }
                    return new long[]{total, doneByStatus + aborted.size()};   // aborted records tolerate late rows like status-complete ones
                }

                long elapsedSec = (now - startMs) / 1000;
                log(cfg, "not complete yet (" + elapsedSec + "s) - missing: " + missing + " | still writing: " + notStable.values());
                if (!missing.isEmpty() && now - lastDiagnoseMs >= DIAGNOSE_EVERY_SEC * 1000L) {
                    diagnose(cfg, conn, new ArrayList<>(missing));
                    lastDiagnoseMs = now;
                }
                Thread.sleep(POLL_INTERVAL_SEC * 1000L);
              } catch (SQLException e) {
                // the wait can last hours - a dropped connection (reset by the network / VPN / DB) must not kill it
                log(cfg, "database connection problem while waiting (" + e.getMessage() + ") - reconnecting ...");
                conn = reconnect(cfg, conn);
              }
            }
        } finally {
            closeQuietly(conn);
        }
    }

    /** Opens a DB connection with TCP keep-alive (stops idle connections being dropped) and a connect timeout. */
    private static Connection openConnection(Config cfg) throws SQLException {
        Properties props = new Properties();
        props.setProperty("user", cfg.dbUser);
        props.setProperty("password", cfg.dbPassword);
        props.setProperty("tcpKeepAlive", "true");
        props.setProperty("connectTimeout", "30");      // seconds
        props.setProperty("loginTimeout", "30");        // seconds
        return DriverManager.getConnection(cfg.jdbcUrl, props);
    }

    /** Closes the broken connection and opens a new one; retries for about 5 minutes before giving up. */
    private static Connection reconnect(Config cfg, Connection broken) throws Exception {
        closeQuietly(broken);
        SQLException last = null;
        for (int attempt = 1; attempt <= 20; attempt++) {
            Thread.sleep(15_000L);
            try {
                Connection c = openConnection(cfg);
                log(cfg, "reconnected to the database (attempt " + attempt + ")");
                return c;
            } catch (SQLException e) {
                last = e;
                log(cfg, "reconnect attempt " + attempt + " / 20 failed: " + e.getMessage());
            }
        }
        throw new IllegalStateException("Could not reconnect to the database after 20 attempts", last);
    }

    private static void closeQuietly(Connection c) {
        try { if (c != null) c.close(); } catch (Exception ignore) { }
    }

    /**
     * ifmstp check for records that never reached AEIFSMPF. Returns record_sequence -> reason for the ones to abort:
     * no ifmstp row at all / no ifbscq = 1 row / the ifbscq = 1 row has ifbscc = 'ER'. Records whose ifmstp looks fine
     * are not in the result (they keep being waited for).
     */
    private static Map<Long, String> checkIfmstpForAbort(Connection conn, List<Long> missing) throws SQLException {
        String seqTxt = "TRIM(CAST(" + IfmstpCleanup.COL_SEQ + " AS text))";
        String sql = "SELECT " + IfmstpCleanup.COL_BSCS + ", BOOL_OR(" + seqTxt + " = '1'), " +
                "MAX(CASE WHEN " + seqTxt + " = '1' THEN UPPER(TRIM(CAST(" + IfmstpCleanup.COL_CUR + " AS text))) END) " +
                "FROM " + IfmstpCleanup.TABLE + " WHERE " + IfmstpCleanup.COL_BSCS + " = ANY(?) GROUP BY " + IfmstpCleanup.COL_BSCS;
        Map<Long, Boolean> hasQ1 = new HashMap<>();
        Map<Long, String> cc = new HashMap<>();
        try (PreparedStatement ps = conn.prepareStatement(sql)) {
            ps.setArray(1, conn.createArrayOf("bigint", missing.toArray()));
            try (ResultSet rs = ps.executeQuery()) {
                while (rs.next()) {
                    hasQ1.put(rs.getLong(1), rs.getBoolean(2));
                    cc.put(rs.getLong(1), rs.getString(3));
                }
            }
        }
        Map<Long, String> out = new LinkedHashMap<>();
        for (Long seq : missing) {
            if (!hasQ1.containsKey(seq))               out.put(seq, "no entry for it in ifmstp");
            else if (!hasQ1.get(seq))                  out.put(seq, "ifmstp has no " + IfmstpCleanup.COL_SEQ + " = 1 entry");
            else if ("ER".equals(cc.get(seq)))         out.put(seq, "ifmstp " + IfmstpCleanup.COL_CUR + " = ER for " + IfmstpCleanup.COL_SEQ + " = 1");
        }
        return out;
    }

    /** TestData/AEIFSMPF_Input/aborted_bscs_<ENV>.txt : "record_sequence - reason", one per line. */
    private static void writeAbortedList(Config cfg, Map<Long, String> aborted) {
        try {
            Path dir = Paths.get("TestData", "AEIFSMPF_Input");
            Files.createDirectories(dir);
            Path file = dir.resolve("aborted_bscs_" + cfg.name + ".txt");
            List<String> lines = new ArrayList<>();
            for (Map.Entry<Long, String> e : aborted.entrySet()) lines.add(e.getKey() + " - " + e.getValue());
            Files.write(file, lines, StandardCharsets.UTF_8);
            log(cfg, "aborted records listed in " + file.toAbsolutePath());
        } catch (Exception e) {
            log(cfg, "could not write the aborted list: " + e.getMessage());
        }
    }

    /** Prints why a record sequence is still missing: staging status, ifmstp rows, aeifsmpf rows (text match). */
    private static void diagnose(Config cfg, Connection conn, List<Long> missing) {
        for (Long seq : missing) {
            try {
                try (PreparedStatement ps = conn.prepareStatement(
                        "SELECT status, retry_count FROM tbl_inbound_raw_stg WHERE record_sequence = ?")) {
                    ps.setLong(1, seq);
                    try (ResultSet rs = ps.executeQuery()) {
                        boolean any = false;
                        while (rs.next()) { any = true; log(cfg, seq + " staging: status=" + rs.getString(1) + ", retry_count=" + rs.getInt(2)); }
                        if (!any) log(cfg, seq + " staging: NO ROW");
                    }
                }
                try (PreparedStatement ps = conn.prepareStatement("SELECT COUNT(*) FROM ifmstp WHERE ifbscs = ?")) {
                    ps.setLong(1, seq);
                    try (ResultSet rs = ps.executeQuery()) { rs.next(); log(cfg, seq + " ifmstp rows=" + rs.getLong(1)); }
                }
                try (PreparedStatement ps = conn.prepareStatement(
                        "SELECT COUNT(*) FROM aeifsmpf WHERE TRIM(CAST(ifsmbscs AS text)) = ?")) {
                    ps.setString(1, String.valueOf(seq));
                    try (ResultSet rs = ps.executeQuery()) { rs.next(); log(cfg, seq + " aeifsmpf rows (text match)=" + rs.getLong(1)); }
                }
            } catch (SQLException e) {
                log(cfg, seq + " diagnostics failed: " + e.getMessage());
            }
        }
    }

    /**
     * Writes SELECT * in table column order, header on row 1, to Sheet1.
     * Read_Excel_Test expects B=BSCS, C=segment, E,F,G, H=record - so the table's column order must
     * match your earlier manual exports (a warning is printed if ifsmbscs is not column B).
     * Text is written untrimmed (H must keep its trailing spaces).
     */
    private static int exportAeifsmpf(Config cfg, List<Long> seqs, List<Object[]> preservedRows) throws Exception {
        Files.createDirectories(cfg.exportFile.toAbsolutePath().getParent());
        int rowCount = 0;

        try (Connection conn = openConnection(cfg)) {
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
                        log(cfg, "WARNING: column B of the export is '" + (cols >= 2 ? md.getColumnName(2) : "?")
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
                        log(cfg, "kept " + preservedRows.size() + " existing row(s) from the previous file; file now has " + (r - 1) + " data row(s)");
                    }
                    try (OutputStream out = Files.newOutputStream(cfg.exportFile)) { wb.write(out); }
                    wb.dispose();
                }
            }
            conn.rollback(); // read-only; just closes the cursor transaction
        }
        return rowCount;
    }


    // =====================================================================
    //  existing export file (read once, before anything is changed)
    // =====================================================================
    private static class FileSnapshot {
        final List<Long> rowBscs = new ArrayList<>();
        final List<Object[]> rows = new ArrayList<>();
        final Set<Long> hasRealItem = new HashSet<>();     // requested records with at least one counting segment

        /** every row of the file except those of the given record sequences */
        List<Object[]> rowsExcept(Set<Long> processed) {
            List<Object[]> kept = new ArrayList<>();
            for (int i = 0; i < rows.size(); i++) {
                Long b = rowBscs.get(i);
                if (b == null || !processed.contains(b)) kept.add(rows.get(i));
            }
            return kept;
        }
    }

    /** Reads the export file (read only). Missing file = empty snapshot. Unreadable file (e.g. open in Excel) = stop. */
    private static FileSnapshot readSnapshot(Config cfg, List<Long> wantedSeqs) throws Exception {
        FileSnapshot snap = new FileSnapshot();
        if (!Files.exists(cfg.exportFile)) {
            log(cfg, "export file " + cfg.exportFile.toAbsolutePath() + " does not exist yet");
            return snap;
        }
        Set<Long> wanted = new HashSet<>(wantedSeqs);
        DataFormatter fmt = new DataFormatter();
        try (InputStream is = Files.newInputStream(cfg.exportFile); Workbook wb = WorkbookFactory.create(is)) {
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
                if (bscs != null && wanted.contains(bscs) && !item.isEmpty() && (cfg.ignoreItem == null || !item.equalsIgnoreCase(cfg.ignoreItem))) {
                    snap.hasRealItem.add(bscs);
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
                snap.rowBscs.add(bscs);
                snap.rows.add(vals);
            }
        } catch (java.io.IOException | RuntimeException e) {
            throw new IllegalStateException("Could not read " + cfg.exportFile.toAbsolutePath()
                    + " (is it open in Excel?): " + e.getMessage(), e);
        }
        log(cfg, "export file " + cfg.exportFile.getFileName() + " currently has " + snap.rows.size() + " data row(s)");
        return snap;
    }

    /** Stops early, with a clear message, if the export file cannot be written (typically because it is open in Excel). */
    private static void checkExportFileWritable(Config cfg) {
        try {
            Files.createDirectories(cfg.exportFile.toAbsolutePath().getParent());
            if (Files.exists(cfg.exportFile)) {
                // opens for writing WITHOUT truncating - only proves the file is not locked
                try (java.nio.channels.FileChannel ch = java.nio.channels.FileChannel.open(
                        cfg.exportFile, java.nio.file.StandardOpenOption.WRITE)) { }
            }
        } catch (java.io.IOException e) {
            throw new IllegalStateException("Cannot write " + cfg.exportFile.toAbsolutePath()
                    + " - is it open in Excel? Close it and run again. (" + e.getMessage() + ")", e);
        }
    }

    /** TestData/AEIFSMPF_Input/compare_bscs_<ENV>.txt : one record sequence per line (all requested, skipped ones too). */
    private static void writeCompareList(Config cfg, List<Long> all) throws Exception {
        Path dir = Paths.get("TestData", "AEIFSMPF_Input");
        Files.createDirectories(dir);
        Path file = dir.resolve("compare_bscs_" + cfg.name + ".txt");
        List<String> lines = new ArrayList<>();
        for (Long s : all) lines.add(String.valueOf(s));
        Files.write(file, lines, StandardCharsets.UTF_8);
        log(cfg, "wrote " + all.size() + " record sequence(s) to " + file.toAbsolutePath() + " (used by Read_Excel_Test)");
    }

    // ---------------- helpers ----------------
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

    private static void checkSet(String value, String what) {
        if (value == null || value.isEmpty() || value.startsWith("<"))
            throw new IllegalStateException(what + " has not been filled in (see the PASSWORDS block of the launcher)");
    }

    private static void log(Config cfg, String msg)    { System.out.println("[" + cfg.name + "] " + msg); }
    private static void banner(Config cfg, String msg) { System.out.println("[" + cfg.name + "] ===== " + msg + " ====="); }
}
