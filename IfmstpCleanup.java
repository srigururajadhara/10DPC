package Parser_changes;

import java.sql.*;
import java.util.*;
import java.util.concurrent.*;

/**
 * IfmstpCleanup
 * ---------------------------------------------------------------------
 * Reusable steps (used by AeifsmpfRegressionRunner, or run stand-alone via main):
 *   cleanIfmstp()   : UPDATE ifmstp SET ifbscc = ifbsco ... then keep ONE row per
 *                     (ifbscs, ifbscq) and delete the other duplicates.
 *   insertStaging() : INSERT one tbl_inbound_raw_stg row per record_sequence with a new unique_id.
 *
 * Stand-alone main(): QA + UAT in parallel, one transaction each, DRY_RUN = rollback.
 * VERIFY: COL_SEQ (you wrote both "ifbscq" and "ifbsc1"), KEEP_ORDER_BY.
 * ---------------------------------------------------------------------
 */
public class IfmstpCleanup {

    private static final List<Long> RECORD_SEQUENCES = Arrays.asList(10983423L);
    private static final boolean DRY_RUN = true;

    static final String TABLE    = "public.ifmstp";
    static final String COL_BSCS = "ifbscs";
    static final String COL_SEQ  = "ifbscq";   // <-- verify
    static final String COL_CUR  = "ifbscc";
    static final String COL_ORIG = "ifbsco";

    /** First row in this order is KEPT, the others deleted. ctid DESC = physically newest row. */
    static final String KEEP_ORDER_BY = "ctid DESC";

    static final String STG_SOURCE  = "SAB";
    static final String STG_COUNTRY = "7";
    static final String STG_DEVICE  = "RSQVZFTFBPUlQuSU5QVVQuQU1PUw==";
    static final String STG_STATUS  = "NM";
    static final String STG_USER    = "dlq-sabre-int";

    /** @return {rows updated, duplicate rows deleted} */
    static int[] cleanIfmstp(Connection conn, List<Long> sequences) throws SQLException {
        Array seqArray = conn.createArrayOf("bigint", sequences.toArray());
        int updated, deleted;
        try (PreparedStatement ps = conn.prepareStatement(
                "UPDATE " + TABLE + " SET " + COL_CUR + " = " + COL_ORIG + " WHERE " + COL_BSCS + " = ANY(?)")) {
            ps.setArray(1, seqArray);
            updated = ps.executeUpdate();
        }
        String dedupe = "DELETE FROM " + TABLE + " WHERE ctid IN (" +
                " SELECT ctid FROM (" +
                "  SELECT ctid, ROW_NUMBER() OVER (PARTITION BY " + COL_BSCS + ", " + COL_SEQ +
                "         ORDER BY " + KEEP_ORDER_BY + ") AS rn" +
                "  FROM " + TABLE + " WHERE " + COL_BSCS + " = ANY(?)" +
                " ) t WHERE t.rn > 1)";
        try (PreparedStatement ps = conn.prepareStatement(dedupe)) {
            ps.setArray(1, seqArray);
            deleted = ps.executeUpdate();
        }
        return new int[]{updated, deleted};
    }

    /** Removes ALL existing tbl_inbound_raw_stg rows of these record sequences. @return rows deleted */
    static int deleteStaging(Connection conn, List<Long> sequences) throws SQLException {
        try (PreparedStatement ps = conn.prepareStatement(
                "DELETE FROM public.tbl_inbound_raw_stg WHERE record_sequence = ANY(?)")) {
            ps.setArray(1, conn.createArrayOf("bigint", sequences.toArray()));
            return ps.executeUpdate();
        }
    }

    /** Fails (-> caller rolls back) unless every record_sequence has exactly ONE tbl_inbound_raw_stg row. */
    static void verifyOneStagingRowEach(Connection conn, List<Long> sequences) throws SQLException {
        Map<Long, Integer> counts = new HashMap<>();
        try (PreparedStatement ps = conn.prepareStatement(
                "SELECT record_sequence, COUNT(*) FROM public.tbl_inbound_raw_stg " +
                "WHERE record_sequence = ANY(?) GROUP BY record_sequence")) {
            ps.setArray(1, conn.createArrayOf("bigint", sequences.toArray()));
            try (ResultSet rs = ps.executeQuery()) {
                while (rs.next()) counts.put(rs.getLong(1), rs.getInt(2));
            }
        }
        List<String> bad = new ArrayList<>();
        for (Long seq : sequences) {
            int n = counts.getOrDefault(seq, 0);
            if (n != 1) bad.add(seq + " (" + n + " rows)");
        }
        if (!bad.isEmpty()) throw new IllegalStateException("tbl_inbound_raw_stg must have exactly 1 row per record_sequence, found: " + bad);
    }

    /** Inserts one staging row per record_sequence with the default (Sabre, country 7) values. */
    static Map<Long, String> insertStaging(Connection conn, List<Long> sequences) throws SQLException {
        return insertStaging(conn, sequences, StagingProfile.SABRE_DEFAULT);
    }

    /** Inserts one staging row per record_sequence; source / country / device / created_user come from the profile. @return record_sequence -> generated unique_id */
    static Map<Long, String> insertStaging(Connection conn, List<Long> sequences, StagingProfile p) throws SQLException {
        Map<Long, String> ids = new LinkedHashMap<>();
        String insert = "INSERT INTO public.tbl_inbound_raw_stg(" +
                "unique_id, source, country, device, pseudo_city_code, bucket_key, bucket_name, " +
                "status, retry_count, record_sequence, created_user) " +
                "VALUES (?, ?, ?, ?, '', '', '', ?, 0, ?, ?)";
        try (PreparedStatement ps = conn.prepareStatement(insert)) {
            for (Long seq : sequences) {
                String id = UUID.randomUUID().toString();
                ids.put(seq, id);
                ps.setString(1, id);
                ps.setString(2, p.source);
                ps.setString(3, p.country);
                ps.setString(4, p.device);
                ps.setString(5, p.status);
                ps.setLong(6, seq);
                ps.setString(7, p.createdUser);
                ps.addBatch();
            }
            ps.executeBatch();
        }
        return ids;
    }

    // ------------------------- stand-alone mode -------------------------
    public static void main(String[] args) throws Exception {
        Class.forName("org.postgresql.Driver");
        List<Long> seqs = new ArrayList<>(new LinkedHashSet<>(RECORD_SEQUENCES));
        ExecutorService pool = Executors.newFixedThreadPool(AeifsmpfRegressionRunner.ENVS.size());
        Map<String, Future<String>> futures = new LinkedHashMap<>();
        for (AeifsmpfRegressionRunner.Env env : AeifsmpfRegressionRunner.ENVS) {
            futures.put(env.name, pool.submit(() -> {
                try (Connection conn = DriverManager.getConnection(env.jdbcUrl, env.dbUser, env.dbPassword())) {
                    conn.setAutoCommit(false);
                    try {
                        int[] c = cleanIfmstp(conn, seqs);
                        deleteStaging(conn, seqs);
                        insertStaging(conn, seqs);
                        verifyOneStagingRowEach(conn, seqs);
                        if (DRY_RUN) conn.rollback(); else conn.commit();
                        return "updated=" + c[0] + " duplicatesDeleted=" + c[1] + " stgInserted=" + seqs.size();
                    } catch (Exception e) { conn.rollback(); throw e; }
                }
            }));
        }
        pool.shutdown();
        for (Map.Entry<String, Future<String>> e : futures.entrySet()) {
            try { System.out.println("[" + e.getKey() + "] " + (DRY_RUN ? "(dry run) " : "") + e.getValue().get()); }
            catch (ExecutionException ex) { System.err.println("[" + e.getKey() + "] FAILED: " + ex.getCause()); }
        }
    }
}
