package Parser_changes;

import java.nio.file.Path;
import java.nio.file.Paths;
import java.util.Arrays;
import java.util.List;

/**
 * DevPrepAndPush  -  RUN THIS FOR DEV
 * ---------------------------------------------------------------------
 * DEV only:  1) clean up ifmstp  2) clean up tbl_inbound_raw_stg  3) delete from all DB tables  4) push to RabbitMQ.
 * 5) capture AEIFSMPF - ONLY if CAPTURE_AEIFSMPF = true (see below).
 * Record sequences: read from TestData/AEIFSMPF_Input/SMIRbscs.csv (see READ_FROM_CSV).
 * The comparison tool is never run from here - run it yourself afterwards.
 *
 * DEV RabbitMQ:  vhost Amos-GBT-Dev-UAT  /  queue TRANGALNEW  (the NEW GAL parser queue).
 *   NOTE: pushing straight into TRANGALNEW always uses the NEW parser - the cutover table (tbl_client_cutover_config)
 *   is NOT consulted. The cutover routing is tested through the API instead (DevCutoverTest).
 * ---------------------------------------------------------------------
 */
public class DevPrepAndPush {

    // ---------------- WHICH tbl_inbound_raw_stg ROW IS INSERTED ----------------
    /** Where the records come from: SAB = Sabre, GAL = Galileo, AMA = Amadeus. Decides source / device / created_user of the staging insert. */
    private static final String SOURCE  = "SAB";
    /** Country code of the staging row: SAB / GAL = "7";  AMA = "M" or "B" (no default for AMA). */
    private static final String COUNTRY = "7";

    // ---------------- INPUT ----------------
    /**
     * true  = the record sequences are read from SMIRbscs.csv (one per line) - nothing to edit in this file.
     * false = the list below is used instead.
     */
    private static final boolean READ_FROM_CSV = true;
    private static final Path SMIR_BSCS_CSV = Paths.get("TestData", "AEIFSMPF_Input", "SMIRbscs.csv");

    /** Used only when READ_FROM_CSV = false. */
    private static final List<Long> RECORD_SEQUENCES = Arrays.asList(
            4518574L // , add more
    );

    /**
     * THE FLAG.
     *   false = clean up (ifmstp, raw stg, DB tables) and push through RabbitMQ, then STOP. AEIFSMPF is NOT captured.
     *   true  = the full process: the same clean up + push, and then also capture AEIFSMPF (wait until every
     *           record is completely written, then export to AEIFSMPF_Dev.xlsx). In DEV the WHOLE file is ERASED and
     *           rewritten with the records of this run - nothing is skipped and nothing is kept from the old file.
     */
    private static final boolean CAPTURE_AEIFSMPF = false;

    /**
     * true  = clean up + push (steps 1-4) - the normal run.
     * false = do NOT clean up and do NOT push anything; only capture AEIFSMPF (needs CAPTURE_AEIFSMPF = true).
     */
    private static final boolean CLEANUP_AND_PUSH = true;

    /** true = run steps 1-3 then ROLL BACK; nothing is pushed. */
    private static final boolean DRY_RUN = false;     // <-- first run as a dry run, then set to false

    // ============ USER / PASSWORDS - UPDATE THESE ============
    private static final String DB_USER         = "amos_egenciauser";
    private static final String DB_PASSWORD     = "Amoseg#654@";
    private static final String RABBIT_USER     = "amosgbtuser";                 // same broker as QA / UAT - confirm it may use the Amos-GBT-Dev-UAT vhost
    private static final String RABBIT_PASSWORD = "amosgbtuser";
    // ========================================================

    public static void main(String[] args) throws Exception {
        for (String[] kv : new String[][]{{"DB user", DB_USER}, {"DB password", DB_PASSWORD}, {"RabbitMQ user", RABBIT_USER}, {"RabbitMQ password", RABBIT_PASSWORD}})
            if (kv[1].isEmpty() || kv[1].startsWith("<"))
                throw new IllegalStateException("DEV " + kv[0] + " has not been filled in (see the USER / PASSWORDS block of DevPrepAndPush)");

        EnvPrepAndPush.Config cfg = new EnvPrepAndPush.Config(
                "DEV",
                "jdbc:postgresql://pgsql14-amos-dev-02-use1.cluster-cz2j3q5zyswy.us-east-1.rds.amazonaws.com:8715/amos_gbt",
                DB_USER, DB_PASSWORD,
                "https://b-baa48ce3-8b45-457e-b4d1-46b851d6b1f9.mq.us-east-1.amazonaws.com",
                "Amos-GBT-Dev-UAT", "amq.default", "SABPARSERQ",
                RABBIT_USER, RABBIT_PASSWORD,
                Paths.get("TestData", "AEIFSMPF_Input", "AEIFSMPF_Dev.xlsx"),
                false, null, StagingProfile.of(SOURCE, COUNTRY));   // DEV never skips "already captured" records - everything you list is processed
        List<Long> recordSequences = READ_FROM_CSV ? RecordSequenceCsv.read(SMIR_BSCS_CSV) : RECORD_SEQUENCES;
        EnvPrepAndPush.run(cfg, recordSequences, DRY_RUN, CAPTURE_AEIFSMPF, CLEANUP_AND_PUSH);
    }
}
