package Parser_changes;

import java.nio.file.Path;
import java.nio.file.Paths;
import java.util.Arrays;
import java.util.List;

/**
 * QaPrepAndPush  -  RUN THIS FOR QA
 * ---------------------------------------------------------------------
 * QA only:  1) clean up ifmstp  2) clean up tbl_inbound_raw_stg  3) delete from all DB tables  4) push to RabbitMQ.
 * 5) capture AEIFSMPF - ONLY if CAPTURE_AEIFSMPF = true (see below).
 * Record sequences: read from TestData/AEIFSMPF_Input/SMIRbscs.csv (see READ_FROM_CSV).
 * The comparison tool is never run from here - run it yourself afterwards.
 * ---------------------------------------------------------------------
 */
public class QaPrepAndPush {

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
            4518574L,
            15780829L,
            15832924L,
            15838829L,
            15843081L,
            15854447L,
            15899672L,
            15316946L,
            13579973L,
            13657686L,
            17068268L,
            18418953L,
            274394266L,
            10983423L,
            16571348L,
            18848846L,
            18721724L,
            11152984L,
            17681306L,
            267450658L,
            11749894L,
            11711481L,
            11841350L,
            12221280L,
            11894611L,
            12481424L,
            12362322L,
            12292651L,
            11836768L,
            12542443L,
            12362336L,
            12221295L,
            12481647L,
            12483239L,
            15033525L,
            19117853L // , add more
    );

    /**
     * THE FLAG.
     *   false = clean up (ifmstp, raw stg, DB tables) and push through RabbitMQ, then STOP. AEIFSMPF is NOT captured.
     *   true  = the full process: the same clean up + push, and then also capture AEIFSMPF (wait until every
     *           record is completely written, then export to AEIFSMPF_QA.xlsx). In QA the WHOLE file is ERASED and
     *           rewritten with the records of this run - nothing is skipped and nothing is kept from the old file.
     */
    private static final boolean CAPTURE_AEIFSMPF = false;

    /**
     * true  = clean up + push (steps 1-4) - the normal run.
     * false = do NOT clean up and do NOT push anything; only capture AEIFSMPF (needs CAPTURE_AEIFSMPF = true).
     */
    private static final boolean CLEANUP_AND_PUSH = true;

    /** true = run steps 1-3 then ROLL BACK; nothing is pushed. */
    private static final boolean DRY_RUN = false;

    // ============ PASSWORDS - UPDATE THESE ============
    private static final String DB_PASSWORD     = "Gbt@rw123";
    private static final String RABBIT_PASSWORD = "amosgbtuser";
    // ==================================================

    public static void main(String[] args) throws Exception {
        EnvPrepAndPush.Config cfg = new EnvPrepAndPush.Config(
                "QA",
                "jdbc:postgresql://pgsql14-amos-qa-01-use1.cluster-cy9gxelbnudo.us-east-1.rds.amazonaws.com:8715/amos_gbt",
                "amos_gbt_rw_user", DB_PASSWORD,
                "https://b-baa48ce3-8b45-457e-b4d1-46b851d6b1f9.mq.us-east-1.amazonaws.com",
                "Amos-GBT-QA", "amq.default", "SABPARSERQ",
                "amosgbtuser", RABBIT_PASSWORD,
                Paths.get("TestData", "AEIFSMPF_Input", "AEIFSMPF_QA.xlsx"),
                false, null, StagingProfile.of(SOURCE, COUNTRY));   // QA never skips "already captured" records - everything you list is processed
        List<Long> recordSequences = READ_FROM_CSV ? RecordSequenceCsv.read(SMIR_BSCS_CSV) : RECORD_SEQUENCES;
        EnvPrepAndPush.run(cfg, recordSequences, DRY_RUN, CAPTURE_AEIFSMPF, CLEANUP_AND_PUSH);
    }
}
