package Parser_changes;

/**
 * StagingProfile
 * ---------------------------------------------------------------------
 * The values of the tbl_inbound_raw_stg row that is inserted for every record_sequence.
 * They depend on the SOURCE (which GDS the record came from) and the COUNTRY code:
 *
 *   SAB  Sabre      country "7"        device RSQVZFTFBPUlQuSU5QVVQuQU1PUw==   created_user dlq-sabre-int
 *   GAL  Galileo    country "7"        device c=                               created_user dlq-tvlprt-int
 *   AMA  Amadeus    country "M" or "B" device 5834df57                         created_user amadeus-mq-receiver
 *
 * Always the same: pseudo_city_code = '', bucket_key = '', bucket_name = '', status = 'NM', retry_count = 0.
 * Set SOURCE / COUNTRY at the top of QaPrepAndPush / UatPrepAndPush / DevPrepAndPush.
 * ---------------------------------------------------------------------
 */
public final class StagingProfile {

    public final String source;
    public final String country;
    public final String device;
    public final String status;
    public final String createdUser;

    private StagingProfile(String source, String country, String device, String createdUser) {
        this.source = source;
        this.country = country;
        this.device = device;
        this.status = "NM";
        this.createdUser = createdUser;
    }

    /** Sabre with country 7 - what the tools always used before SOURCE / COUNTRY existed. */
    public static final StagingProfile SABRE_DEFAULT = of("SAB", "7");

    /**
     * @param source  SAB, GAL or AMA (case does not matter)
     * @param country the country code; blank = the default of the source (SAB / GAL: "7"). AMA has no default - give M or B.
     */
    public static StagingProfile of(String source, String country) {
        String s = source == null ? "" : source.trim().toUpperCase();
        String c = country == null ? "" : country.trim();
        switch (s) {
            case "SAB":
                return new StagingProfile("SAB", c.isEmpty() ? "7" : c, "RSQVZFTFBPUlQuSU5QVVQuQU1PUw==", "dlq-sabre-int");
            case "GAL":
                return new StagingProfile("GAL", c.isEmpty() ? "7" : c, "c=", "dlq-tvlprt-int");
            case "AMA":
                if (c.isEmpty()) {
                    throw new IllegalArgumentException("SOURCE AMA (Amadeus) needs a COUNTRY code - M or B");
                }
                // the sample inserts show device '5834df57' (once with 2 trailing spaces, once without): the trimmed value is used
                return new StagingProfile("AMA", c, "5834df57", "amadeus-mq-receiver");
            default:
                throw new IllegalArgumentException("Unknown SOURCE '" + source + "' - use SAB (Sabre), GAL (Galileo) or AMA (Amadeus)");
        }
    }

    @Override
    public String toString() {
        return "source=" + source + ", country=" + country + ", device=" + device + ", created_user=" + createdUser;
    }
}
