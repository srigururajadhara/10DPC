package Parser_changes;

import org.apache.poi.ss.usermodel.*;
import org.apache.poi.openxml4j.util.ZipSecureFile;
import org.apache.poi.util.IOUtils;
import org.testng.annotations.AfterSuite;
import org.testng.annotations.DataProvider;
import org.testng.annotations.Test;

import java.io.*;
import java.nio.file.Files;
import java.util.*;
import java.util.stream.Collectors;

// Keys (field names) that should NOT go into "Differences".
// They will be written into the "Ignorables" column instead.
// IMPORTANT: Put the key text EXACTLY as it appears in your Excel field column (Column C).
public class Read_Excel_Test {

    /**
     * The AEIFSMPF_QA / AEIFSMPF_Prod workbooks can hold a single sheet of 100+ MB of XML (thousands of records).
     * POI refuses a record bigger than 100,000,000 bytes unless this limit is raised.
     * NOTE: such a file needs a big heap - run with  -Xmx6g  (Run > Edit Configurations > VM options).
     */
    static {
        IOUtils.setByteArrayMaxOverride(1_500_000_000);
        ZipSecureFile.setMinInflateRatio(0.001);
    }

    private static final Set<String> IGNORABLE_FIELDS = new HashSet<>(Arrays.asList(
            "Invoice Number                                  "
    ));

    // source -> bValue -> baseSheetName -> compositeKey -> effectiveSheetName
    private final java.util.concurrent.ConcurrentHashMap<String,
            java.util.concurrent.ConcurrentHashMap<Integer,
                    java.util.concurrent.ConcurrentHashMap<String, java.util.concurrent.ConcurrentHashMap<String, String>>>> sheetRouting
            = new java.util.concurrent.ConcurrentHashMap<>();

    // Open Mapping_file workbooks, one per BSCS running in parallel; reused across BSCS
    private final java.util.concurrent.ConcurrentLinkedQueue<SMIR_Extract.InMemoryExtractor> extractorPool =
            new java.util.concurrent.ConcurrentLinkedQueue<>();
    private byte[] templateBytes;

    // Comparison result per BSCS; the report is written once, in DataProvider order, after the suite
    private final java.util.concurrent.ConcurrentHashMap<Integer, Comparison_Excel.CompareResult> results =
            new java.util.concurrent.ConcurrentHashMap<>();
    private volatile List<Integer> bscsOrder = List.of();
    private final java.util.concurrent.atomic.AtomicInteger completed = new java.util.concurrent.atomic.AtomicInteger();

    static String compositeKey(int e, int f, int g) {
        return e + "|" + f + "|" + g;
    }

    static String sanitizeSheetName(String s) {
        String n = (s == null || s.isBlank()) ? "BLANK" : s.trim();
        n = n.replaceAll("[\\\\/?*\\[\\]:]", "_");
        return (n.length() > 31) ? n.substring(0, 31) : n;
    }

    /** first unique key => cValue, next => cValue2, cValue3... */
    String getOrCreateEffectiveSheetName(String source, int bValue, String cValue, int e, int f, int g) {
        String base = sanitizeSheetName(cValue);
        String key = compositeKey(e, f, g);

        var perSource = sheetRouting.computeIfAbsent(source, k -> new java.util.concurrent.ConcurrentHashMap<>());
        var perB = perSource.computeIfAbsent(bValue, k -> new java.util.concurrent.ConcurrentHashMap<>());
        var perC = perB.computeIfAbsent(base, k -> new java.util.concurrent.ConcurrentHashMap<>());

        String existing = perC.get(key);
        if (existing != null) return existing;

        int count = perC.size() + 1; // 1 => base, 2 => base_2...
        String effective = (count == 1) ? base : sanitizeSheetName(base + "_" + count);

        perC.put(key, effective);
        return effective;
    }

    String getOrCreateTicketSheetName(String source, int bValue, String gValue) {
        String g = gValue == null ? "" : gValue.trim();

        String baseSheet;
        if ("1".equals(g)) {
            baseSheet = "Ticket1";
        } else if ("2".equals(g)) {
            baseSheet = "Ticket2";
        } else {
            throw new IllegalArgumentException("Unexpected TICKET sequence in G column: " + gValue);
        }

        var perSource = sheetRouting.computeIfAbsent(source, k -> new java.util.concurrent.ConcurrentHashMap<>());
        var perB = perSource.computeIfAbsent(bValue, k -> new java.util.concurrent.ConcurrentHashMap<>());
        var perC = perB.computeIfAbsent(baseSheet, k -> new java.util.concurrent.ConcurrentHashMap<>());

        String occurrenceKey;
        if ("1".equals(g)) {
            occurrenceKey = "occ_" + (perC.size() + 1);
            String effective = (perC.isEmpty())
                    ? baseSheet
                    : sanitizeSheetName(baseSheet + "_" + (perC.size() + 1));
            perC.put(occurrenceKey, effective);
            return effective;
        } else {
            int currentOccurrence = Math.max(1, perC.size());
            return (currentOccurrence == 1)
                    ? baseSheet
                    : sanitizeSheetName(baseSheet + "_" + currentOccurrence);
        }
    }

    // What happened to every segment type, printed once at the end (helps to see why a type "is not printed"):
    //   compared  = segment type parsed and compared (counted per side),
    //   skipped   = segment type found in the files but NOT in the list of compared types,
    //   zeroField = compared types whose parsing produced no Field_Name/Value rows at all.
    private static final java.util.concurrent.ConcurrentHashMap<String, java.util.concurrent.atomic.AtomicInteger> STAT_COMPARED =
            new java.util.concurrent.ConcurrentHashMap<>();
    private static final java.util.concurrent.ConcurrentHashMap<String, java.util.concurrent.atomic.AtomicInteger> STAT_SKIPPED =
            new java.util.concurrent.ConcurrentHashMap<>();
    private static final java.util.concurrent.ConcurrentHashMap<String, java.util.concurrent.atomic.AtomicInteger> STAT_ZERO_FIELDS =
            new java.util.concurrent.ConcurrentHashMap<>();

    private static void count(java.util.concurrent.ConcurrentHashMap<String, java.util.concurrent.atomic.AtomicInteger> map, String key) {
        map.computeIfAbsent(key, k -> new java.util.concurrent.atomic.AtomicInteger()).incrementAndGet();
    }

    private static final String DRIVER_SHEET = "Sheet1";

    // Your two input files (each has B,C,E,F,G,H)
    private static final String INPUT1 = "TestData\\AEIFSMPF_Input\\AEIFSMPF_QA.xlsx";
    private static final String INPUT2 = "TestData\\AEIFSMPF_Input\\AEIFSMPF_Prod.xlsx";

    private static final String SAMPLE_B_PATH = "TestData\\AEIFSMPF_Input\\Mapping_file.xlsx"; // <-- your template B file path
    private static final String OUT_DIR = "resources_parser_output\\";

    public static class Entry {
        public final int excelRowNumber; // 1-based
        public final int bValue;
        public final String cValue;
        public final String eValue;
        public final String fValue;
        public final String gValue;
        public final String hValue;
        public final SMIR_Extract.TypedValue hRaw; // column H as stored (untrimmed); null when the cell is empty

        public Entry(int excelRowNumber,
                     int bValue,
                     String cValue,
                     String eValue,
                     String fValue,
                     String gValue,
                     String hValue,
                     SMIR_Extract.TypedValue hRaw) {
            this.excelRowNumber = excelRowNumber;
            this.bValue = bValue;
            this.cValue = cValue;
            this.eValue = eValue;
            this.fValue = fValue;
            this.gValue = gValue;
            this.hValue = hValue;
            this.hRaw = hRaw;
        }
    }

    /** If non-null, only these BSCS are compared (set by AeifsmpfRegressionRunner); null = every BSCS in the files. */
    static volatile Set<Long> ONLY_BSCS = null;

    // =====================================================================
    //  TYPE THE RECORD SEQUENCES TO COMPARE HERE (one per line, with L, comma after each except the last).
    //  Only these are compared. Leave it EMPTY to fall back to compare_bscs_QA.txt / compare_bscs_UAT.txt,
    //  or (if those do not exist either) to every BSCS found in the two AEIFSMPF files.
    // =====================================================================
    private static final List<Long> COMPARE_ONLY = Arrays.asList(
            // 22154493L,
            // 22155492L
    );

    /** true (default) = compare exactly the BSCS in SMIRbscs.csv, the same file the prep-and-push launchers read. false / file missing = compare_bscs_*.txt as before. */
    private static final boolean COMPARE_FROM_SMIR_CSV = true;
    private static final java.nio.file.Path SMIR_BSCS_CSV = java.nio.file.Paths.get("TestData", "AEIFSMPF_Input", "SMIRbscs.csv");

    /** Which list to use: the runner's ONLY_BSCS, else COMPARE_ONLY, else the compare_bscs_*.txt files, else null (= all). */
    private static Set<Long> resolveOnlyBscs() {
        if (ONLY_BSCS != null) return ONLY_BSCS;
        if (!COMPARE_ONLY.isEmpty()) {
            System.out.println("Using the " + COMPARE_ONLY.size() + " record sequence(s) typed into COMPARE_ONLY");
            return new LinkedHashSet<Long>(COMPARE_ONLY);
        }
        // Same list the QaPrepAndPush / UatPrepAndPush / DevPrepAndPush launchers use: exactly these BSCS are compared
        if (COMPARE_FROM_SMIR_CSV && java.nio.file.Files.exists(SMIR_BSCS_CSV)) {
            Set<Long> fromCsv = new LinkedHashSet<>(RecordSequenceCsv.read(SMIR_BSCS_CSV));
            System.out.println("Comparing exactly the " + fromCsv.size() + " record sequence(s) of " + SMIR_BSCS_CSV);
            return fromCsv;
        }
        return loadCompareListsFromFiles();
    }

    /** false (default) = compare every BSCS of compare_bscs_QA.txt; true = only those that are also in compare_bscs_UAT.txt. */
    private static final boolean COMPARE_ONLY_BSCS_IN_BOTH = false;

    /**
     * When Read_Excel_Test is run by hand (ONLY_BSCS == null) it compares only the record sequences that were
     * given to QaPrepAndPush / UatPrepAndPush: TestData/AEIFSMPF_Input/compare_bscs_QA.txt and compare_bscs_UAT.txt.
     * Both files present -> the record sequences in BOTH; one file -> that list; none -> every BSCS in the two files.
     */
    private static Set<Long> loadCompareListsFromFiles() {
        Set<Long> qa = readCompareList("QA");
        Set<Long> uat = readCompareList("UAT");
        if (qa == null && uat == null) {
            System.out.println("No compare_bscs_QA.txt / compare_bscs_UAT.txt found - comparing EVERY BSCS in both files");
            return null;
        }
        if (qa != null && uat != null) {
            // Every BSCS requested for QA is compared, whatever the UAT list holds (a BSCS missing on the UAT side
            // is reported as "present in QA but missing in PROD"). Set COMPARE_ONLY_BSCS_IN_BOTH = true for the old behaviour.
            if (COMPARE_ONLY_BSCS_IN_BOTH) {
                Set<Long> both = new LinkedHashSet<>(qa);
                both.retainAll(uat);
                System.out.println("QA list: " + qa.size() + ", UAT list: " + uat.size() + " -> comparing the " + both.size() + " record sequence(s) in both");
                return both;
            }
            int notInUat = 0;
            for (Long q : qa) if (!uat.contains(q)) notInUat++;
            System.out.println("QA list: " + qa.size() + ", UAT list: " + uat.size() + " -> comparing ALL " + qa.size()
                    + " QA record sequence(s) (" + notInUat + " of them not in the UAT list)");
            return new LinkedHashSet<>(qa);
        }
        Set<Long> one = (qa != null) ? qa : uat;
        System.out.println("Only the " + (qa != null ? "QA" : "UAT") + " list was found -> comparing its " + one.size() + " record sequence(s)");
        return one;
    }

    private static Set<Long> readCompareList(String env) {
        java.nio.file.Path f = java.nio.file.Paths.get("TestData", "AEIFSMPF_Input", "compare_bscs_" + env + ".txt");
        if (!Files.exists(f)) return null;
        try {
            Set<Long> out = new LinkedHashSet<>();
            for (String line : Files.readAllLines(f, java.nio.charset.StandardCharsets.UTF_8)) {
                String t = line.trim();
                if (!t.isEmpty()) out.add(Long.parseLong(t));
            }
            return out;
        } catch (Exception e) {
            throw new RuntimeException("Could not read " + f.toAbsolutePath() + ": " + e.getMessage(), e);
        }
    }

    // DataProvider returns: bValue, rowsFromInput1ForB, rowsFromInput2ForB
    @DataProvider(name = "bGroups", parallel = true)
    public Object[][] bGroups() {
        try {
            System.out.println("INPUT1 = " + INPUT1);
            System.out.println("INPUT2 = " + INPUT2);

            List<Entry> in1 = readEntries(INPUT1, DRIVER_SHEET);
            List<Entry> in2 = readEntries(INPUT2, DRIVER_SHEET);

            System.out.println("Rows read from QA: " + in1.size());
            System.out.println("Rows read from Prod: " + in2.size());

            Map<Integer, List<Entry>> g1 = groupByB(in1);
            Map<Integer, List<Entry>> g2 = groupByB(in2);

            Set<Integer> allB = new LinkedHashSet<>();
            allB.addAll(g1.keySet());
            allB.addAll(g2.keySet());

            final Set<Long> onlyBscs = resolveOnlyBscs();
            if (onlyBscs != null) {
                Set<Long> presentInFiles = new HashSet<>();
                for (Object o : allB) presentInFiles.add(((Number) o).longValue());
                List<Long> notInFiles = new ArrayList<>();
                for (Long want : onlyBscs) if (!presentInFiles.contains(want)) notInFiles.add(want);
                if (!notInFiles.isEmpty())
                    System.out.println("WARNING: no rows in either AEIFSMPF file for " + notInFiles.size() + " requested BSCS: " + notInFiles);
                allB.removeIf(b -> !onlyBscs.contains(((Number) b).longValue()));
                System.out.println("Comparison restricted to the " + onlyBscs.size() + " requested BSCS");
            }
            System.out.println("Unique BSCS values total: " + allB.size());
            System.out.println("B values: " + allB);

            if (allB.isEmpty()) {
                throw new RuntimeException("No B values found in either input file (DataProvider returned empty).");
            }
            bscsOrder = List.copyOf(allB);

            Object[][] data = new Object[allB.size()][3];
            int i = 0;
            for (Integer b : allB) {
                data[i][0] = b;
                data[i][1] = g1.getOrDefault(b, List.of());
                data[i][2] = g2.getOrDefault(b, List.of());
                i++;
            }
            return data;

        } catch (Exception ex) {
            ex.printStackTrace();
            throw new RuntimeException(ex);
        }
    }

    /**
     * true  = QA and PROD records of the same type (AIR, HOTEL, CAR, TOUR, REMARK, TICKET, ...) are paired by
     *         content, so a record that sits at a different position / sequence on the other side is still
     *         compared with its own counterpart (no more mirror-image false differences).
     * false = old behaviour: records are paired purely by sheet name (file order / ifhmseqn).
     */
    private static final boolean PAIR_RECORDS_BY_CONTENT = true;

    @Test(dataProvider = "bGroups")
    public void record_Sequence(int bValue, List<Entry> rows1, List<Entry> rows2) throws Exception {
        long start = System.currentTimeMillis();

        SMIR_Extract.InMemoryExtractor extractor = borrowExtractor();
        try {
            // Parse every QA and PROD record for this B
            List<ParsedRecord> qaRecords = parseRecordsForB("QA", rows1, extractor);
            List<ParsedRecord> prodRecords = parseRecordsForB("PROD", rows2, extractor);

            // Give every record its File C sheet name; paired QA/PROD records get the SAME name
            if (PAIR_RECORDS_BY_CONTENT) {
                prodRecords = pairByContent(qaRecords, prodRecords);
            } else {
                nameInFileOrder(qaRecords);
                nameInFileOrder(prodRecords);
            }

            // Build the QA and PROD segments (what used to be File C) for this B
            List<Comparison_Excel.Segment> qa = toSegments(qaRecords, rows1.isEmpty());
            List<Comparison_Excel.Segment> prod = toSegments(prodRecords, rows2.isEmpty());

            // Compare them; the report itself is written in writeCompareReport()
            results.put(bValue, Comparison_Excel.compareSegments(qa, prod, String.valueOf(bValue)));
        } finally {
            extractorPool.offer(extractor);
        }

        System.out.println("[" + completed.incrementAndGet() + "/" + bscsOrder.size() + "] BSCS " + bValue
                + " compared in " + (System.currentTimeMillis() - start) + " ms");
    }

    /** One parsed record, before / after it gets its File C sheet name (AIR_3, HOTEL, "HOTEL (1)", REMARK_2, ...). */
    static final class ParsedRecord {
        final String recordType;         // Mapping_file sheet that parsed it: AIR, HOTEL, REMARK, PASSENGER1, Ticket2, ...
        final String baseSheet;          // name from the E/F/G routing: AIR_3, REMARK_2, HOTEL, Ticket1_2, ...
        final String psgn;               // ifhmpsgn (E)
        final String seqn;               // ifhmseqn (G)
        final List<String[]> fieldRows;  // Field_Name/Value rows from the Mapping_file sheet
        String sheetName;                // final unique File C sheet name (set by nameInFileOrder / pairByContent)

        ParsedRecord(String recordType, String baseSheet, String psgn, String seqn, List<String[]> fieldRows) {
            this.recordType = recordType;
            this.baseSheet = baseSheet;
            this.psgn = psgn;
            this.seqn = seqn;
            this.fieldRows = (fieldRows == null) ? List.of() : fieldRows;
        }
    }

    /**
     * Row-by-row execution, in memory:
     * for each row in this B-group, the raw record (column H) is written into Z1 of its Mapping_file sheet,
     * the sheet's formulas are evaluated and the resulting Field_Name/Value rows become one record.
     * The record's base sheet name (REMARK, REMARK_2, Ticket1_2, Ticket2, HOTEL, ...) is the same as the one
     * File B / File C used; the final unique name ("Ticket2 (1)", "HOTEL (1)") is given afterwards.
     */
    private List<ParsedRecord> parseRecordsForB(String source,
                                                List<Entry> rowsForB,
                                                SMIR_Extract.InMemoryExtractor extractor) {

        List<ParsedRecord> records = new ArrayList<>();
        if (rowsForB.isEmpty()) return records;

        // Sort each BSCS group by (E = ifhmpsgn, then G = ifhmseqn) so the base names
        // (REMARK, REMARK_2, AIR_3, ...) follow the sequence order on both sides.
        // Records that still end up in a different place on QA and PROD (e.g. every HOTEL is 0/0/0,
        // or an extra AIR segment shifts the numbering) are matched by content in pairByContent().
        rowsForB = rowsForB.stream()
                .sorted(Comparator.comparingInt((Entry e) -> safeParseInt(e.eValue))   // ifhmpsgn
                        .thenComparingInt(e -> safeParseInt(e.gValue)))       // ifhmseqn
                .collect(Collectors.toList());

        for (Entry e : rowsForB) {

            // your condition on C
            if ("CONTROL".equals(e.cValue) || "TOUR".equals(e.cValue) || "AIR".equals(e.cValue) || "REMARK".equals(e.cValue) & !e.hValue.startsWith("000") || "HOTEL".equals(e.cValue)
                    || "CAR".equals(e.cValue) || "PAYMENTS".equals(e.cValue) || "PASSENGER".equals(e.cValue) || "INVOICE".equals(e.cValue) || "HOTEL1".equals(e.cValue) || "EXCHANGE".equals(e.cValue) || "TICKET".equals(e.cValue)
                    || "REFUND".equals(e.cValue) || "RNOTICE".equals(e.cValue) || "RMATCH".equals(e.cValue)
                    || isObFeeSegment(e.cValue)) {   // each one is parsed by the Mapping_file sheet of the same name

                int eVal = safeParseInt(e.eValue);
                int fVal = safeParseInt(e.fValue);
                int gVal = safeParseInt(e.gValue);

                String effectiveSheet;
                String templateSheet; // Mapping_file sheet that parses this record type
                if ("PASSENGER".equals(e.cValue) || "INVOICE".equals(e.cValue)) {
                    String c = e.cValue.concat(e.gValue.toString().trim());
                    effectiveSheet = getOrCreateEffectiveSheetName(source, e.bValue, c, eVal, fVal, gVal);
                    templateSheet = sanitizeSheetName(c);

                } else if ("TICKET".equals(e.cValue)) {
                    effectiveSheet = getOrCreateTicketSheetName(source, e.bValue, e.gValue);
                    templateSheet = "1".equals(e.gValue.trim()) ? "Ticket1" : "Ticket2";

                } else {
                    effectiveSheet = getOrCreateEffectiveSheetName(source, e.bValue, e.cValue, eVal, fVal, gVal);
                    templateSheet = sanitizeSheetName(e.cValue);
                }

                if (e.hRaw == null) {
                    // same failure as the file-based copy of an empty H cell
                    throw new IllegalArgumentException("Source cell not found at row=" + e.excelRowNumber + " col=8");
                }
                List<String[]> fieldRows;
                if (isObFeeSegment(e.cValue)) {
                    try {
                        fieldRows = extractor.extract(templateSheet, e.hRaw);      // the new Mapping_file has OBFEEINFO / OBFEEGST sheets
                    } catch (IllegalArgumentException noSheet) {
                        if (noSheet.getMessage() == null || !noSheet.getMessage().startsWith("Target sheet not found")) throw noSheet;
                        fieldRows = parseObFee(e.cValue, rawText(e));              // older Mapping_file without those sheets
                    }
                } else {
                    fieldRows = extractor.extract(templateSheet, e.hRaw);
                }

                count(STAT_COMPARED, e.cValue + " [" + source + "]");
                if (fieldRows.isEmpty()) count(STAT_ZERO_FIELDS, e.cValue + " [" + source + "]");

                records.add(new ParsedRecord(templateSheet, effectiveSheet,
                        Integer.toString(eVal), String.valueOf(gVal), fieldRows));
            } else {
                count(STAT_SKIPPED, e.cValue + " [" + source + "]");   // not in the list of compared segment types
            }
        }
        return records;
    }

    // =====================================================================
    //  OBFEEINFO / OBFEEGST  (online booking fee + its GST)
    //  FALLBACK ONLY. The current Mapping_file.xlsx has OBFEEINFO and OBFEEGST sheets and those are used.
    //  If an older Mapping_file without them is in TestData/AEIFSMPF_Input, the two types are split here with fixed
    //  positions instead. The layout below was derived from sample records - correct it if you rely on this fallback:
    //
    //    OBFEEINFO  0010010816040895641 QF CREDIT CARD CHARGE       0000000012000AUD
    //               [0-3) [3-6) [6-19) ticket   [20-22) carrier  [23-48) description  [48-61) amount  [61-64) currency
    //    OBFEEGST   UO 000001200
    //               [0-2) tax code   [3-12) amount
    //
    //  An amount is shown with 2 implied decimals (0000000012000 -> 120.00). Any character outside the listed
    //  positions that is not blank is reported as "Unmapped Content", so a difference there is never hidden.
    // =====================================================================
    private static final boolean AMOUNT = true;

    /** {field name, start (inclusive), end (exclusive), AMOUNT or not} */
    private static final Object[][] OBFEEINFO_LAYOUT = {
            {"Passenger Number", 0, 3, false},
            {"Fee Sequence",     3, 6, false},
            {"Ticket Number",    6, 19, false},
            {"Carrier Code",    20, 22, false},
            {"Fee Description", 23, 48, false},
            {"Fee Amount",      48, 61, AMOUNT},
            {"Currency",        61, 64, false}
    };
    private static final Object[][] OBFEEGST_LAYOUT = {
            {"Tax Code",    0, 2, false},
            {"Tax Amount",  3, 12, AMOUNT}
    };

    static boolean isObFeeSegment(String cValue) {
        return "OBFEEINFO".equals(cValue) || "OBFEEGST".equals(cValue);
    }

    /** The record exactly as stored in column H (not trimmed), falling back to the trimmed text. */
    private static String rawText(Entry e) {
        if (e.hRaw != null && e.hRaw.value instanceof String) return (String) e.hRaw.value;
        return e.hValue == null ? "" : e.hValue;
    }

    /** Splits an OBFEEINFO / OBFEEGST record into {Field_Name, Value} rows, the same shape extractor.extract() returns. */
    static List<String[]> parseObFee(String cValue, String text) {
        Object[][] layout = "OBFEEINFO".equals(cValue) ? OBFEEINFO_LAYOUT : OBFEEGST_LAYOUT;
        String s = (text == null) ? "" : text;
        boolean[] covered = new boolean[s.length()];
        List<String[]> rows = new ArrayList<>();

        for (Object[] f : layout) {
            int from = (Integer) f[1];
            int to = (Integer) f[2];
            for (int i = from; i < Math.min(to, s.length()); i++) covered[i] = true;
            String value = (from >= s.length()) ? "" : s.substring(from, Math.min(to, s.length())).trim();
            if ((Boolean) f[3] && value.matches("\\d+")) {
                value = new java.math.BigDecimal(new java.math.BigInteger(value), 2).toPlainString();
            }
            rows.add(new String[]{(String) f[0], value});
        }

        StringBuilder rest = new StringBuilder();
        for (int i = 0; i < s.length(); i++) if (!covered[i]) rest.append(s.charAt(i));
        String leftover = rest.toString().trim();
        if (!leftover.isEmpty()) rows.add(new String[]{"Unmapped Content", leftover});
        return rows;
    }

    /** Old naming: HOTEL, "HOTEL (1)", "HOTEL (2)", ... in list order (Excel sheet names are case-insensitive). */
    static void nameInFileOrder(List<ParsedRecord> records) {
        Set<String> used = new TreeSet<>(String.CASE_INSENSITIVE_ORDER);
        for (ParsedRecord r : records) {
            r.sheetName = SMIR_Extract.makeUniqueSheetName(used::contains, r.baseSheet);
            used.add(r.sheetName);
        }
    }

    /**
     * FIX for false (mirror-image) differences, for EVERY record type.
     *
     * Before: QA and PROD records were paired only by sheet name. When the two sides list the same records in a
     * different order - HOTELs (always E/F/G = 0/0/0), AIR segments shifted by an extra segment, REMARKs, CARs,
     * TOURs, ... - each name held a different record on each side, so the report showed {006 : 002} on one row
     * and the mirror {002 : 006} on the next.
     *
     * Now: within each record type (the Mapping_file sheet: AIR, HOTEL, REMARK, Ticket2, ...) every QA record is
     * paired with the PROD record it is most alike (fewest differing Field_Name/Value rows); when two candidates
     * are equally good, the one with the same base name (= same E/F/G) wins, so normal cases pair exactly as before.
     *  - QA keeps the names it always had (AIR_3, HOTEL, "HOTEL (1)", ...).
     *  - A paired PROD record takes its QA partner's name, so both are compared together. The report still shows
     *    each side's own ifhmpsgn/ifhmseqn, so a pair like QA seqn 3 <-> PROD seqn 4 stays visible.
     *  - Identical records always pair up (0 differences); real differences remain, against the right record.
     *  - A PROD record with no QA partner (PROD has more of that type) gets a name QA does not use, so it is
     *    reported as missing in QA; a QA record with no partner is reported as missing in PROD - as before.
     *
     * Returns the PROD list re-ordered to follow QA (paired records first, then PROD-only records).
     */
    static List<ParsedRecord> pairByContent(List<ParsedRecord> qa, List<ParsedRecord> prod) {
        nameInFileOrder(qa);
        Set<String> used = new TreeSet<>(String.CASE_INSENSITIVE_ORDER);
        for (ParsedRecord r : qa) used.add(r.sheetName);

        int[] prodOfQa = new int[qa.size()];
        int[] qaOfProd = new int[prod.size()];
        Arrays.fill(prodOfQa, -1);
        Arrays.fill(qaOfProd, -1);

        Map<String, List<Integer>> qaByType = positionsByType(qa);
        Map<String, List<Integer>> prodByType = positionsByType(prod);

        for (Map.Entry<String, List<Integer>> type : qaByType.entrySet()) {
            List<Integer> qIdx = type.getValue();
            List<Integer> pIdx = prodByType.get(type.getKey());
            if (pIdx == null) continue; // this record type exists only in QA

            // every (QA, PROD) combination of this type: {differing rows, different base name?, qa, prod}
            List<int[]> candidates = new ArrayList<>(qIdx.size() * pIdx.size());
            for (int i : qIdx) {
                for (int j : pIdx) {
                    int cost = countDifferentRows(qa.get(i).fieldRows, prod.get(j).fieldRows);
                    int otherName = qa.get(i).baseSheet.equalsIgnoreCase(prod.get(j).baseSheet) ? 0 : 1;
                    candidates.add(new int[]{cost, otherName, i, j});
                }
            }
            candidates.sort(Comparator.<int[]>comparingInt(c -> c[0])
                    .thenComparingInt(c -> c[1])
                    .thenComparingInt(c -> c[2])
                    .thenComparingInt(c -> c[3]));

            // cheapest first; each record is used once
            for (int[] c : candidates) {
                if (prodOfQa[c[2]] == -1 && qaOfProd[c[3]] == -1) {
                    prodOfQa[c[2]] = c[3];
                    qaOfProd[c[3]] = c[2];
                }
            }
        }

        // PROD names: partner's QA name, or a fresh name QA does not use
        List<ParsedRecord> ordered = new ArrayList<>(prod.size());
        for (int i = 0; i < qa.size(); i++) {
            if (prodOfQa[i] >= 0) {
                ParsedRecord p = prod.get(prodOfQa[i]);
                p.sheetName = qa.get(i).sheetName;
                ordered.add(p);
            }
        }
        for (int j = 0; j < prod.size(); j++) {
            if (qaOfProd[j] == -1) {
                ParsedRecord p = prod.get(j);
                p.sheetName = SMIR_Extract.makeUniqueSheetName(used::contains, p.baseSheet);
                used.add(p.sheetName);
                ordered.add(p);
            }
        }
        return ordered;
    }

    /** Record type (case-insensitive) -> positions of its records in the list, in list order. */
    private static Map<String, List<Integer>> positionsByType(List<ParsedRecord> records) {
        Map<String, List<Integer>> out = new LinkedHashMap<>();
        for (int i = 0; i < records.size(); i++) {
            String key = records.get(i).recordType.toUpperCase(Locale.ROOT);
            out.computeIfAbsent(key, k -> new ArrayList<>()).add(i);
        }
        return out;
    }

    /** Number of Field_Name/Value rows that are not identical (same Mapping_file sheet => same row layout). */
    private static int countDifferentRows(List<String[]> a, List<String[]> b) {
        int n = Math.max(a.size(), b.size());
        int different = 0;
        for (int k = 0; k < n; k++) {
            String[] x = (k < a.size()) ? a.get(k) : null;
            String[] y = (k < b.size()) ? b.get(k) : null;
            if (!Arrays.equals(x, y)) different++;
        }
        return different;
    }

    /** Turns the named records into segments (one File C sheet each). */
    private static List<Comparison_Excel.Segment> toSegments(List<ParsedRecord> records, boolean noRows) {
        List<Comparison_Excel.Segment> segments = new ArrayList<>();
        if (noRows) {
            // same as the empty File C workbook (single "EMPTY" sheet) the file-based version created
            segments.add(Comparison_Excel.Segment.fromFieldRows("EMPTY", "", "", List.of()));
            return segments;
        }
        for (ParsedRecord r : records) {
            segments.add(Comparison_Excel.Segment.fromFieldRows(r.sheetName, r.psgn, r.seqn, r.fieldRows));
        }
        return segments;
    }

    private SMIR_Extract.InMemoryExtractor borrowExtractor() throws IOException {
        SMIR_Extract.InMemoryExtractor extractor = extractorPool.poll();
        return (extractor != null) ? extractor : new SMIR_Extract.InMemoryExtractor(templateBytes());
    }

    private synchronized byte[] templateBytes() throws IOException {
        if (templateBytes == null) {
            File template = new File(SAMPLE_B_PATH);
            if (!template.exists()) {
                throw new FileNotFoundException("Sample B template not found: " + template.getAbsolutePath());
            }
            templateBytes = Files.readAllBytes(template.toPath());
        }
        return templateBytes;
    }

    // ---------------- Excel read (B,C,E,F,G,H) ----------------

    public static List<Entry> readEntries(String filePath, String sheetName) throws Exception {
        // opened from the FILE (read only): the zip entries are not copied into byte arrays first, which saves a lot of memory
        try (Workbook wb = WorkbookFactory.create(new File(filePath), null, true)) {

            Sheet sheet = wb.getSheet(sheetName);
            if (sheet == null) throw new IllegalArgumentException("Sheet not found: " + sheetName);

            DataFormatter fmt = new DataFormatter();
            FormulaEvaluator eval = wb.getCreationHelper().createFormulaEvaluator();

            List<Entry> out = new ArrayList<>();
            int firstRow = sheet.getFirstRowNum();
            int lastRow = sheet.getLastRowNum();

            for (int r = firstRow + 1; r <= lastRow; r++) { // skip header
                Row row = sheet.getRow(r);
                if (row == null) continue;

                String bText = getCellText(row, 1, fmt, eval); // B
                if (bText.isEmpty()) continue;

                int bValue = (int) Double.parseDouble(bText);

                String cText = getCellText(row, 2, fmt, eval); // C
                String eText = getCellText(row, 4, fmt, eval); // E
                String fText = getCellText(row, 5, fmt, eval); // F
                String gText = getCellText(row, 6, fmt, eval); // G
                String hText = getCellText(row, 7, fmt, eval); // H

                // raw H value (not trimmed): this is what gets written into Z1 of the Mapping_file sheet
                Cell hCell = row.getCell(7, Row.MissingCellPolicy.RETURN_BLANK_AS_NULL);
                SMIR_Extract.TypedValue hRaw = (hCell == null) ? null : SMIR_Extract.readTypedValue(hCell, eval);

                if (!cText.isEmpty() || !eText.isEmpty() || !fText.isEmpty() || !gText.isEmpty() || !hText.isEmpty()) {
                    out.add(new Entry(r + 1, bValue, cText, eText, fText, gText, hText, hRaw));
                }
            }
            return out;
        }
    }

    private static Map<Integer, List<Entry>> groupByB(List<Entry> entries) {
        return entries.stream().collect(Collectors.groupingBy(e -> e.bValue, LinkedHashMap::new, Collectors.toList()));
    }

    private static String getCellText(Row row, int colIndex, DataFormatter fmt, FormulaEvaluator eval) {
        Cell cell = row.getCell(colIndex, Row.MissingCellPolicy.RETURN_BLANK_AS_NULL);
        return (cell == null) ? "" : fmt.formatCellValue(cell, eval).trim();
    }

    private static int safeParseInt(String s) {
        if (s == null) return 0;
        String t = s.trim();
        if (t.isEmpty()) return 0;
        return (int) Double.parseDouble(t);
    }

    private void generateCFromB(String fileBPath, String fileCPath) throws Exception {
        // Placeholder: copy B to C each time (row-by-row). Replace with your real logic.
        try (InputStream in = new FileInputStream(fileBPath);
             OutputStream out = new FileOutputStream(fileCPath)) {
            in.transferTo(out);
        }
    }

    private static String makeSafeSheetName(String name) {
        String n = (name == null || name.isBlank()) ? "BLANK" : name.trim();
        n = n.replaceAll("[\\\\/?*\\[\\]:]", "_");
        if (n.length() > 31) n = n.substring(0, 31);
        return n;
    }

    private static void printSegmentTypeSummary() {
        System.out.println("---- segment types ----");
        System.out.println("compared            : " + new TreeMap<>(STAT_COMPARED));
        System.out.println("NOT compared (skipped, type not in the list): " + new TreeMap<>(STAT_SKIPPED));
        System.out.println("compared but parsed to 0 fields (check the Mapping_file sheet / the record): " + new TreeMap<>(STAT_ZERO_FIELDS));
        System.out.println("-----------------------");
    }

    @AfterSuite(alwaysRun = true)
    public void writeCompareReport() throws IOException {
        for (SMIR_Extract.InMemoryExtractor extractor; (extractor = extractorPool.poll()) != null; ) {
            extractor.close();
        }

        printSegmentTypeSummary();

        if (results.isEmpty()) {
            System.out.println("No BSCS compared - compare report not written.");
            return;
        }
        List<Comparison_Excel.CompareResult> ordered = new ArrayList<>();
        for (Integer b : bscsOrder) {
            Comparison_Excel.CompareResult result = results.get(b);
            if (result != null) ordered.add(result);
        }
        String reportPath = Comparison_Excel.writeReport(ordered);
        System.out.println("Compare report for " + ordered.size() + " of " + bscsOrder.size() + " BSCS: "
                + new File(reportPath).getAbsolutePath());
    }

    @AfterSuite(alwaysRun = true)
    public void cleanupIntermediateFiles() {
        File dir = new File(OUT_DIR);
        if (!dir.exists()) return;

        File[] files = dir.listFiles();
        if (files == null) return;

        for (File f : files) {
            String name = f.getName();

            // delete only intermediates
            if (name.startsWith("FileB_") || name.startsWith("FileC_")) {
                boolean ok = f.delete();
                if (!ok) {
                    System.out.println("Cleanup failed to delete: " + f.getAbsolutePath());
                }
            }
        }
    }
}