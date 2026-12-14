package Parser_changes;

import java.io.IOException;
import java.nio.charset.CharacterCodingException;
import java.nio.charset.StandardCharsets;
import java.nio.file.Files;
import java.nio.file.Path;
import java.util.ArrayList;
import java.util.LinkedHashSet;
import java.util.List;
import java.util.Set;

/**
 * RecordSequenceCsv
 * ---------------------------------------------------------------------
 * Reads the record sequences (BSCS) from a plain text / CSV file so that they can be typed or pasted
 * without touching the code. Used by QaPrepAndPush and UatPrepAndPush (file: TestData/AEIFSMPF_Input/SMIRbscs.csv).
 *
 * Format - one record sequence per line is enough:
 *     record_sequence          <- optional header line (a first line without any number is ignored)
 *     22154493
 *     22155492
 *     # a line starting with # or // is a comment and is ignored
 *     22155497L                <- a trailing L is tolerated
 *
 *  - blank lines are ignored; several values on one line may be separated by comma, semicolon or space
 *    (so a file saved from Excel, with extra empty columns, also works)
 *  - duplicates are removed (first occurrence wins, the order of the file is kept)
 *  - anything that is not a number (other than the header line) stops the run with the line number,
 *    so a typo is never silently dropped
 * ---------------------------------------------------------------------
 */
public class RecordSequenceCsv {

    public static List<Long> read(Path file) {
        if (!Files.exists(file)) {
            throw new IllegalStateException("Record sequence file not found: " + file.toAbsolutePath()
                    + "  - create it with one record sequence per line (first line may be a header).");
        }

        List<String> lines;
        try {
            lines = Files.readAllLines(file, StandardCharsets.UTF_8);
        } catch (CharacterCodingException e) {                       // e.g. saved by Excel as ANSI
            try { lines = Files.readAllLines(file, StandardCharsets.ISO_8859_1); }
            catch (IOException io) { throw new IllegalStateException("Could not read " + file.toAbsolutePath() + ": " + io.getMessage(), io); }
        } catch (IOException e) {
            throw new IllegalStateException("Could not read " + file.toAbsolutePath() + ": " + e.getMessage(), e);
        }

        Set<Long> values = new LinkedHashSet<>();
        List<String> bad = new ArrayList<>();
        int duplicates = 0;
        boolean firstDataLine = true;

        for (int i = 0; i < lines.size(); i++) {
            String line = lines.get(i).replace("\uFEFF", "").trim();      // BOM + whitespace
            if (line.isEmpty() || line.startsWith("#") || line.startsWith("//")) continue;

            List<Long> numbers = new ArrayList<>();
            List<String> rejected = new ArrayList<>();
            for (String token : line.split("[,;\\s]+")) {
                String t = token.replace("\"", "").replace("'", "").trim();
                if (t.isEmpty()) continue;
                if (t.endsWith("L") || t.endsWith("l")) t = t.substring(0, t.length() - 1);
                if (t.matches("\\d+")) numbers.add(Long.parseLong(t));
                else rejected.add(token);
            }

            if (firstDataLine && numbers.isEmpty()) {                  // header such as "record_sequence"
                firstDataLine = false;
                continue;
            }
            firstDataLine = false;

            for (String r : rejected) bad.add("line " + (i + 1) + ": '" + r + "'");
            for (Long n : numbers) if (!values.add(n)) duplicates++;
        }

        if (!bad.isEmpty()) {
            throw new IllegalStateException("Not a record sequence in " + file.toAbsolutePath() + " -> " + bad);
        }
        if (values.isEmpty()) {
            throw new IllegalStateException(file.toAbsolutePath() + " contains no record sequences.");
        }
        System.out.println("Read " + values.size() + " record sequence(s) from " + file.toAbsolutePath()
                + (duplicates > 0 ? " (" + duplicates + " duplicate(s) ignored)" : ""));
        return new ArrayList<>(values);
    }
}
