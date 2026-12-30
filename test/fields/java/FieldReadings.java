import java.io.*;
import java.nio.charset.StandardCharsets;
import java.nio.file.*;
import java.util.*;
import org.docx4j.openpackaging.packages.WordprocessingMLPackage;
import org.docx4j.model.text.*;

/**
 * What docx4j's text model reads under fields: update, for each document a list names that holds a field it computes: each
 * block that holds a field, with its text, and the block's fields, their results and whether each was computed, in the
 * three views, headers and footers included, charts left out.
 *
 *   D document / V view / B address text / F instruction result computed
 *
 *   java -Duser.timezone=UTC -Duser.language=en -Duser.country=US -cp ... FieldReadings out.tsv base list
 */
public class FieldReadings {
	static String e(String s) {
		return s == null ? "null" : "\"" + s.replace("\\", "\\\\").replace("\n", "\\n").replace("\r", "\\r").replace("\t", "\\t") + "\"";
	}

	static boolean blocks(List<TextBlock> blocks, StringBuilder w) {
		boolean computed = false;
		for (TextBlock b : blocks) {
			if (!b.getFields().isEmpty()) w.append("B\t" + b.getAddress() + "\t" + e(b.getText()) + "\n");
			for (TextField f : b.getFields()) {
				w.append("F\t" + e(f.getInstr()) + "\t" + e(f.getResult()) + "\t" + f.isUpdated() + "\n");
				computed |= f.isUpdated();
			}
			for (TextRow r : b.getRows()) for (TextCell c : r.getCells()) computed |= blocks(c.getBlocks(), w);
		}
		return computed;
	}

	public static void main(String[] a) throws Exception {
		Path base = Paths.get(a[1]);
		List<Path> files = new ArrayList<>();
		for (String line : Files.readAllLines(Paths.get(a[2]))) files.add(base.resolve(line));
		Collections.sort(files);
		try (Writer w = new OutputStreamWriter(new FileOutputStream(a[0]), StandardCharsets.UTF_8)) {
			for (Path p : files) {
				StringBuilder all = new StringBuilder("D\t" + base.relativize(p).toString().replace('\\', '/') + "\n");
				boolean computed = false;
				try {
					for (String view : new String[] { "accepted", "original", "markup" }) {
						WordprocessingMLPackage pkg;
						try (InputStream is = Files.newInputStream(p)) { pkg = WordprocessingMLPackage.load(is); }
						TextOptions o = new TextOptions();
						o.set("view", view); o.set("fields", "update"); o.set("charts", "false"); o.set("include", "headers,footers");
						all.append("V\t" + view + "\n");
						computed |= blocks(Texts.of(pkg, o).blocks(), all);
					}
				} catch (Exception refused) {
					continue;
				}
				if (computed) w.write(all.toString());
			}
		}
	}
}
