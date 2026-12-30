import java.io.*;
import java.lang.reflect.*;
import java.nio.charset.StandardCharsets;
import java.nio.file.*;
import java.util.*;
import org.docx4j.openpackaging.packages.WordprocessingMLPackage;

/**
 * What docx4j's text model computes for a field's code (org.docx4j.model.text.FieldValues.compute, package private, so by
 * reflection), for each instruction of instructions.txt, in the two documents build.mjs writes. Writes instructions.tsv: the
 * instruction, the answer with "." the decimal symbol, the answer with ",". U+2400 stands for no answer.
 *
 *   java -Duser.timezone=UTC -Duser.language=en -Duser.country=US -cp ... FieldCases instructions.txt .. ../instructions.tsv
 */
public class FieldCases {
	public static void main(String[] a) throws Exception {
		List<String> in = Files.readAllLines(Paths.get(a[0]));
		String[] point = answers(in, a[1] + "/symbols-point.docx"), comma = answers(in, a[1] + "/symbols-comma.docx");
		try (PrintWriter w = new PrintWriter(new OutputStreamWriter(new FileOutputStream(a[2]), StandardCharsets.UTF_8))) {
			for (int i = 0; i < in.size(); i++) w.print(in.get(i) + "\t" + point[i] + "\t" + comma[i] + "\n");
		}
	}

	static String[] answers(List<String> in, String file) throws Exception {
		WordprocessingMLPackage pkg;
		try (InputStream is = new FileInputStream(file)) { pkg = WordprocessingMLPackage.load(is); }
		Class<?> c = Class.forName("org.docx4j.model.text.FieldValues");
		Constructor<?> k = c.getDeclaredConstructor(WordprocessingMLPackage.class);
		k.setAccessible(true);
		Object values = k.newInstance(pkg);
		Field f = c.getDeclaredField("bookmarks");
		f.setAccessible(true);
		@SuppressWarnings("unchecked") Map<String, String> bookmarks = (Map<String, String>) f.get(values);
		String[][] texts = { { "x", "5" }, { "words", "abc" }, { "greeting", "Hello World" }, { "big", "1234567.891" }, { "neg", "-2.5" }, { "comma", "1,234.5" } };
		for (String[] t : texts) bookmarks.put(t[0], t[1]);
		Method compute = c.getDeclaredMethod("compute", String.class);
		compute.setAccessible(true);
		String[] out = new String[in.size()];
		for (int i = 0; i < out.length; i++) {
			String r = (String) compute.invoke(values, in.get(i));
			out[i] = r == null ? "\u2400" : r;
		}
		return out;
	}
}
