/*
 * core-ts CR-036 phase 3 (section 2.6.5): what docx4j's InspectFace reads of each face the suite holds, and what
 * docx4j's inspection finds of the embedded faces of extraction-probe-inspect.docx, for test/inspect-faces.test.mjs to
 * hold this package's port to.
 *
 * In package org.docx4j.model.text, since InspectFace is package-private; its private fields (the glyph count, the
 * character map, the GSUB feature map) are read by reflection, which the harness alone does.
 *
 *   mvn -q -o compile exec:java -Dexec.mainClass=org.docx4j.model.text.FaceHarness \
 *     -Dsuite=../text-extraction/suite -Dout=../inspect-faces/docx4j-faces.json -Ddocx4j.commit=<hash>
 *
 * For each face: the 11 probe faces under support/inspect-fonts/ as they are, and the fixture's embedded faces
 * de-obfuscated by their w:fontKey as docx4j's walk de-obfuscates them. Read with no allowance, then with one byte
 * fewer than it holds (OverBudget). For each: every code point mapped and its glyph; every glyph's code points in the
 * map's order, outline, advance, name and named(); the GSUB features its DFLT and latn scripts name, and each glyph's
 * substitutions under each feature alone and under all of them together; held(). Then named() of NAMES, the glyph
 * names test/inspect-faces.test.mjs asks about.
 *
 * With -Dcorpus=<dir> instead (CR-036 section 2.6.5's run outside the tests): every face in that directory, de-obfuscated
 * from the layout-fidelity corpora by a script outside the tests, each reading's fields digested (digest()), a JSON line
 * a face, to -Dout (a scratch file, never committed). With -Ddocuments=<list file>, docx4j's font findings of each .docx
 * the file names, a JSON line a document.
 */
package org.docx4j.model.text;

import java.io.ByteArrayInputStream;
import java.lang.reflect.Field;
import java.lang.reflect.Method;
import java.nio.charset.StandardCharsets;
import java.nio.file.Files;
import java.nio.file.Path;
import java.nio.file.Paths;
import java.util.ArrayList;
import java.util.Arrays;
import java.util.Collections;
import java.util.HashMap;
import java.util.LinkedHashMap;
import java.util.List;
import java.util.Map;
import java.util.TreeSet;
import java.util.zip.ZipEntry;
import java.util.zip.ZipInputStream;

import javax.xml.parsers.DocumentBuilderFactory;

import org.docx4j.openpackaging.packages.WordprocessingMLPackage;
import org.w3c.dom.Document;
import org.w3c.dom.Element;
import org.w3c.dom.NodeList;

public final class FaceHarness {

	private static final String W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
	private static final String R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
	private static final String PKG_R = "http://schemas.openxmlformats.org/package/2006/relationships";
	static final String FIXTURE = "extraction-probe-inspect.docx";

	/** Glyph names whose named() the tests compare: the lists' names, uni and u values, docx4j's own u form, and their edges. */
	static final String[] NAMES = { "A", "A.sc", "Alpha", "a100", "a1", "f_i", "A_B.liga", "", ".notdef", "uni0041", "uni004100",
			"uni00410042", "uni00e9", "uniD83DDE00", "uniD83D", "uni004G", "uni+041", "uni-001", "uni", "uni00", "u0041", "u00e9",
			"u+041", "u-041", "u1F600", "u10FFFF", "u110000", "u1f600", "uD800", "u0D800", "u004", "u00410", "dalethatafpatah",
			"glyph00012", "nonmarkingreturn", "space", "nbspace", "Omegagreek", "Omega", "mu", "Iogonek.alt.ss01", "uniFB01",
			"uni0066_uni0069", "lslash", "dotlessi", "a191", "a9.1", "u0130", "UNI0041", "Uni0041" };

	public static void main(String[] args) throws Exception {
		if (System.getProperty("corpus") != null) {
			corpus();
			return;
		}
		if (System.getProperty("documents") != null) {
			documents();
			return;
		}
		Path suite = Paths.get(System.getProperty("suite", "../text-extraction/suite"));
		Path out = Paths.get(System.getProperty("out", "../inspect-faces/docx4j-faces.json"));
		Map<String, Object> root = new LinkedHashMap<String, Object>();
		root.put("harness", "FaceHarness 1");
		root.put("docx4j", org.docx4j.Version.getDocx4jVersion());
		root.put("commit", System.getProperty("docx4j.commit", ""));
		root.put("jar", jar());
		List<Object> faces = new ArrayList<Object>();
		Path fonts = suite.resolve("support/inspect-fonts");
		List<Path> probes = new ArrayList<Path>();
		try (java.util.stream.Stream<Path> s = Files.list(fonts)) {
			s.filter(p -> p.toString().endsWith(".ttf")).sorted().forEach(probes::add);
		}
		for (Path p : probes) faces.add(face("support/inspect-fonts/" + p.getFileName(), Files.readAllBytes(p)));
		byte[] docx = Files.readAllBytes(suite.resolve("phase0").resolve(FIXTURE));
		for (Map.Entry<String, byte[]> e : embedded(docx).entrySet()) faces.add(face("phase0/" + FIXTURE + "!" + e.getKey(), e.getValue()));
		root.put("faces", faces);
		Map<String, Object> inspection = new LinkedHashMap<String, Object>();
		inspection.put("fixture", "phase0/" + FIXTURE);
		inspection.putAll(inspection(docx));
		root.put("inspection", inspection);
		List<Object> names = new ArrayList<Object>();
		for (String n : NAMES) names.add(Arrays.asList(n, InspectFace.named(n)));
		root.put("named", names);
		Files.createDirectories(out.toAbsolutePath().getParent());
		Files.write(out, (json(root) + "\n").getBytes(StandardCharsets.UTF_8));
		System.out.println(out + ": " + faces.size() + " faces");
	}

	/**
	 * The corpus mode: every face in a directory (`<sha1>.ttf`, de-obfuscated, as scripts outside the tests extract them from
	 * the layout-fidelity corpora, never committed), one JSON line each to -Dout: the reading's fields as faceDigest gives
	 * them, so that a directory of thousands of faces makes a file of a few hundred bytes a face.
	 */
	static void corpus() throws Exception {
		List<Path> files = new ArrayList<Path>();
		try (java.util.stream.Stream<Path> s = Files.list(Paths.get(System.getProperty("corpus")))) {
			s.filter(p -> p.toString().endsWith(".ttf")).sorted().forEach(files::add);
		}
		StringBuilder out = new StringBuilder();
		for (Path p : files) {
			Map<String, Object> d = digest(face(p.getFileName().toString(), Files.readAllBytes(p)));
			out.append(line(d)).append('\n');
		}
		Files.write(Paths.get(System.getProperty("out")), out.toString().getBytes(StandardCharsets.UTF_8));
		System.out.println(files.size() + " faces");
	}

	/**
	 * The documents mode: each .docx a list file names (a path a line), docx4j's inspection's font findings of it, a JSON
	 * line a document, to -Dout, or the exception's class where it throws: D18's calibration run outside the tests.
	 */
	static void documents() throws Exception {
		StringBuilder out = new StringBuilder();
		int n = 0;
		for (String line : Files.readAllLines(Paths.get(System.getProperty("documents")))) {
			if (line.isEmpty()) continue;
			Map<String, Object> d = new LinkedHashMap<String, Object>();
			d.put("doc", line);
			try {
				d.put("inspection", inspection(Files.readAllBytes(Paths.get(line))));
			} catch (Throwable t) {
				d.put("error", t.getClass().getName());
			}
			out.append(line(d)).append('\n');
			n++;
		}
		Files.write(Paths.get(System.getProperty("out")), out.toString().getBytes(StandardCharsets.UTF_8));
		System.out.println(n + " documents");
	}

	/**
	 * A reading's fields, each list or text field as the SHA-1 of a canonical text of it (the comparer outside the tests
	 * writes the same of this package's reading): numbers in decimal, a pair `a:b`, a list's items joined by `,`, entries by `;`, names by
	 * a newline, each set of substitutions `key=` before its entries.
	 */
	@SuppressWarnings("unchecked")
	static Map<String, Object> digest(Map<String, Object> m) throws Exception {
		Map<String, Object> d = new LinkedHashMap<String, Object>();
		for (Map.Entry<String, Object> e : m.entrySet()) {
			Object v = e.getValue();
			if (v instanceof List || e.getKey().equals("outlines") || e.getKey().equals("substitutions")) d.put(e.getKey(), sha1(canonical(v)));
			else d.put(e.getKey(), v);
		}
		return d;
	}

	@SuppressWarnings("unchecked")
	static String canonical(Object v) {
		if (v == null) return "null";
		if (v instanceof Map) {
			StringBuilder sb = new StringBuilder();
			for (Map.Entry<String, Object> e : ((Map<String, Object>) v).entrySet()) sb.append(e.getKey()).append('=').append(canonical(e.getValue())).append('|');
			return sb.toString();
		}
		if (v instanceof List) {
			List<Object> l = (List<Object>) v;
			StringBuilder sb = new StringBuilder();
			for (int k = 0; k < l.size(); k++) {
				Object x = l.get(k);
				if (k > 0) sb.append(x instanceof List ? ";" : x instanceof String ? "\n" : ",");
				if (x instanceof List && ((List<Object>) x).size() == 2 && !(((List<Object>) x).get(0) instanceof List)) {
					List<Object> pair = (List<Object>) x;
					sb.append(canonical(pair.get(0))).append(':').append(canonical(pair.get(1)));
				} else {
					sb.append(canonical(x));
				}
			}
			return sb.toString();
		}
		return String.valueOf(v);
	}

	static String sha1(String s) throws Exception {
		StringBuilder sb = new StringBuilder();
		for (byte b : java.security.MessageDigest.getInstance("SHA-1").digest(s.getBytes(StandardCharsets.UTF_8))) sb.append(String.format("%02x", b));
		return sb.toString();
	}

	/** One face's reading. */
	@SuppressWarnings("unchecked")
	static Map<String, Object> face(String name, byte[] data) throws Exception {
		Map<String, Object> m = new LinkedHashMap<String, Object>();
		m.put("face", name);
		InspectFace f;
		try {
			f = InspectFace.read(data);
		} catch (InspectFace.NotTrueType e) {
			m.put("refused", "NotTrueType");
			return m;
		} catch (Exception e) {
			m.put("refused", "unreadable");
			return m;
		}
		int numGlyphs = (Integer) field(f, "numGlyphs");
		int[] mapped = (int[]) field(f, "mapped");
		m.put("unitsPerEm", f.unitsPerEm);
		m.put("glyphs", numGlyphs);
		m.put("held", f.held());
		try {
			InspectFace.read(data, f.held() - 1);
			m.put("lessAllowance", "read");
		} catch (InspectFace.OverBudget e) {
			m.put("lessAllowance", "OverBudget");
		}
		List<Object> cmap = new ArrayList<Object>();
		for (int c : mapped) cmap.add(Arrays.asList(c, f.glyph(c)));
		m.put("cmap", cmap);
		List<Object> codes = new ArrayList<Object>(), outlines = new ArrayList<Object>(), advances = new ArrayList<Object>(),
				names = new ArrayList<Object>(), named = new ArrayList<Object>();
		StringBuilder outline = new StringBuilder();
		for (int g = 0; g < numGlyphs; g++) {
			List<Integer> cs = f.codes(g);
			if (!cs.isEmpty()) codes.add(Arrays.asList(g, cs));
			outline.append(f.outline(g) ? '1' : '0');
			advances.add(f.advance(g));
			if (f.hasNames()) {
				names.add(f.name(g));
				List<Integer> n = InspectFace.named(f.name(g));
				if (!n.isEmpty()) named.add(Arrays.asList(g, n));
			}
		}
		m.put("codes", codes);
		m.put("outlines", outline.toString());
		m.put("advances", advances);
		m.put("names", f.hasNames() ? names : null);
		m.put("named", named);
		// the GSUB features, by reflection: the private features(int) over the GSUB table's offset
		List<String> tags = new ArrayList<String>();
		Map<String, int[]> tables = (Map<String, int[]>) field(f, "tables");
		if (tables.containsKey("GSUB")) {
			Method features = InspectFace.class.getDeclaredMethod("features", int.class);
			features.setAccessible(true);
			try {
				tags.addAll(new TreeSet<String>(((Map<String, List<Integer>>) features.invoke(f, tables.get("GSUB")[0])).keySet()));
			} catch (java.lang.reflect.InvocationTargetException e) {
				// a malformed table: none
			}
		}
		m.put("features", tags);
		Map<String, Object> subs = new LinkedHashMap<String, Object>();
		List<List<String>> sets = new ArrayList<List<String>>();
		for (String t : tags) sets.add(Collections.singletonList(t));
		if (tags.size() > 1) sets.add(tags);
		for (List<String> set : sets) {
			List<Object> l = new ArrayList<Object>();
			for (int g = 0; g < numGlyphs; g++) {
				List<Integer> s = f.substitutions(g, new java.util.HashSet<String>(set));
				if (!s.isEmpty()) l.add(Arrays.asList(g, s));
			}
			subs.put(String.join(" ", set), l);
		}
		m.put("substitutions", subs);
		return m;
	}

	/** The fixture's embedded faces, by part name, de-obfuscated as docx4j's walk does (InspectWalk.loadFaces). */
	static Map<String, byte[]> embedded(byte[] docx) throws Exception {
		Map<String, byte[]> entries = new HashMap<String, byte[]>();
		try (ZipInputStream z = new ZipInputStream(new ByteArrayInputStream(docx))) {
			for (ZipEntry e; (e = z.getNextEntry()) != null;) entries.put("/" + e.getName(), z.readAllBytes());
		}
		DocumentBuilderFactory dbf = DocumentBuilderFactory.newInstance();
		dbf.setNamespaceAware(true);
		Document table = dbf.newDocumentBuilder().parse(new ByteArrayInputStream(entries.get("/word/fontTable.xml")));
		Document rels = dbf.newDocumentBuilder().parse(new ByteArrayInputStream(entries.get("/word/_rels/fontTable.xml.rels")));
		Map<String, String> targets = new HashMap<String, String>();
		NodeList rs = rels.getElementsByTagNameNS(PKG_R, "Relationship");
		for (int i = 0; i < rs.getLength(); i++) {
			Element r = (Element) rs.item(i);
			targets.put(r.getAttribute("Id"), "/word/" + r.getAttribute("Target"));
		}
		Map<String, byte[]> out = new LinkedHashMap<String, byte[]>();
		NodeList fonts = table.getElementsByTagNameNS(W, "font");
		for (int i = 0; i < fonts.getLength(); i++) {
			Element font = (Element) fonts.item(i);
			for (String style : new String[] { "embedRegular", "embedBold", "embedItalic", "embedBoldItalic" }) {
				NodeList es = font.getElementsByTagNameNS(W, style);
				if (es.getLength() == 0) continue;
				Element e = (Element) es.item(0);
				String p = targets.get(e.getAttributeNS(R, "id"));
				byte[] face = entries.get(p).clone();
				String key = e.getAttributeNS(W, "fontKey");
				if (!key.isEmpty()) {
					String hex = key.replace("{", "").replace("}", "").replace("-", "");
					byte[] k = new byte[16];
					for (int j = 0; j < 16; j++) k[j] = (byte) Integer.parseInt(hex.substring(2 * j, 2 * j + 2), 16);
					for (int j = 0; j < 32; j++) face[j] ^= k[15 - j % 16];
				}
				out.put(p, face);
			}
		}
		return out;
	}

	/** docx4j's inspection of the fixture: its font findings, in order, and its skipped entries. */
	static Map<String, Object> inspection(byte[] docx) throws Exception {
		Inspection i = Inspect.of(WordprocessingMLPackage.load(new ByteArrayInputStream(docx)));
		Map<String, Object> m = new LinkedHashMap<String, Object>();
		List<Object> findings = new ArrayList<Object>();
		for (InspectFinding f : i.findings()) {
			if (!f.getKind().startsWith("font.")) continue;
			Map<String, Object> x = new LinkedHashMap<String, Object>();
			x.put("kind", f.getKind());
			x.put("part", f.getLocation().getPart());
			x.put("path", f.getLocation().getPath());
			x.put("start", f.getLocation().getStart());
			x.put("end", f.getLocation().getEnd());
			x.put("excerpt", f.getExcerpt());
			x.put("subject", f.getSubject());
			x.put("summary", f.getSummary());
			findings.add(x);
		}
		m.put("findings", findings);
		List<Object> skipped = new ArrayList<Object>();
		for (Inspection.Entry e : i.skipped()) skipped.add(e.toString());
		m.put("skipped", skipped);
		return m;
	}

	/** The docx4j-core jar this run used, by content: the first sixteen hex digits of its SHA-256 (as the other harnesses record it). */
	static String jar() throws Exception {
		Path jar = Paths.get(InspectFace.class.getProtectionDomain().getCodeSource().getLocation().toURI());
		StringBuilder sb = new StringBuilder();
		for (byte b : java.security.MessageDigest.getInstance("SHA-256").digest(Files.readAllBytes(jar))) sb.append(String.format("%02x", b));
		return sb.substring(0, 16);
	}

	private static Object field(Object o, String name) throws Exception {
		Field f = o.getClass().getDeclaredField(name);
		f.setAccessible(true);
		return f.get(o);
	}

	// --- a compact JSON writer: one face's arrays on single lines --------------------------------------------

	/** One JSON value on one line, for the corpus and documents modes. */
	static String line(Object v) {
		StringBuilder sb = new StringBuilder();
		write(v, sb, -1);
		return sb.toString();
	}

	static String json(Object v) {
		StringBuilder sb = new StringBuilder();
		write(v, sb, 0);
		return sb.toString();
	}

	@SuppressWarnings("unchecked")
	private static void write(Object v, StringBuilder sb, int depth) {
		int inner = depth < 0 ? -1 : depth + 1;
		if (v == null) {
			sb.append("null");
		} else if (v instanceof String) {
			quote((String) v, sb);
		} else if (v instanceof Number || v instanceof Boolean) {
			sb.append(v);
		} else if (v instanceof Map) {
			sb.append("{");
			boolean first = true;
			for (Map.Entry<String, Object> e : ((Map<String, Object>) v).entrySet()) {
				if (!first) sb.append(",");
				first = false;
				newline(sb, inner);
				quote(e.getKey(), sb);
				sb.append(depth < 0 ? ":" : ": ");
				write(e.getValue(), sb, inner);
			}
			newline(sb, depth);
			sb.append("}");
		} else if (v instanceof List) {
			List<Object> l = (List<Object>) v;
			boolean nested = !l.isEmpty() && l.get(0) instanceof Map;
			sb.append("[");
			for (int k = 0; k < l.size(); k++) {
				if (k > 0) sb.append(",");
				if (nested) newline(sb, inner);
				write(l.get(k), sb, inner);
			}
			if (nested) newline(sb, depth);
			sb.append("]");
		} else {
			throw new IllegalArgumentException(v.getClass().toString());
		}
	}

	/** A line break and an indent; nothing where the depth is below 0 (one line). */
	private static void indent(StringBuilder sb, int depth) {
		for (int k = 0; k < depth; k++) sb.append("  ");
	}

	private static void newline(StringBuilder sb, int depth) {
		if (depth < 0) return;
		sb.append("\n");
		indent(sb, depth);
	}

	private static void quote(String s, StringBuilder sb) {
		sb.append('"');
		for (int k = 0; k < s.length(); k++) {
			char c = s.charAt(k);
			if (c == '"' || c == '\\') sb.append('\\').append(c);
			else if (c < 0x20 || c >= 0x7f) sb.append(String.format("\\u%04x", (int) c));
			else sb.append(c);
		}
		sb.append('"');
	}
}
