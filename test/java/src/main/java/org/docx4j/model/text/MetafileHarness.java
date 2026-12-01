/*
 * core-ts CR-036 phase 3 (section 2.6.5): the docx4j oracle for the metafile reader, InspectImages.metafileText
 * (docx4j CR-050 phase 3, released in docx4j 17.3.4), which this package's src/model/text/InspectImages.mts ports
 * under CR-036 D13 (a).
 *
 * For every .emf and .wmf under the metafiles directory, at any depth, records what docx4j's
 * InspectImages.metafileText answers: the lines, one per text record with characters, or that it throws, with the
 * exception's class and message (docx4j's walk skips such a part as unreadable). One JSON file for all of them, each
 * entry with its path under the directory, its size and its SHA-1; test/metafiles.test.mjs reads it.
 *
 *   mvn -q compile exec:java -Dexec.mainClass=org.docx4j.model.text.MetafileHarness \
 *       -Dmetafiles=<a directory of docx4j's metafiles> -Dout=../metafiles/docx4j-answers.json \
 *       -Ddocx4j.commit=<the commit of the docx4j that runs> -Dmetafiles.source=<where the metafiles are from>
 *
 * In package org.docx4j.model.text because InspectImages is package-private there; on the classpath (exec:java's
 * class loader holds this project and docx4j-core alike) the package is one runtime package.
 */
package org.docx4j.model.text;

import java.io.File;
import java.io.IOException;
import java.nio.charset.StandardCharsets;
import java.nio.file.Files;
import java.nio.file.Path;
import java.security.MessageDigest;
import java.time.Instant;
import java.time.temporal.ChronoUnit;
import java.util.ArrayList;
import java.util.Collections;
import java.util.List;
import java.util.Locale;
import java.util.stream.Stream;

public class MetafileHarness {

	/** Raise when the shape of the answers changes; the test reads it. */
	static final String HARNESS_VERSION = "1";

	public static void main(String[] args) throws Exception {
		File dir = new File(required("metafiles"));
		File out = new File(required("out"));
		String commit = System.getProperty("docx4j.commit", "unknown");
		String source = System.getProperty("metafiles.source", "unknown");

		List<Path> files = new ArrayList<Path>();
		try (Stream<Path> walk = Files.walk(dir.toPath())) {
			walk.filter(Files::isRegularFile).filter(p -> {
				String n = p.getFileName().toString().toLowerCase(Locale.ROOT);
				return n.endsWith(".emf") || n.endsWith(".wmf");
			}).forEach(files::add);
		}
		List<String> names = new ArrayList<String>();
		for (Path p : files) names.add(dir.toPath().relativize(p).toString().replace(File.separatorChar, '/'));
		Collections.sort(names);

		StringBuilder json = new StringBuilder(1 << 16);
		json.append("{\n");
		json.append("  \"header\": {\n");
		field(json, 4, "harnessVersion", HARNESS_VERSION, true);
		field(json, 4, "docx4jCommit", commit, true);
		field(json, 4, "docx4jVersion", docx4jVersion(), true);
		field(json, 4, "docx4jCoreJarSha256", docx4jCoreJarSha256(), true);
		field(json, 4, "metafilesSource", source, true);
		field(json, 4, "javaVersion", System.getProperty("java.version"), true);
		field(json, 4, "date", Instant.now().truncatedTo(ChronoUnit.SECONDS).toString(), false);
		json.append("  },\n");
		json.append("  \"metafiles\": [\n");
		int refused = 0, withText = 0;
		for (int i = 0; i < names.size(); i++) {
			String name = names.get(i);
			byte[] data = Files.readAllBytes(dir.toPath().resolve(name));
			json.append("    {\n");
			field(json, 6, "path", name, true);
			json.append("      \"bytes\": ").append(data.length).append(",\n");
			field(json, 6, "sha1", sha1(data), true);
			field(json, 6, "format", InspectImages.isWmf(data) ? "wmf" : "emf", true);
			String status;
			try {
				List<String> lines = InspectImages.metafileText(data);
				json.append("      \"lines\": [");
				for (int j = 0; j < lines.size(); j++) {
					json.append(j == 0 ? "\n" : ",\n").append("        ");
					string(lines.get(j), json);
				}
				json.append(lines.isEmpty() ? "]\n" : "\n      ]\n");
				status = lines.size() + " lines";
				if (!lines.isEmpty()) withText++;
			} catch (Throwable e) {
				json.append("      \"throws\": {\n");
				field(json, 8, "class", e.getClass().getName(), true);
				field(json, 8, "message", String.valueOf(e.getMessage()), true);
				json.append("        \"exception\": ").append(e instanceof Exception).append("\n");
				json.append("      }\n");
				status = "throws " + e.getClass().getSimpleName();
				refused++;
			}
			json.append(i == names.size() - 1 ? "    }\n" : "    },\n");
			System.out.println(name + ": " + status);
		}
		json.append("  ]\n}\n");
		if (out.getParentFile() != null) out.getParentFile().mkdirs();
		Files.write(out.toPath(), json.toString().getBytes(StandardCharsets.UTF_8));
		System.out.println(names.size() + " metafiles, " + withText + " with text, " + refused + " refused -> " + out);
	}

	private static String required(String property) {
		String value = System.getProperty(property);
		if (value == null) throw new IllegalArgumentException("-D" + property + " is required");
		return value;
	}

	private static void field(StringBuilder json, int indent, String name, String value, boolean more) {
		for (int i = 0; i < indent; i++) json.append(' ');
		string(name, json);
		json.append(": ");
		string(value, json);
		json.append(more ? ",\n" : "\n");
	}

	/** A JSON string, every character outside printable ASCII escaped, so a lone surrogate reads back as it was. */
	private static void string(String s, StringBuilder out) {
		out.append('"');
		for (int i = 0; i < s.length(); i++) {
			char c = s.charAt(i);
			if (c == '"' || c == '\\') out.append('\\').append(c);
			else if (c < 0x20 || c > 0x7e) out.append(String.format("\\u%04x", (int) c));
			else out.append(c);
		}
		out.append('"');
	}

	private static String sha1(byte[] data) throws Exception {
		StringBuilder hex = new StringBuilder();
		for (byte b : MessageDigest.getInstance("SHA-1").digest(data)) hex.append(String.format("%02x", b));
		return hex.toString();
	}

	/** The docx4j-core jar this run used, by content: the first sixteen hex digits of its SHA-256 (as Harness's). */
	static String docx4jCoreJarSha256() {
		try {
			File jar = new File(InspectImages.class.getProtectionDomain().getCodeSource().getLocation().toURI());
			if (!jar.isFile()) return "not a jar: " + jar.getName();
			StringBuilder hex = new StringBuilder();
			for (byte b : MessageDigest.getInstance("SHA-256").digest(Files.readAllBytes(jar.toPath()))) {
				hex.append(String.format("%02x", b));
			}
			return hex.substring(0, 16);
		} catch (Exception e) {
			return "unknown";
		}
	}

	/** The docx4j jar's version: its manifest where it has one, else the jar's file name (as Harness's). */
	static String docx4jVersion() throws IOException {
		Package p = InspectImages.class.getPackage();
		String version = p == null ? null : p.getImplementationVersion();
		if (version != null) return version;
		try {
			return new File(InspectImages.class.getProtectionDomain().getCodeSource().getLocation().getPath()).getName();
		} catch (Exception e) {
			return "unknown";
		}
	}
}
