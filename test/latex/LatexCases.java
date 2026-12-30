import java.nio.charset.StandardCharsets;
import java.nio.file.Files;
import java.nio.file.Paths;
import java.util.ArrayList;
import java.util.List;
import org.docx4j.XmlUtils;
import org.docx4j.jaxb.Context;
import org.docx4j.markdown.math.LatexToOmml;
import org.docx4j.math.CTOMath;
import org.docx4j.math.ObjectFactory;
import org.docx4j.model.math.OmmlMathException;
import org.docx4j.model.math.OmmlToLatex;

/**
 * docx4j's answers for omml-to-latex.test.mjs. A line in is `latex` or `omml`, a tab and the string, its line ends and backslashes
 * escaped; a line out is the LaTeX read (or nothing), the m:oMath, and docx4j's LaTeX for it (or `!` where it refuses it).
 */
public class LatexCases {
	static final String NS = "xmlns:m=\"http://schemas.openxmlformats.org/officeDocument/2006/math\" "
			+ "xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"";

	static String escape(String s) {
		return s.replace("\\", "\\\\").replace("\n", "\\n").replace("\r", "\\r").replace("\t", "\\t");
	}
	static String unescape(String s) {
		StringBuilder sb = new StringBuilder();
		for (int i = 0; i < s.length(); i++) {
			char c = s.charAt(i);
			if (c != '\\') { sb.append(c); continue; }
			char n = s.charAt(++i);
			sb.append(n == 'n' ? '\n' : n == 't' ? '\t' : n);
		}
		return sb.toString();
	}

	public static void main(String[] args) throws Exception {
		List<String> out = new ArrayList<>();
		for (String line : Files.readAllLines(Paths.get(args[0]), StandardCharsets.UTF_8)) {
			String text = unescape(line.substring(line.indexOf('\t') + 1));
			String latex = "", omml;
			if (line.startsWith("latex")) {
				latex = text;
				try {
					omml = XmlUtils.marshaltoString(new ObjectFactory().createOMath(new LatexToOmml().convertInline(latex)), true, Context.jc)
							.replaceAll(" xmlns:(?!m=|w=)\\w+=\"[^\"]*\"", "");
				} catch (Exception e) {
					continue; // LaTeX docx4j's importer refuses
				}
			} else {
				omml = "<m:oMath " + NS + ">" + text + "</m:oMath>";
			}
			String answer;
			try {
				answer = escape(new OmmlToLatex().convertOMath((CTOMath) XmlUtils.unwrap(XmlUtils.unmarshalString(omml, Context.jc, CTOMath.class))));
			} catch (OmmlMathException | RuntimeException e) {
				answer = "!";
			}
			out.add(escape(latex) + "\t" + escape(omml) + "\t" + answer);
		}
		Files.write(Paths.get(args[1]), out, StandardCharsets.UTF_8);
		System.err.println(out.size() + " cases");
	}
}
