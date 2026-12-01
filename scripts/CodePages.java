// Decodes byte strings in a Java charset exactly as Apache POI decodes a metafile's text record in docx4j, for
// scripts/generate-code-pages.mjs (CR-036 section 2.6.3, D11):
//
//   java scripts/CodePages.java < requests > answers
//
// docx4j's copy of POI (docx4j-core/src/main/java/org/docx4j/org/apache/poi/hwmf/record/HwmfText.java at docx4j
// 9296d18b0) reads a record's text with new String(byte[], Charset): WmfTextOut.getText(Charset) on the record's bytes,
// WmfExtTextOut.getText(Charset), which HemfText's EmfExtTextOutA and EmfExtTextOutW inherit, on all of the record's
// bytes before cutting the result to the record's character count. So this program calls that constructor and nothing
// else: the String constructor takes the charset decoder's array fast path (sun.nio.cs.ArrayDecoder) where it has one,
// which can replace malformed input otherwise than a CharsetDecoder loop does.
//
// Each request is one line, "<charset name>\t<the bytes in hex>"; each answer is one line, the String's UTF-16 code
// units, four hex digits each, upper case, nothing between them (an empty line for an empty String). A request
// "!info\t<charset name>" answers "<canonical name>\t<charset class>\t<decoder class>\t<java.runtime.version>\t
// <java.vendor>". Nothing else is read or written.
import java.io.BufferedReader;
import java.io.BufferedWriter;
import java.io.IOException;
import java.io.InputStreamReader;
import java.io.OutputStreamWriter;
import java.nio.charset.Charset;
import java.nio.charset.StandardCharsets;
import java.util.HashMap;
import java.util.Map;

public class CodePages {

	private static final char[] HEX = "0123456789ABCDEF".toCharArray();

	public static void main(String[] args) throws IOException {
		BufferedReader in = new BufferedReader(new InputStreamReader(System.in, StandardCharsets.US_ASCII), 1 << 16);
		BufferedWriter out = new BufferedWriter(new OutputStreamWriter(System.out, StandardCharsets.US_ASCII), 1 << 16);
		Map<String, Charset> charsets = new HashMap<>();
		StringBuilder b = new StringBuilder();
		String line;
		while ((line = in.readLine()) != null) {
			int tab = line.indexOf('\t');
			if (tab < 0) throw new IllegalArgumentException("not a request: " + line);
			String name = line.substring(0, tab);
			String operand = line.substring(tab + 1);
			if (name.equals("!info")) {
				Charset cs = Charset.forName(operand);
				out.write(cs.name() + "\t" + cs.getClass().getName() + "\t" + cs.newDecoder().getClass().getName() + "\t"
						+ System.getProperty("java.runtime.version") + "\t" + System.getProperty("java.vendor"));
				out.write('\n');
				continue;
			}
			Charset cs = charsets.computeIfAbsent(name, Charset::forName);
			byte[] bytes = new byte[operand.length() / 2];
			for (int i = 0; i < bytes.length; i++) {
				bytes[i] = (byte) Integer.parseInt(operand.substring(2 * i, 2 * i + 2), 16);
			}
			String s = new String(bytes, cs); // POI's call
			b.setLength(0);
			for (int i = 0; i < s.length(); i++) {
				char c = s.charAt(i);
				b.append(HEX[c >> 12 & 15]).append(HEX[c >> 8 & 15]).append(HEX[c >> 4 & 15]).append(HEX[c & 15]);
			}
			out.write(b.toString());
			out.write('\n');
		}
		out.flush();
	}
}
