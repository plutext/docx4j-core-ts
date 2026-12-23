import java.io.File;
import java.util.Arrays;
import org.docx4j.Docx4jProperties;
import org.docx4j.model.revisions.TrackedChange;
import org.docx4j.model.revisions.TrackedChanges;
import org.docx4j.openpackaging.packages.WordprocessingMLPackage;

/** docx4j's listing of each file's tracked changes, and its Accept All and Reject All saved for core-ts to read. */
public class MathRevProbes {
  public static void main(String[] args) throws Exception {
    Docx4jProperties.setProperty("docx4j.fonts.discoverPhysicalFonts.enabled", "false");
    File[] files = new File(args[0]).listFiles((d, n) -> n.endsWith(".docx"));
    Arrays.sort(files);
    for (File f : files) {
      WordprocessingMLPackage pkg = WordprocessingMLPackage.load(f);
      for (TrackedChange c : TrackedChanges.in(pkg)) {
        System.out.println(f.getName() + "\t" + c.getType() + "\t" + c.getAuthor() + "\t" + c.getKind() + "\t" + c.getText().replace("\n", "\\n").replace("\r", "\\r"));
      }
      for (String what : new String[] { "accept", "reject" }) {
        WordprocessingMLPackage p = WordprocessingMLPackage.load(f);
        int n = what.equals("accept") ? TrackedChanges.acceptAll(p) : TrackedChanges.rejectAll(p);
        p.save(new File(args[1], f.getName().replace(".docx", "." + what + ".docx")));
        System.out.println(f.getName() + "\t" + what + "All\t" + n + "\tleft " + TrackedChanges.in(p).size());
      }
    }
  }
}
