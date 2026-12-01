// What JDK's Character answers for every code point, for scripts/generate-unicode-letters.mjs to hold its table to (CR-036
// section 2.6.5, D12): docx4j's InspectWalk.category() two letters, Character.toLowerCase(int) where it moves, and for a
// letter or a decimal digit the first word of Character.getName(int), as docx4j's script() reads it.
//
//   java scripts/UnicodeLetters.java > dump.txt
//
// Lines: "C <cp hex> <category>" where the category changes from the code point before; "L <cp hex> <lower hex>";
// "N <cp hex> <word>" for each letter and digit. Then "V <java.version> <Unicode version JDK reports, by a probe>".
public class UnicodeLetters {
  static String category(int c) {
    switch (Character.getType(c)) {
      case Character.UPPERCASE_LETTER: return "Lu";
      case Character.LOWERCASE_LETTER: return "Ll";
      case Character.TITLECASE_LETTER: return "Lt";
      case Character.MODIFIER_LETTER: return "Lm";
      case Character.OTHER_LETTER: return "Lo";
      case Character.NON_SPACING_MARK: return "Mn";
      case Character.ENCLOSING_MARK: return "Me";
      case Character.COMBINING_SPACING_MARK: return "Mc";
      case Character.DECIMAL_DIGIT_NUMBER: return "Nd";
      case Character.LETTER_NUMBER: return "Nl";
      case Character.OTHER_NUMBER: return "No";
      case Character.SPACE_SEPARATOR: return "Zs";
      case Character.LINE_SEPARATOR: return "Zl";
      case Character.PARAGRAPH_SEPARATOR: return "Zp";
      case Character.CONTROL: return "Cc";
      case Character.FORMAT: return "Cf";
      case Character.PRIVATE_USE: return "Co";
      case Character.SURROGATE: return "Cs";
      case Character.UNASSIGNED: return "Cn";
      default: return "P";
    }
  }

  public static void main(String[] args) {
    StringBuilder out = new StringBuilder(1 << 24);
    String last = null;
    for (int c = 0; c <= 0x10FFFF; c++) {
      String cat = category(c);
      if (!cat.equals(last)) out.append("C ").append(Integer.toHexString(c)).append(' ').append(cat).append('\n');
      last = cat;
      int lower = Character.toLowerCase(c);
      if (lower != c) out.append("L ").append(Integer.toHexString(c)).append(' ').append(Integer.toHexString(lower)).append('\n');
      if (cat.startsWith("L") || cat.equals("Nd")) {
        String name = Character.getName(c);
        out.append("N ").append(Integer.toHexString(c)).append(' ').append(name == null ? "" : name.split(" ", 2)[0]).append('\n');
      }
    }
    // U+1FAE8 (Unicode 15.0) is assigned at 15.0; U+1FAE9 (16.0) is not
    out.append("V ").append(System.getProperty("java.version")).append(' ')
        .append(Character.isDefined(0x1FAE8) && !Character.isDefined(0x1FAE9) ? "15.0" : "not 15.0").append('\n');
    System.out.print(out);
  }
}
