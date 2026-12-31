// The `w:numFmt`s that count in another script: alphabets, digits, counting words and enclosed characters. Every rule here gives
// Word 365's own label, 0 to 32766 (the rounds core-ts-number-formats and core-ts-numfmt-2, in `test/number-formats/`; CR-001 sections 32 and 33),
// Word's odd ones past a format's own range among them. Word puts U+200C before each `arabicAbjad` letter and U+200F before a `hebrew2`
// label; they steer the display alone and are left out, as docx4j leaves them out of `arabicAlpha`'s (WD REQ-510's NOTE of 0.116).
import type { LabelFormatter } from './formats.mjs';

/** The characters, or the words apart by spaces, of a set. */
const setOf = (all: string): string[] => (all.includes(' ') ? all.split(' ') : Array.from(all));

/**
 * docx4j `NumberFormatAlphabet`: the n-th letter up to the alphabet's length, then that letter repeated - after z comes aa, bb, cc,
 * not ab (ECMA-376 17.18.59, and Word). Given `restartsAfter`, the count starts again after that value, as Word's do: 780 for a to z,
 * each letter by then written 30 times.
 */
export function alphabet(letters: string, restartsAfter = Infinity): LabelFormatter {
  const glyphs = setOf(letters);
  return (value) => {
    if (value < 1) throw new RangeError(`No letter for ${value}`);
    const n = restartsAfter === Infinity ? value - 1 : (value - 1) % restartsAfter;
    return glyphs[n % glyphs.length]!.repeat(Math.floor(n / glyphs.length) + 1);
  };
}

/** docx4j `NumberFormatDigits`: a decimal label in another script's digits. */
export function digits(ten: string): LabelFormatter {
  const glyphs = Array.from(ten);
  if (glyphs.length !== 10) throw new Error('ten digits expected');
  return (value) => String(value).replace(/[0-9]/g, (c) => glyphs[c.charCodeAt(0) - 48]!);
}

/** A sequence that starts again after its last: aiueo, iroha, ganada. Word writes 0 in decimal. */
function cycle(all: string): LabelFormatter {
  const glyphs = setOf(all);
  return (value) => {
    if (value < 1) throw new RangeError(`No label for ${value}`);
    return glyphs[(value - 1) % glyphs.length]!;
  };
}

/** A set of characters for 1 to its length, and decimal past them: ⑴ to ⒇, 甲 to 癸. */
function enclosed(all: string): LabelFormatter {
  const glyphs = setOf(all);
  return (value) => {
    if (value < 1 || value > glyphs.length) throw new RangeError(`Numbers must be in range 1-${glyphs.length}`);
    return glyphs[value - 1]!;
  };
}

/** What an East Asian counting system says of a number: its digits 1 to 9, the units for 10, 100, 1000 and 10000, and its habits. */
interface Counting {
  readonly digits: string;
  readonly units: string;
  readonly zero: string;
  /** What stands for the zeros between two digits (一百零一); none where they are passed over. */
  readonly gap?: string;
  /** Whether a 1 is written before the unit of 10 to `power`, given whether anything stands before it. */
  readonly one: (power: number, first: boolean) => boolean;
}

function counting({ digits: ones, units, zero, gap = '', one }: Counting): LabelFormatter {
  const [names, places] = [Array.from(ones), ['', ...Array.from(units)]];
  return (value) => {
    if (value < 0 || value > 99999) throw new RangeError(`No label for ${value}`);
    if (value === 0) return zero;
    let out = '';
    let skipped = false;
    const written = String(value);
    for (let i = 0; i < written.length; i++) {
      const [digit, power] = [Number(written[i]), written.length - 1 - i];
      if (digit === 0) { skipped = true; continue; }
      if (skipped) out += gap;
      skipped = false;
      if (digit > 1 || power === 0 || one(power, out === '')) out += names[digit - 1];
      out += places[power];
    }
    return out;
  };
}

/** 十, 十一, 二十一, but 一百一十: the one goes before a leading ten alone. */
const unlessLeadingTen = (power: number, first: boolean): boolean => power !== 1 || !first;
/** 百, 千, 一万, 一万一千: the one is written before 万, and before 千 only after 万. */
const japaneseOne = (power: number, first: boolean): boolean => power === 4 || (power === 3 && !first);

const LOWER = '一二三四五六七八九';
const CIRCLE_DIGITS = digits(`○${LOWER}`);

/** Word's `chineseCounting` and `taiwaneseCounting`: 十, 二十一 below 100, and digit by digit from it, 一○○ (`fromHundred`). */
function belowHundredCounted(zero: string): LabelFormatter {
  const small = counting({ digits: LOWER, units: '十百千万', zero, one: unlessLeadingTen });
  return (value) => (value < 100 ? small(value) : CIRCLE_DIGITS(value));
}

/**
 * docx4j `NumberFormatJapaneseCounting`: `japaneseCounting`, and Word's custom format `一, 二, 三, ...`, which it numbers
 * alike. No zeros. The custom format's 0 wasn't measured.
 */
export const japaneseCounting: LabelFormatter = counting({ digits: LOWER, units: '十百千万', zero: '〇', one: japaneseOne });

const koreanCounting = counting({ digits: '일이삼사오육칠팔구', units: '십백천만', zero: '영', one: (power, first) => power === 3 && !first });

const KOREAN_ONES = ['', ...setOf('하나 둘 셋 넷 다섯 여섯 일곱 여덟 아홉')];
const KOREAN_TENS = ['', ...setOf('열 스물 서른 마흔 쉰 예순 일흔 여든 아흔')];

/** Korean's own numbers to 99, and as `koreanCounting` from 100. */
function koreanLegal(value: number): string {
  if (value < 1) throw new RangeError(`No Korean number for ${value}`);
  return value < 100 ? KOREAN_TENS[Math.floor(value / 10)]! + KOREAN_ONES[value % 10]! : koreanCounting(value);
}

const THAI_ONES = ['', ...setOf('หนึ่ง สอง สาม สี่ ห้า หก เจ็ด แปด เก้า')];
const THAI_UNITS = setOf('สิบ ร้อย พัน หมื่น');

/** Thai words: a last 1 after anything is เอ็ด, 20 is ยี่สิบ, and 10 has no one before it. */
function thaiCounting(value: number): string {
  if (value < 0 || value > 99999) throw new RangeError(`No Thai words for ${value}`);
  if (value === 0) return 'ศูนย์';
  const written = String(value);
  let out = '';
  for (let i = 0; i < written.length; i++) {
    const [digit, power] = [Number(written[i]), written.length - 1 - i];
    if (digit === 0) continue;
    if (power === 0) out += digit === 1 && value > 1 ? 'เอ็ด' : THAI_ONES[digit]!;
    else out += (power === 1 && digit <= 2 ? ['', 'ยี่'][digit - 1]! : THAI_ONES[digit]!) + THAI_UNITS[power - 1]!;
  }
  return out;
}

/** Hindi's own words for 1 to 99. */
const HINDI = ['', ...(
  'एक दो तीन चार पाँच छः सात आठ नौ दस ग्यारह '
  + 'बारह तेरह चौदह पंद्रह सोलह सत्रह अठ्ठारह उन्नीस बीस इक्कीस बाईस '
  + 'तेईस चौबीस पच्चीस छब्बीस सत्ताईस अठ्ठाईस उन्तीस तीस इक्तीस बत्तीस तैंतीस '
  + 'चौंतीस पैंतीस छतीस सैंतीस अड़तीस उन्तालीस चालीस इक्तालीस बयालीस तैतालीस चवालीस '
  + 'पैंतालीस छियालीस सत्तालीस अड़तालीस उन्चास पचास इकावन बावन तिरपन चौवन पचपन '
  + 'छप्पन सत्तावन अठ्ठावन उनसठ साठ इकसठ बासठ तिरसठ चौंसठ पैंसठ छियासठ '
  + 'सड़सठ अड़सठ उनहत्तर सत्तर एकहत्तर बहत्तर तिहत्तर चौहत्तर पछत्तर छिहत्तर सतहत्तर '
  + 'अठहत्तर उन्नासी अस्सी इक्यासी बयासी तिरासी चौरासी पचासी छियासी सत्तासी अठ्ठासी '
  + 'नवासी नब्बे इक्यानवे बानवे तिरानवे चौरानवे पछानवे छ्यानवे सत्तानवे अठ्ठानवे निन्यानवे'
).split(' ')];

/** Hindi words, to 9999; past it Word starts again at one, so its 10000 is एक. */
function hindiCounting(value: number): string {
  if (value < 0) throw new RangeError(`No Hindi words for ${value}`);
  if (value === 0) return 'शून्य';
  const n = (value - 1) % 9999 + 1;
  const [thousands, hundreds, rest] = [Math.floor(n / 1000), Math.floor(n / 100) % 10, n % 100];
  return [thousands > 0 ? `${HINDI[thousands]} हजार` : '', hundreds > 0 ? `${HINDI[hundreds]} सौ` : '', HINDI[rest]!].filter((s) => s !== '').join(' ');
}

/** Vietnamese's digits, each tone a character of its own after its letter, as Word writes them. */
const VIETNAMESE = ['', ...setOf('m\u00f4\u0323t hai ba b\u00f4\u0301n n\u0103m sa\u0301u ba\u0309y ta\u0301m chi\u0301n')];

/** Vietnamese words, to 999; past it Word leaves the thousands out, and has "one thousand" for each whole one, 5000 too. */
function vietnameseCounting(value: number): string {
  if (value < 0) throw new RangeError(`No Vietnamese words for ${value}`);
  if (value === 0) return 'kh\u00f4ng';
  const [hundreds, tens, ones] = [Math.floor(value / 100) % 10, Math.floor(value / 10) % 10, value % 10];
  if (hundreds + tens + ones === 0) return `${VIETNAMESE[1]} nga\u0300n`;
  const out: string[] = [];
  if (hundreds > 0) out.push(VIETNAMESE[hundreds]!, 'tr\u0103m');
  if (tens === 1) out.push('m\u01b0\u01a1\u0300i');
  else if (tens > 1) out.push(VIETNAMESE[tens]!, 'm\u01b0\u01a1i');
  else if (hundreds > 0 && ones > 0) out.push('le\u0309');
  if (ones === 1 && tens > 1) out.push('m\u00f4\u0301t');
  else if (ones === 5 && tens > 0) out.push('l\u0103m');
  else if (ones > 0) out.push(VIETNAMESE[ones]!);
  return out.join(' ');
}

const HEBREW_ONES = ['', ...Array.from('אבגדהוזחט')];
const HEBREW_TENS = ['', ...Array.from('יכלמנסעפצ')];
const HEBREW_HUNDREDS = ['', ...Array.from('קרש')];
const HEBREW_LETTERS = Array.from('אבגדהוזחטיכלמנסעפצקרשת');

/** Where Word starts its Hebrew and `arabicAbjad` counts again. */
const HEBREW_RESTART = 392;

/** docx4j `NumberFormatHebrew1`: Hebrew numerals, טו and טז for 15 and 16, no gershayim; from א again after 392, as Word has it. */
export function hebrew1(value: number): string {
  if (value < 1) throw new RangeError(`No Hebrew numeral for ${value}`);
  const n = (value - 1) % HEBREW_RESTART + 1;
  const [hundreds, rest] = [HEBREW_HUNDREDS[Math.floor(n / 100)]!, n % 100];
  if (rest === 15 || rest === 16) return hundreds + (rest === 15 ? 'טו' : 'טז');
  return hundreds + HEBREW_TENS[Math.floor(rest / 10)]! + HEBREW_ONES[rest % 10]!;
}

/** The Hebrew alphabet, a ת before the letter for each time through it: א ... ת, תא ... תת, תתא. */
function hebrew2(value: number): string {
  if (value < 1) throw new RangeError(`No Hebrew letter for ${value}`);
  const n = (value - 1) % HEBREW_RESTART;
  return 'ת'.repeat(Math.floor(n / HEBREW_LETTERS.length)) + HEBREW_LETTERS[n % HEBREW_LETTERS.length]!;
}

const STEMS = Array.from('甲乙丙丁戊己庚辛壬癸');
const BRANCHES = Array.from('子丑寅卯辰巳午未申酉戍亥');          // Word's eleventh is 戍 (U+620D)

/** Consecutive characters: ⑴ to ⒇. */
const block = (first: number, count: number): string => Array.from({ length: count }, (_, i) => String.fromCodePoint(first + i)).join('');

/** The formats by their `w:numFmt`. */
export const SCRIPT_FORMATS = {
  thaiLetters: alphabet('กขคงจฉชซฌญฎฏฐฑฒณดตถทธนบปผฝพฟภมยรลวศษสหฬอฮ', 1230),              // Word leaves out ฃ, ฅ and ฆ
  hebrew1,
  hebrew2,
  arabicAbjad: alphabet('أبجدهوزحطيكلمنسعفصقرشتثخذضظغ', HEBREW_RESTART),
  // Word's `hindiVowels` are the consonants, and its `hindiConsonants` the vowels; both start again after 304
  hindiVowels: alphabet('क ख ग घ ङ च छ ज झ ञ ट ठ ड ढ ण त थ द ध न ऩ प फ ब भ म य र ऱ ल ळ ऴ व श ष स ह', 304),
  hindiConsonants: alphabet('अ आ इ ई उ ऊ ऋ ऌ ऍ ऎ ए ऐ ऑ ऒ ओ औ अं अः', 304),
  thaiCounting,
  hindiCounting,
  vietnameseCounting,
  chineseCounting: belowHundredCounted('○'),
  taiwaneseCounting: belowHundredCounted('○'),
  chineseCountingThousand: counting({ digits: LOWER, units: '十百千万', zero: '〇', gap: '〇', one: unlessLeadingTen }),
  chineseLegalSimplified: counting({ digits: '壹贰叁肆伍陆柒捌玖', units: '拾佰仟萬', zero: '零', gap: '零', one: () => true }),   // 萬, not 万
  taiwaneseCountingThousand: counting({ digits: LOWER, units: '十百千萬', zero: '零', gap: '零', one: unlessLeadingTen }),
  ideographLegalTraditional: counting({ digits: '壹貳參肆伍陸柒捌玖', units: '拾佰仟萬', zero: '零', gap: '零', one: () => true }),
  ideographDigital: digits(`〇${LOWER}`),
  taiwaneseDigital: CIRCLE_DIGITS,
  japaneseCounting,
  japaneseLegal: counting({ digits: '壱弐参四伍六七八九', units: '拾百阡萬', zero: '〇', one: () => true }),
  // Word writes no label at all from 10000
  japaneseDigitalTenThousand: (value: number): string => (value < 10000 ? digits(`〇${LOWER}`)(value) : ''),
  koreanCounting,
  koreanLegal,
  koreanDigital: digits('영일이삼사오육칠팔구'),
  // the label of 0 is U+F9B2, a compatibility form of 零, and a 0 in any other number 零 itself
  koreanDigital2: (value: number): string => (value === 0 ? '\uf9b2' : digits(`零${LOWER}`)(value)),
  aiueo: cycle('ｱｲｳｴｵｶｷｸｹｺｻｼｽｾｿﾀﾁﾂﾃﾄﾅﾆﾇﾈﾉﾊﾋﾌﾍﾎﾏﾐﾑﾒﾓﾔﾕﾖﾗﾘﾙﾚﾛﾜｦﾝ'),
  aiueoFullWidth: cycle('アイウエオカキクケコサシスセソタチツテトナニヌネノハヒフヘホマミムメモヤユヨラリルレロワヲン'),
  iroha: cycle('ｲﾛﾊﾆﾎﾍﾄﾁﾘﾇﾙｦﾜｶﾖﾀﾚｿﾂﾈﾅﾗﾑｳヰﾉｵｸﾔﾏｹﾌｺｴﾃｱｻｷﾕﾒﾐｼヱﾋﾓｾｽﾝ'),
  irohaFullWidth: cycle('イロハニホヘトチリヌルヲワカヨタレソツネナラムウヰノオクヤマケフコエテアサキユメミシヱヒモセスン'),
  ganada: cycle('가나다라마바사아자차카타파하'),
  chosung: cycle('ㄱㄴㄷㄹㅁㅂㅅㅇㅈㅊㅋㅌㅍㅎ'),
  decimalEnclosedCircle: enclosed(block(0x2460, 20)),
  decimalEnclosedCircleChinese: enclosed(block(0x2460, 10)),
  decimalEnclosedFullstop: enclosed(block(0x2488, 20)),
  decimalEnclosedParen: enclosed(block(0x2474, 20)),
  ideographEnclosedCircle: enclosed(block(0x3220, 10)),
  ideographTraditional: enclosed(STEMS.join('')),
  ideographZodiac: enclosed(BRANCHES.join('')),
  ideographZodiacTraditional: cycle(Array.from({ length: 60 }, (_, i) => STEMS[i % 10]! + BRANCHES[i % 12]!).join(' ')),
} as const satisfies Record<string, LabelFormatter>;
