// CR-036 section 2.6.3, D11: the code pages a metafile's text records are decoded in, as JDK 21's charsets decode them
// through Apache POI's call in docx4j (new String(byte[], Charset)). Every expected string here is Java's answer, from
// scripts/CodePages.java; scripts/generate-code-pages.mjs --check holds every pair of every page and random strings to
// Java, by hand, since it needs a JDK.
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { fileURLToPath } from 'node:url';
import { decodeCodePage, decodeWindows1252 } from '../dist/model/text/codePages.mjs';
import { charsetDecoder, decode as decodeHtml } from '../dist/model/text/InspectPayloads.mjs';

const here = dirname(fileURLToPath(import.meta.url));
const decode = (charset, ...bytes) => decodeCodePage(charset, Uint8Array.from(bytes));

test('each table says it was generated from JDK 21 through POI\'s call', () => {
  for (const page of ['singleByte', 'windows-31j', 'x-windows-949', 'x-Johab', 'GBK', 'x-windows-950']) {
    const header = readFileSync(join(here, '..', 'src', 'model', 'text', `codePages.${page}.generated.mts`), 'utf8').split('\n\n')[0];
    assert.match(header, /^\/\/ {3}openjdk version "21\./m, page);
    assert.match(header, /new String\(byte\[\], Charset\.forName\(/, page);
    assert.match(header, /make\/data\/charsetmapping\//, page);
  }
});

test('each page decodes its known characters', async () => {
  assert.equal(await decode('windows-31j', 0x87, 0x40), '①'); // ①, NEC row 13, in cp932 and not Shift_JIS
  assert.equal(await decode('x-windows-949', 0x81, 0x41), '갂'); // 갂, Windows' extension to EUC-KR
  assert.equal(await decode('GBK', 0xa3, 0xa0), ''); // private use in Java, U+3000 in GB18030-2022
  assert.equal(await decode('x-Johab', 0x88, 0x61), '가'); // 가
  assert.equal(await decode('x-Johab', 0x88, 0x61, 0xd9, 0x31), '가　');
  assert.equal(await decode('x-Johab', 0xd9, 0xe6), '€'); // KS X 1001:1998's euro sign
  assert.equal(await decode('x-windows-950', 0xa1, 0x40), '　');
  assert.equal(await decode('windows-31j', 0x5c, 0x7e), '\\~');
  assert.equal(await decode('x-Johab', 0x5c), '\\');
});

test('windows-1252 without waiting is the same page, whatever the runtime\'s TextDecoder makes of the label (Node 20 reads ISO-8859-1)', async () => {
  const every = Uint8Array.from({ length: 256 }, (_, i) => i);
  assert.equal(decodeWindows1252(every), await decodeCodePage('windows-1252', every));
  const long = new Uint8Array(20000).fill(0x93);
  assert.equal(decodeWindows1252(long), '\u201C'.repeat(20000));
  // an HTML chunk's, by the labels an HTML reader takes for it, and where it names none and isn't UTF-8
  for (const label of ['windows-1252', 'ISO-8859-1', 'latin1']) assert.equal(charsetDecoder(label).decode(Uint8Array.of(0x80, 0x93)), '\u20AC\u201C', label);
  assert.equal(decodeHtml(Uint8Array.of(0x93, 0x61, 0x94)), '\u201Ca\u201D');
});

test('a single-byte page gives U+FFFD where the JDK has no character', async () => {
  assert.equal(await decode('windows-1252', 0x81), '�');
  assert.equal(await decode('windows-1252', 0x80, 0x81, 0x9d), '€��');
  assert.equal(await decode('windows-1250', 0x8a, 0x81), 'Š�');
  assert.equal(await decode('windows-1251', 0xc0, 0x98), 'А�');
  assert.equal(await decode('windows-1253', 0xc1, 0xaa), 'Α�');
  assert.equal(await decode('windows-1254', 0xd0, 0x8e), 'Ğ�');
  assert.equal(await decode('windows-1255', 0xe0, 0xca), 'א�');
  assert.equal(await decode('windows-1256', 0xc7, 0x81), 'اپ'); // no byte undefined
  assert.equal(await decode('windows-1257', 0xc0, 0xa1), 'Ą�');
  assert.equal(await decode('windows-1258', 0xd2, 0xec, 0x81), '̉́�');
  assert.equal(await decode('x-windows-874', 0xa1, 0xdb), 'ก�');
  assert.equal(await decode('x-MacRoman', 0x80, 0xdb), 'Ä€'); // no byte undefined
  for (const page of ['windows-1250', 'windows-1251', 'windows-1252', 'windows-1253', 'windows-1254', 'windows-1255',
    'windows-1256', 'windows-1257', 'windows-1258', 'x-windows-874', 'x-MacRoman']) {
    assert.equal(await decode(page, 0x00, 0x41, 0x7f), '\u0000A\u007F', page);
  }
});

// Each double-byte page's shapes: a pair gives a character, or one U+FFFD for both bytes, or U+FFFD with the second
// byte read again, which then gives a character, or as a lead byte at the end U+FFFD, or as a lead byte a character with
// the byte after it.
const SHAPES = [
  // page, bytes, Java's answer, the shape
  ['windows-31j', [0x81, 0x40], '　', 'a character'],
  ['windows-31j', [0x81, 0xeb], '�', 'one U+FFFD for both'],
  ['windows-31j', [0x81, 0x31], '�1', 'U+FFFD, then the trail byte read again'],
  ['windows-31j', [0x81, 0xe9], '��', 'U+FFFD, then the trail byte a lead byte at the end'],
  ['windows-31j', [0x81, 0xe9, 0x40], '�顱', 'U+FFFD, then the trail byte a lead byte with the byte after it'],
  ['windows-31j', [0x81, 0x40, 0x81], '　�', 'a character, then a lead byte at the end'],
  ['windows-31j', [0xa1, 0x81], '｡�', 'a single-byte character, then a lead byte at the end'],
  ['x-windows-949', [0x81, 0x41], '갂', 'a character'],
  ['x-windows-949', [0x81, 0x80], '�', 'one U+FFFD for both'],
  ['x-windows-949', [0x81, 0x31], '�1', 'U+FFFD, then the trail byte read again'],
  ['x-windows-949', [0xa2, 0xe8], '��', 'U+FFFD, then the trail byte a lead byte at the end'],
  ['x-windows-949', [0xa2, 0xe8, 0xa1], '�烏', 'U+FFFD, then the trail byte a lead byte with the byte after it'],
  ['x-windows-949', [0x81, 0x41, 0x81], '갂�', 'a character, then a lead byte at the end'],
  ['x-Johab', [0x84, 0x44], 'ㄳ', 'a character'],
  ['x-Johab', [0x84, 0x80], '�', 'one U+FFFD for both'],
  ['x-Johab', [0x84, 0x31], '�1', 'U+FFFD, then the trail byte read again'],
  ['x-Johab', [0x84, 0x84], '��', 'U+FFFD, then the trail byte a lead byte at the end'],
  ['x-Johab', [0x84, 0x84, 0x44], '�ㄳ', 'U+FFFD, then the trail byte a lead byte with the byte after it'],
  ['x-Johab', [0x84, 0x44, 0x84], 'ㄳ�', 'a character, then a lead byte at the end'],
  ['GBK', [0x81, 0x40], '丂', 'a character'],
  ['GBK', [0x81, 0xff], '�', 'one U+FFFD for both'],
  ['GBK', [0x81, 0x31], '�1', 'U+FFFD, then the trail byte read again'],
  ['GBK', [0x81, 0x40, 0x81], '丂�', 'a character, then a lead byte at the end'],
  ['GBK', [0x80], '�', 'a single byte with no character (€ in Node\'s gbk)'],
  ['x-windows-950', [0x81, 0x40], '', 'a character'],
  ['x-windows-950', [0x81, 0x80], '�', 'one U+FFFD for both'],
  ['x-windows-950', [0x81, 0x31], '�1', 'U+FFFD, then the trail byte read again'],
  ['x-windows-950', [0x81, 0x81], '��', 'U+FFFD, then the trail byte a lead byte at the end'],
  ['x-windows-950', [0x81, 0x81, 0x40], '�', 'U+FFFD, then the trail byte a lead byte with the byte after it'],
  ['x-windows-950', [0x81, 0x40, 0x81], '�', 'a character, then a lead byte at the end'],
  ['x-windows-950', [0xff], '�', 'a single byte with no character'],
];

test("each double-byte page's malformed shapes, as Java decodes them", async () => {
  for (const [page, bytes, expected, shape] of SHAPES) {
    assert.equal(await decode(page, ...bytes), expected, `${page} ${bytes.map((b) => b.toString(16)).join(' ')}: ${shape}`);
  }
});

test('a lead byte at the end is one U+FFFD', async () => {
  for (const [page, lead] of [['windows-31j', 0x81], ['x-windows-949', 0x81], ['x-Johab', 0x84], ['GBK', 0x81], ['x-windows-950', 0x81]]) {
    assert.equal(await decode(page, lead), '�', page);
    assert.equal(await decode(page, 0x41, lead), 'A�', page);
  }
});

test('UTF-16LE as Java decodes it, not as TextDecoder does', async () => {
  assert.equal(await decode('UTF-16LE', 0x41, 0x00, 0x42), 'A�'); // an odd length
  assert.equal(await decode('UTF-16LE', 0x41), '�');
  assert.equal(await decode('UTF-16LE', 0x3d, 0xd8, 0x00, 0xde), '😀'); // a pair
  assert.equal(await decode('UTF-16LE', 0x00, 0xd8), '�'); // a lone high surrogate at the end
  assert.equal(await decode('UTF-16LE', 0x00, 0xd8, 0x42), '�'); // and an odd byte: one U+FFFD
  assert.equal(await decode('UTF-16LE', 0x00, 0xdc, 0x41, 0x00), '�A'); // a lone low surrogate
  // a high surrogate before a unit that is no low surrogate: one U+FFFD for both, where TextDecoder reads 'A' again
  assert.equal(await decode('UTF-16LE', 0x00, 0xd8, 0x41, 0x00), '�');
  assert.equal(new TextDecoder('utf-16le').decode(Uint8Array.of(0x00, 0xd8, 0x41, 0x00)), '�A');
  assert.equal(await decode('UTF-16LE', 0x00, 0xd8, 0x00, 0xd8, 0x00, 0xdc), '��');
  assert.equal(await decode('UTF-16LE', 0x00, 0xd8, 0x41, 0x00, 0x42), '��');
  // a byte order mark kept, where TextDecoder drops it; U+FFFE kept
  assert.equal(await decode('UTF-16LE', 0xff, 0xfe, 0x41, 0x00), '﻿A');
  assert.equal(new TextDecoder('utf-16le').decode(Uint8Array.of(0xff, 0xfe, 0x41, 0x00)), 'A');
  assert.equal(await decode('UTF-16LE', 0xfe, 0xff, 0x41, 0x00), '￾A');
});

test('nothing decodes to nothing, and a long string decodes whole', async () => {
  for (const page of ['windows-1252', 'windows-31j', 'UTF-16LE']) assert.equal(await decode(page), '', page);
  assert.equal(await decodeCodePage('windows-1252', new Uint8Array(20000).fill(0x80)), '€'.repeat(20000));
  const pairs = new Uint8Array(40001);
  for (let i = 0; i < 40000; i += 2) pairs.set([0x87, 0x40], i);
  pairs[40000] = 0x87;
  assert.equal(await decodeCodePage('windows-31j', pairs), `${'①'.repeat(20000)}�`);
  const units = new Uint8Array(30000);
  for (let i = 0; i < 30000; i += 2) units.set([0x41, 0x00], i);
  assert.equal(await decodeCodePage('UTF-16LE', units), 'A'.repeat(15000));
});

test('a page asked for by several calls at once decodes alike for each', async () => {
  const answers = await Promise.all(Array.from({ length: 8 }, () => decode('x-windows-950', 0xa4, 0x40)));
  assert.deepEqual(answers, Array(8).fill('一'));
});

test('an unknown charset is refused', async () => {
  for (const name of ['windows-1252x', 'Windows-1252', 'Shift_JIS', 'MS932', 'UTF-8', 'utf-16le', 'toString', '__proto__', '']) {
    await assert.rejects(decode(name, 0x41), RangeError, name);
  }
  assert.equal(await decode('windows-1252', 0x41), 'A'); // a refusal leaves the pages alone
});
