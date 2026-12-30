// The two documents test/fields/instructions.tsv's instructions are computed in: symbols-point.docx, whose settings record
// "." and "," and symbols-comma.docx, "," and ";" (w:decimalSymbol, w:listSeparator). `node test/fields/build.mjs` writes
// both, the same bytes each time.
import { writeFileSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { fileURLToPath } from 'node:url';
import { zipSync, strToU8 } from 'fflate';

const here = dirname(fileURLToPath(import.meta.url));
const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const RELS = 'http://schemas.openxmlformats.org/package/2006/relationships';
const OFFICE = 'application/vnd.openxmlformats-officedocument.';
const FMTID = '{D5CDD505-2E9C-101B-9397-08002B2CF9AE}';

const property = (pid, name, value) => `<property fmtid="${FMTID}" pid="${pid}" name="${name}"><vt:lpwstr>${value}</vt:lpwstr></property>`;

function document(decimal, list) {
  const parts = {
    '[Content_Types].xml': '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
      + '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
      + `<Override PartName="/word/document.xml" ContentType="${OFFICE}wordprocessingml.document.main+xml"/>`
      + `<Override PartName="/word/settings.xml" ContentType="${OFFICE}wordprocessingml.settings+xml"/>`
      + '<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>'
      + `<Override PartName="/docProps/custom.xml" ContentType="${OFFICE}custom-properties+xml"/></Types>`,
    '_rels/.rels': `<Relationships xmlns="${RELS}"><Relationship Id="rId1" Type="${R}/officeDocument" Target="word/document.xml"/>`
      + `<Relationship Id="rId2" Type="${RELS}/metadata/core-properties" Target="docProps/core.xml"/>`
      + `<Relationship Id="rId3" Type="${R}/custom-properties" Target="docProps/custom.xml"/></Relationships>`,
    'word/_rels/document.xml.rels': `<Relationships xmlns="${RELS}"><Relationship Id="rId1" Type="${R}/settings" Target="settings.xml"/></Relationships>`,
    'word/document.xml': `<w:document xmlns:w="${W}"><w:body><w:p><w:r><w:t>one two three</w:t></w:r></w:p></w:body></w:document>`,
    'word/settings.xml': `<w:settings xmlns:w="${W}"><w:decimalSymbol w:val="${decimal}"/><w:listSeparator w:val="${list}"/></w:settings>`,
    'docProps/core.xml': '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties"'
      + ' xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">'
      + '<dc:title>The big title</dc:title><dcterms:created xsi:type="dcterms:W3CDTF">2024-09-03T04:05:06Z</dcterms:created></cp:coreProperties>',
    'docProps/custom.xml': '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/custom-properties"'
      + ' xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">'
      + property(2, 'Money', 'about €-180,000.55 EUR') + property(3, 'Day', '13/04/2013') + property(4, 'Long Name', 'hello WORLD again') + '</Properties>',
  };
  const entries = {};
  for (const [name, xml] of Object.entries(parts)) entries[name] = strToU8(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n${xml}`);
  return zipSync(entries, { mtime: new Date(1980, 0, 1) });
}

writeFileSync(join(here, 'symbols-point.docx'), document('.', ','));
writeFileSync(join(here, 'symbols-comma.docx'), document(',', ';'));
