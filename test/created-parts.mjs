// createPackage()'s parts, by entry name, as they were when Word was given the inputs that are built from them and held to their SHA-1s:
// before CR-042 phase 3 (0.10.0) put w:themeFontLang in the settings part.
import { strFromU8, strToU8, unzipSync } from 'fflate';
import { WordprocessingMLPackage } from '../dist/index.mjs';

export async function createdParts() {
  const parts = unzipSync(await (await WordprocessingMLPackage.createPackage()).save());
  const settings = strFromU8(parts['word/settings.xml']);
  const stated = '<w:themeFontLang w:val="en-US"/>';
  if (!settings.includes(stated)) throw new Error('createPackage\'s settings part has changed');
  parts['word/settings.xml'] = strToU8(settings.replace(stated, ''));
  return parts;
}
