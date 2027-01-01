import { text } from 'node:stream/consumers';
import { DOMParser } from '@xmldom/xmldom';
import yauzl from 'yauzl';

export async function readPart(file, part) {
  const zip = await yauzl.openPromise(file);
  try {
    for await (const entry of zip.eachEntry()) {
      if (entry.fileName !== part) continue;
      const xml = await text(await zip.openReadStreamPromise(entry));
      return new DOMParser({
        onError(level, message) {
          throw new Error(`${part} ${level}: ${message}`);
        },
      }).parseFromString(xml, 'application/xml');
    }
    throw new Error(`${file} 缺少 ${part}`);
  } finally {
    zip.close();
  }
}
