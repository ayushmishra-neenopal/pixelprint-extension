import { mkdtemp, readFile, rm } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join, posix } from 'node:path';
import JSZip from 'jszip';
import { DOMParser, onErrorStopParsing } from '@xmldom/xmldom';

const drawing = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const presentation = 'http://schemas.openxmlformats.org/presentationml/2006/main';
const officeRelations = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const packageRelations = 'http://schemas.openxmlformats.org/package/2006/relationships';
const parser = new DOMParser({ onError: onErrorStopParsing });

async function readPart(part) {
  return parser.parseFromString(await part.async('string'), 'application/xml');
}

export async function readFullWorksheetImages(connection, names) {
  const folder = await mkdtemp(join(tmpdir(), 'tableau-ppt-'));
  const filePath = join(folder, 'workbook.pptx');
  try {
    // Tableau's workbook PowerPoint export lays out worksheets independently of the viewport.
    await connection.post('/v0/workbook:exportAs', { filePath, format: 'powerpoint' }, 180_000);
    const zip = await JSZip.loadAsync(await readFile(filePath));
    const pictures = new Map();
    for (const part of zip.file(/^ppt\/slides\/slide\d+\.xml$/)) {
      const slide = await readPart(part);
      const picture = slide.getElementsByTagNameNS(presentation, 'pic');
      if (picture.length !== 1) continue;
      const name = picture[0].getElementsByTagNameNS(presentation, 'cNvPr')[0]?.getAttribute('descr');
      if (!names.has(name)) continue;
      const embed = picture[0].getElementsByTagNameNS(drawing, 'blip')[0]?.getAttributeNS(officeRelations, 'embed');
      const rels = zip.file(`ppt/slides/_rels/${posix.basename(part.name)}.rels`);
      if (!embed || !rels) continue;
      const relationships = await readPart(rels);
      const image = Array.from(relationships.getElementsByTagNameNS(packageRelations, 'Relationship')).find(
        (node) => node.getAttribute('Id') === embed && node.getAttribute('Type') === `${officeRelations}/image`
          && node.getAttribute('TargetMode') !== 'External',
      );
      const target = image && posix.resolve('/ppt/slides', image.getAttribute('Target')).slice(1);
      if (!target || !/^ppt\/media\/[^/]+\.png$/i.test(target) || !zip.file(target)) continue;
      // Match the sheet's exact name from Tableau's picture alt text. An ambiguous name is unusable.
      pictures.set(name, pictures.has(name) ? undefined : zip.file(target));
    }
    const images = new Map();
    for (const [name, part] of pictures) {
      if (part) images.set(name, await part.async('nodebuffer'));
    }
    return images;
  } finally {
    await rm(folder, { recursive: true, force: true });
  }
}
