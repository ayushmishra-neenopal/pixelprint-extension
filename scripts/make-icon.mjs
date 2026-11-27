// Generates the 70x70 PNG icon Tableau requires in the .trex <icon> element
// (a navy tile with a white "printed page"), and prints it as base64.
// Usage: node scripts/make-icon.mjs [out.png] [--rgb]
// --rgb writes a PNG without an alpha channel (used for the PDF logo: pdfmake decodes
// alpha PNGs in a Web Worker, which is slower and unavailable in Node).
import { writeFileSync } from 'node:fs';
import { deflateSync, crc32 } from 'node:zlib';

const SIZE = 70;
const NAVY = [0x1f, 0x4e, 0x79, 255];
const WHITE = [255, 255, 255, 255];
const LINE = [0x9f, 0xb6, 0xcd, 255];

function pixel(x, y) {
  const inPage = x >= 20 && x < 50 && y >= 12 && y < 58;
  if (!inPage) return NAVY;
  const isTextLine = x >= 25 && x < 45 && [20, 27, 34, 41, 48].includes(y);
  return isTextLine ? LINE : WHITE;
}

const RGB = process.argv.includes('--rgb');
const BPP = RGB ? 3 : 4;
const raw = Buffer.alloc((SIZE * BPP + 1) * SIZE);
for (let y = 0; y < SIZE; y++) {
  const row = y * (SIZE * BPP + 1);
  raw[row] = 0; // filter type: none
  for (let x = 0; x < SIZE; x++) Buffer.from(pixel(x, y).slice(0, BPP)).copy(raw, row + 1 + x * BPP);
}

function chunk(type, data) {
  const len = Buffer.alloc(4);
  len.writeUInt32BE(data.length);
  const body = Buffer.concat([Buffer.from(type, 'ascii'), data]);
  const crc = Buffer.alloc(4);
  crc.writeUInt32BE(crc32(body));
  return Buffer.concat([len, body, crc]);
}

const ihdr = Buffer.alloc(13);
ihdr.writeUInt32BE(SIZE, 0);
ihdr.writeUInt32BE(SIZE, 4);
ihdr[8] = 8; // bit depth
ihdr[9] = RGB ? 2 : 6; // colour type: RGB or RGBA

const png = Buffer.concat([
  Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]),
  chunk('IHDR', ihdr),
  chunk('IDAT', deflateSync(raw)),
  chunk('IEND', Buffer.alloc(0)),
]);

const outFile = process.argv.slice(2).find((a) => !a.startsWith('--'));
if (outFile) writeFileSync(outFile, png);
process.stdout.write(png.toString('base64'));
