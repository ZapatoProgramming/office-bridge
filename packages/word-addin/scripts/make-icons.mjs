// Generates the add-in's PNG icons at build time (no binaries in the repo): a blue tile with a page.
import { mkdirSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { fileURLToPath } from "node:url";
import { deflateSync } from "node:zlib";

const out = join(dirname(fileURLToPath(import.meta.url)), "..", "public", "assets");
mkdirSync(out, { recursive: true });

const CRC_TABLE = Array.from({ length: 256 }, (_, n) => {
  let c = n;
  for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
  return c >>> 0;
});
const crc32 = (buf) => {
  let c = 0xffffffff;
  for (const b of buf) c = CRC_TABLE[(c ^ b) & 0xff] ^ (c >>> 8);
  return (c ^ 0xffffffff) >>> 0;
};
const chunk = (type, data) => {
  const len = Buffer.alloc(4);
  len.writeUInt32BE(data.length);
  const td = Buffer.concat([Buffer.from(type), data]);
  const crc = Buffer.alloc(4);
  crc.writeUInt32BE(crc32(td));
  return Buffer.concat([len, td, crc]);
};

function png(size) {
  const blue = [0x2b, 0x57, 0x9a, 0xff];
  const white = [0xff, 0xff, 0xff, 0xff];
  const line = [0x9d, 0xb7, 0xe0, 0xff];
  const raw = Buffer.alloc((size * 4 + 1) * size);
  const r = Math.round(size * 0.18);
  for (let y = 0; y < size; y++) {
    raw[y * (size * 4 + 1)] = 0;
    for (let x = 0; x < size; x++) {
      const corner =
        (x < r && y < r && (r - x) ** 2 + (r - y) ** 2 > r * r) ||
        (x >= size - r && y < r && (x - (size - r - 1)) ** 2 + (r - y) ** 2 > r * r) ||
        (x < r && y >= size - r && (r - x) ** 2 + (y - (size - r - 1)) ** 2 > r * r) ||
        (x >= size - r && y >= size - r && (x - (size - r - 1)) ** 2 + (y - (size - r - 1)) ** 2 > r * r);
      const inPage = x >= size * 0.28 && x < size * 0.72 && y >= size * 0.2 && y < size * 0.8;
      const rowY = (y - size * 0.32) / (size * 0.1);
      const onLine = inPage && x >= size * 0.34 && x < size * 0.66 && rowY >= 0 && rowY % 1 < 0.35 && rowY < 4;
      const px = corner ? [0, 0, 0, 0] : onLine ? line : inPage ? white : blue;
      raw.set(px, y * (size * 4 + 1) + 1 + x * 4);
    }
  }
  const ihdr = Buffer.alloc(13);
  ihdr.writeUInt32BE(size, 0);
  ihdr.writeUInt32BE(size, 4);
  ihdr[8] = 8;
  ihdr[9] = 6;
  return Buffer.concat([
    Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]),
    chunk("IHDR", ihdr),
    chunk("IDAT", deflateSync(raw)),
    chunk("IEND", Buffer.alloc(0)),
  ]);
}

for (const size of [16, 32, 64, 80]) writeFileSync(join(out, `icon-${size}.png`), png(size));
console.log(`icons written to ${out}`);
