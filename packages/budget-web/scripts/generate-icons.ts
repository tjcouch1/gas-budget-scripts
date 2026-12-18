// One-off helper that writes the PWA PNG icons (public/icon-192.png, icon-512.png, and the test
// site's amber icon-test-192.png, icon-test-512.png with a "test" band) without extra dependencies. The committed PNGs are the output; rerun only to change the design.
import { deflateSync } from "node:zlib";
import { writeFileSync } from "node:fs";
import { fileURLToPath } from "node:url";
import path from "node:path";

const crcTable = Array.from({ length: 256 }, (_, n) => {
  let c = n;
  for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
  return c >>> 0;
});
function crc32(buf: Buffer): number {
  let c = 0xffffffff;
  for (const b of buf) c = crcTable[(c ^ b) & 0xff] ^ (c >>> 8);
  return (c ^ 0xffffffff) >>> 0;
}
function chunk(type: string, data: Buffer): Buffer {
  const len = Buffer.alloc(4);
  len.writeUInt32BE(data.length);
  const body = Buffer.concat([Buffer.from(type), data]);
  const crc = Buffer.alloc(4);
  crc.writeUInt32BE(crc32(body));
  return Buffer.concat([len, body, crc]);
}

function inRoundRect(
  x: number,
  y: number,
  x0: number,
  y0: number,
  x1: number,
  y1: number,
  r: number,
) {
  if (x < x0 || x > x1 || y < y0 || y > y1) return false;
  const cx = Math.min(Math.max(x, x0 + r), x1 - r);
  const cy = Math.min(Math.max(y, y0 + r), y1 - r);
  return (x - cx) ** 2 + (y - cy) ** 2 <= r * r;
}

function render(size: number, test = false): Buffer {
  const teal = test ? [180, 83, 9] : [15, 118, 110];
  const band = [28, 25, 23];
  const light = [240, 253, 250];
  const s = size / 512;
  const raw = Buffer.alloc((size * 4 + 1) * size);
  for (let y = 0; y < size; y++) {
    raw[y * (size * 4 + 1)] = 0;
    for (let x = 0; x < size; x++) {
      const px = x / s;
      const py = y / s;
      let color = teal; // full-bleed background so the icon is maskable-safe
      if (inRoundRect(px, py, 96, 150, 416, 362, 28)) {
        color = light;
        if (py >= 188 && py <= 212) color = teal;
        if (inRoundRect(px, py, 132, 290, 242, 322, 8)) color = teal;
      }
      // Test site: a dark band across the lower card, inside the maskable safe zone
      if (test && py >= 384 && py <= 420 && px >= 96 && px <= 416) color = band;
      const o = y * (size * 4 + 1) + 1 + x * 4;
      raw[o] = color[0];
      raw[o + 1] = color[1];
      raw[o + 2] = color[2];
      raw[o + 3] = 255;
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

const publicDir = path.join(
  path.dirname(fileURLToPath(import.meta.url)),
  "..",
  "public",
);
for (const size of [192, 512]) {
  writeFileSync(path.join(publicDir, `icon-${size}.png`), render(size));
  writeFileSync(
    path.join(publicDir, `icon-test-${size}.png`),
    render(size, true),
  );
}
