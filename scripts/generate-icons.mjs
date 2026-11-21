import fs from 'node:fs';
import path from 'node:path';
import zlib from 'node:zlib';

const outDir = path.resolve(process.cwd(), 'public', 'assets');
fs.mkdirSync(outDir, { recursive: true });

function crc32(buf) {
  let c = 0xffffffff;
  for (let i = 0; i < buf.length; i++) {
    c ^= buf[i];
    for (let k = 0; k < 8; k++) {
      c = (c >>> 1) ^ (0xedb88320 & -(c & 1));
    }
  }
  return (c ^ 0xffffffff) >>> 0;
}

function chunk(type, data) {
  const len = Buffer.alloc(4);
  len.writeUInt32BE(data.length, 0);
  const typeBuf = Buffer.from(type, 'ascii');
  const crcBuf = Buffer.alloc(4);
  crcBuf.writeUInt32BE(crc32(Buffer.concat([typeBuf, data])), 0);
  return Buffer.concat([len, typeBuf, data, crcBuf]);
}

function encodePng(width, height, rgba) {
  const sig = Buffer.from([137, 80, 78, 71, 13, 10, 26, 10]);
  const ihdr = Buffer.alloc(13);
  ihdr.writeUInt32BE(width, 0);
  ihdr.writeUInt32BE(height, 4);
  ihdr[8] = 8; // bit depth
  ihdr[9] = 6; // RGBA
  ihdr[10] = 0;
  ihdr[11] = 0;
  ihdr[12] = 0;

  const raw = Buffer.alloc((width * 4 + 1) * height);
  for (let y = 0; y < height; y++) {
    raw[y * (width * 4 + 1)] = 0;
    rgba.copy(raw, y * (width * 4 + 1) + 1, y * width * 4, (y + 1) * width * 4);
  }

  const compressed = zlib.deflateSync(raw, { level: 9 });
  return Buffer.concat([
    sig,
    chunk('IHDR', ihdr),
    chunk('IDAT', compressed),
    chunk('IEND', Buffer.alloc(0)),
  ]);
}

function renderIcon(size) {
  const buf = Buffer.alloc(size * size * 4);
  const r = size * 0.22;

  for (let y = 0; y < size; y++) {
    for (let x = 0; x < size; x++) {
      const idx = (y * size + x) * 4;
      const nx = x / (size - 1);
      const ny = y / (size - 1);

      // Rounded rectangle SDF
      const cx = Math.abs(x + 0.5 - size / 2) - (size / 2 - r - 0.5);
      const cy = Math.abs(y + 0.5 - size / 2) - (size / 2 - r - 0.5);
      const dist = Math.hypot(Math.max(cx, 0), Math.max(cy, 0)) + Math.min(Math.max(cx, cy), 0) - r;

      if (dist > 0.7) {
        buf[idx + 3] = 0;
        continue;
      }

      const alpha = Math.max(0, Math.min(1, 0.7 - dist));

      // Modern Indigo -> Cyan/Emerald PowerBI-meets-Excel gradient background
      let cr = Math.round(15 + nx * 30 + ny * 18);
      let cg = Math.round(23 + nx * 95 + (1 - ny) * 35);
      let cb = Math.round(62 + nx * 130 + (1 - ny) * 65);

      // Draw 3 rising analytics bars inside the icon
      const bar1 = nx >= 0.19 && nx <= 0.34 && ny >= 0.54 && ny <= 0.80;
      const bar2 = nx >= 0.42 && nx <= 0.57 && ny >= 0.36 && ny <= 0.80;
      const bar3 = nx >= 0.65 && nx <= 0.80 && ny >= 0.20 && ny <= 0.80;

      if (bar1) {
        cr = 56; cg = 189; cb = 248; // sky-400
      } else if (bar2) {
        cr = 129; cg = 140; cb = 248; // indigo-400
      } else if (bar3) {
        cr = 52; cg = 211; cb = 153; // emerald-400
      }

      // Subtle rising trendline accent
      const lineY = 0.60 - nx * 0.42;
      if (nx >= 0.18 && nx <= 0.82 && Math.abs(ny - lineY) < 0.045) {
        cr = 250; cg = 204; cb = 21; // amber-400
      }

      buf[idx] = cr;
      buf[idx + 1] = cg;
      buf[idx + 2] = cb;
      buf[idx + 3] = Math.round(alpha * 255);
    }
  }
  return encodePng(size, size, buf);
}

for (const size of [16, 32, 64, 80, 128]) {
  const png = renderIcon(size);
  fs.writeFileSync(path.join(outDir, `icon-${size}.png`), png);
}

console.log('Icons generated in public/assets/');
