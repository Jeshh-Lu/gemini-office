import { deflateSync } from "zlib";
import { mkdirSync, writeFileSync } from "fs";
import { join } from "path";

// CRC32 table for PNG chunks
const crcTable = new Uint32Array(256);
for (let n = 0; n < 256; n++) {
  let c = n;
  for (let k = 0; k < 8; k++) {
    c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
  }
  crcTable[n] = c >>> 0;
}

function crc32(buf) {
  let c = 0xffffffff;
  for (let i = 0; i < buf.length; i++) {
    c = crcTable[(c ^ buf[i]) & 0xff] ^ (c >>> 8);
  }
  return (c ^ 0xffffffff) >>> 0;
}

function makeChunk(type, data) {
  const typeBuf = Buffer.from(type, "ascii");
  const lenBuf = Buffer.alloc(4);
  lenBuf.writeUInt32BE(data.length, 0);
  const crcInput = Buffer.concat([typeBuf, data]);
  const crcBuf = Buffer.alloc(4);
  crcBuf.writeUInt32BE(crc32(crcInput), 0);
  return Buffer.concat([lenBuf, typeBuf, data, crcBuf]);
}

function createGeminiIconPng(size) {
  // Raw RGBA scanlines with filter byte 0 at start of each row
  const rowLen = size * 4 + 1;
  const raw = Buffer.alloc(rowLen * size);

  const center = (size - 1) / 2;
  const radius = size * 0.46;
  const cornerR = size * 0.22;

  for (let y = 0; y < size; y++) {
    const rowOffset = y * rowLen;
    raw[rowOffset] = 0; // Filter None
    for (let x = 0; x < size; x++) {
      const pxOffset = rowOffset + 1 + x * 4;
      const dx = Math.abs(x - center);
      const dy = Math.abs(y - center);

      // Rounded square SDF
      const qx = Math.max(dx - (radius - cornerR), 0);
      const qy = Math.max(dy - (radius - cornerR), 0);
      const distBg = Math.hypot(qx, qy) - cornerR;

      if (distBg > 0.8) {
        // Transparent outside
        raw[pxOffset] = 0;
        raw[pxOffset + 1] = 0;
        raw[pxOffset + 2] = 0;
        raw[pxOffset + 3] = 0;
        continue;
      }

      const bgAlpha = distBg > -0.8 ? Math.round(((0.8 - distBg) / 1.6) * 255) : 255;

      // Gradient background (Deep Royal Blue -> Indigo -> Violet)
      const u = x / size;
      const v = y / size;
      let r = Math.round(26 + 65 * u + 30 * v);
      let g = Math.round(54 + 45 * (1 - v));
      let b = Math.round(185 + 55 * u);

      // 4-point Gemini star curve: (|dx|/s)^0.58 + (|dy|/s)^0.58 <= 1
      const starRadius = size * 0.34;
      const nx = dx / starRadius;
      const ny = dy / starRadius;
      const starMetric = Math.pow(nx, 0.58) + Math.pow(ny, 0.58);

      if (starMetric <= 1.08) {
        const starBlend = starMetric < 0.92 ? 1.0 : Math.max(0, (1.08 - starMetric) / 0.16);
        // Bright cyan-white-lavender sparkle
        const sr = Math.round(235 + 20 * u);
        const sg = Math.round(245 + 10 * (1 - v));
        const sb = 255;
        r = Math.round(r * (1 - starBlend) + sr * starBlend);
        g = Math.round(g * (1 - starBlend) + sg * starBlend);
        b = Math.round(b * (1 - starBlend) + sb * starBlend);
      }

      raw[pxOffset] = Math.min(255, r);
      raw[pxOffset + 1] = Math.min(255, g);
      raw[pxOffset + 2] = Math.min(255, b);
      raw[pxOffset + 3] = Math.min(255, Math.max(0, bgAlpha));
    }
  }

  const ihdr = Buffer.alloc(13);
  ihdr.writeUInt32BE(size, 0);
  ihdr.writeUInt32BE(size, 4);
  ihdr[8] = 8; // bit depth
  ihdr[9] = 6; // RGBA
  ihdr[10] = 0;
  ihdr[11] = 0;
  ihdr[12] = 0;

  const idat = deflateSync(raw);
  const sig = Buffer.from([137, 80, 78, 71, 13, 10, 26, 10]);

  return Buffer.concat([
    sig,
    makeChunk("IHDR", ihdr),
    makeChunk("IDAT", idat),
    makeChunk("IEND", Buffer.alloc(0)),
  ]);
}

const outDir = join(process.cwd(), "public", "assets");
mkdirSync(outDir, { recursive: true });

for (const size of [16, 32, 64, 80, 128]) {
  const png = createGeminiIconPng(size);
  writeFileSync(join(outDir, `icon-${size}.png`), png);
}
console.log("Generated Gemini icons successfully: 16, 32, 64, 80, 128px.");
