import fs from "node:fs";
import path from "node:path";

const input =
  process.argv[2] ||
  "D:/F盘/08_AI/情报系统/源数据/客户数据/国网2026年下发培训开发计划清单.xls";
const outDir = path.resolve("data");
fs.mkdirSync(outDir, { recursive: true });

const END = 0xfffffffe;
const FREE_LIMIT = 0xfffffff0;

function readCfb(file) {
  const b = fs.readFileSync(file);
  const u16 = (o) => b.readUInt16LE(o);
  const u32 = (o) => b.readUInt32LE(o);
  const sectorSize = 1 << u16(30);
  let difat = [];
  for (let i = 0; i < 109; i++) {
    const v = u32(76 + i * 4);
    if (v < FREE_LIMIT) difat.push(v);
  }
  let fat = [];
  const loadFat = () => {
    fat = [];
    for (const sid of difat) {
      const off = (sid + 1) * sectorSize;
      for (let j = 0; j < sectorSize / 4; j++) fat.push(u32(off + j * 4));
    }
  };
  loadFat();
  let difatSector = u32(68);
  const difatCount = u32(72);
  for (let k = 0; k < difatCount && difatSector < FREE_LIMIT; k++) {
    const off = (difatSector + 1) * sectorSize;
    for (let j = 0; j < 127; j++) {
      const v = u32(off + j * 4);
      if (v < FREE_LIMIT) difat.push(v);
    }
    difatSector = u32(off + 508);
    loadFat();
  }
  function chain(start, max = 300000) {
    const arr = [];
    let s = start;
    let guard = 0;
    while (s < FREE_LIMIT && guard++ < max) {
      arr.push(s);
      s = fat[s];
    }
    return arr;
  }
  const stream = (start, size) =>
    Buffer.concat(chain(start).map((s) => b.slice((s + 1) * sectorSize, (s + 2) * sectorSize))).slice(0, size);

  const dirStart = u32(48);
  const dir = Buffer.concat(chain(dirStart).map((s) => b.slice((s + 1) * sectorSize, (s + 2) * sectorSize)));
  const entries = [];
  for (let off = 0; off < dir.length; off += 128) {
    const nameLen = dir.readUInt16LE(off + 64);
    if (nameLen < 2) continue;
    entries.push({
      name: dir.slice(off, off + nameLen - 2).toString("utf16le"),
      type: dir[off + 66],
      start: dir.readUInt32LE(off + 116),
      size: Number(dir.readBigUInt64LE(off + 120))
    });
  }
  const workbook = entries.find((e) => e.name === "Workbook" || e.name === "Book");
  if (!workbook) throw new Error("Workbook stream not found");
  return stream(workbook.start, workbook.size);
}

class ChunkReader {
  constructor(chunks) {
    this.chunks = chunks;
    this.c = 0;
    this.o = 0;
  }
  ensure() {
    while (this.c < this.chunks.length && this.o >= this.chunks[this.c].length) {
      this.c++;
      this.o = 0;
    }
    if (this.c >= this.chunks.length) throw new Error("Unexpected end of SST");
  }
  u8() {
    this.ensure();
    return this.chunks[this.c][this.o++];
  }
  bytes(n) {
    const out = Buffer.allocUnsafe(n);
    for (let i = 0; i < n; i++) out[i] = this.u8();
    return out;
  }
  u16() {
    return this.u8() | (this.u8() << 8);
  }
  u32() {
    return (this.u8() | (this.u8() << 8) | (this.u8() << 16) | (this.u8() << 24)) >>> 0;
  }
  skip(n) {
    for (let i = 0; i < n; i++) this.u8();
  }
  atChunkEnd() {
    this.ensure();
    return this.o >= this.chunks[this.c].length;
  }
  nextStringFlags() {
    if (this.c < this.chunks.length && this.o >= this.chunks[this.c].length) {
      this.c++;
      this.o = 0;
      return this.u8();
    }
    this.ensure();
    return null;
  }
}

function parseWorkbook(wb) {
  const sheets = [];
  let sst = [];
  const records = [];
  let pos = 0;
  while (pos + 4 <= wb.length) {
    const op = wb.readUInt16LE(pos);
    const len = wb.readUInt16LE(pos + 2);
    records.push({ op, pos: pos + 4, len });
    pos += 4 + len;
  }

  for (let i = 0; i < records.length; i++) {
    const r = records[i];
    if (r.op === 0x0085) {
      const off = r.pos;
      const bof = wb.readUInt32LE(off);
      const cch = wb[off + 6];
      const flags = wb[off + 7];
      const name = flags & 1 ? wb.slice(off + 8, off + 8 + cch * 2).toString("utf16le") : wb.slice(off + 8, off + 8 + cch).toString("latin1");
      sheets.push({ name, offset: bof });
    }
    if (r.op === 0x00fc) {
      const total = wb.readUInt32LE(r.pos);
      const unique = wb.readUInt32LE(r.pos + 4);
      const chunks = [wb.slice(r.pos + 8, r.pos + r.len)];
      let j = i + 1;
      while (j < records.length && records[j].op === 0x003c) {
        chunks.push(wb.slice(records[j].pos, records[j].pos + records[j].len));
        j++;
      }
      console.error(`SST chunks=${chunks.length} bytes=${chunks.reduce((a, c) => a + c.length, 0)}`);
      const reader = new ChunkReader(chunks);
      sst = new Array(unique);
      for (let k = 0; k < unique; k++) {
        const cch = reader.u16();
        let flags = reader.u8();
        const rich = flags & 0x08 ? reader.u16() : 0;
        const ext = flags & 0x04 ? reader.u32() : 0;
        const chars = [];
        for (let n = 0; n < cch; n++) {
          const nf = reader.nextStringFlags();
          if (nf !== null) flags = nf;
          if (flags & 1) chars.push(reader.bytes(2).toString("utf16le"));
          else chars.push(String.fromCharCode(reader.u8()));
        }
        try {
          if (rich) reader.skip(rich * 4);
          if (ext) reader.skip(ext);
        } catch (err) {
          err.message = `SST parse failed at string ${k}: ${err.message}`;
          throw err;
        }
        sst[k] = chars.join("");
      }
      console.error(`SST total=${total} unique=${unique}`);
      break;
    }
  }
  return { records, sheets, sst };
}

function decodeRk(v) {
  let num;
  if (v & 0x02) {
    num = v >> 2;
  } else {
    const buf = Buffer.alloc(8);
    buf.writeUInt32LE(v & 0xfffffffc, 4);
    num = buf.readDoubleLE(0);
  }
  if (v & 0x01) num /= 100;
  return num;
}

function excelDate(n) {
  if (typeof n !== "number" || n < 20000 || n > 70000) return n;
  return new Date(Date.UTC(1899, 11, 30) + n * 86400000).toISOString().slice(0, 10);
}

function parseSheet(wb, sheet, nextOffset, sst, maxRows = 50000) {
  const rows = new Map();
  const set = (r, c, v) => {
    if (r >= maxRows) return;
    if (!rows.has(r)) rows.set(r, []);
    rows.get(r)[c] = v;
  };
  let pos = sheet.offset;
  const end = nextOffset || wb.length;
  while (pos + 4 <= end) {
    const op = wb.readUInt16LE(pos);
    const len = wb.readUInt16LE(pos + 2);
    const p = pos + 4;
    if (op === 0x000a && pos > sheet.offset) break;
    if (op === 0x00fd) {
      set(wb.readUInt16LE(p), wb.readUInt16LE(p + 2), sst[wb.readUInt32LE(p + 6)] ?? "");
    } else if (op === 0x0203) {
      set(wb.readUInt16LE(p), wb.readUInt16LE(p + 2), excelDate(wb.readDoubleLE(p + 6)));
    } else if (op === 0x027e) {
      set(wb.readUInt16LE(p), wb.readUInt16LE(p + 2), decodeRk(wb.readUInt32LE(p + 6)));
    } else if (op === 0x00bd) {
      const r = wb.readUInt16LE(p);
      const cFirst = wb.readUInt16LE(p + 2);
      const cLast = wb.readUInt16LE(p + len - 2);
      let q = p + 4;
      for (let c = cFirst; c <= cLast; c++, q += 6) set(r, c, decodeRk(wb.readUInt32LE(q + 2)));
    } else if (op === 0x0204) {
      const l = wb.readUInt16LE(p + 6);
      set(wb.readUInt16LE(p), wb.readUInt16LE(p + 2), wb.slice(p + 8, p + 8 + l).toString("latin1"));
    }
    pos += 4 + len;
  }
  return [...rows.entries()]
    .sort((a, b) => a[0] - b[0])
    .map(([row, values]) => ({ row, values: values.map((v) => (v == null ? "" : String(v).trim())) }));
}

const wb = readCfb(input);
const { sheets, sst } = parseWorkbook(wb);
sheets.sort((a, b) => a.offset - b.offset);
const profile = [];
const allRows = [];
for (let i = 0; i < sheets.length; i++) {
  const rows = parseSheet(wb, sheets[i], sheets[i + 1]?.offset, sst, 200000);
  const header = rows.find((r) => r.values.filter(Boolean).length >= 3);
  profile.push({ sheet: sheets[i].name, offset: sheets[i].offset, rows: rows.length, headerRow: header?.row, headers: header?.values || [], samples: rows.slice(0, 8) });
  for (const r of rows) allRows.push({ sheet: sheets[i].name, row: r.row, values: r.values });
}
fs.writeFileSync(path.join(outDir, "plan_profile.json"), JSON.stringify({ file: input, sheets: profile }, null, 2));
fs.writeFileSync(path.join(outDir, "plan_rows_raw.json"), JSON.stringify({ file: input, rows: allRows }, null, 2));
console.log(`wrote ${profile.length} sheets, ${allRows.length} rows`);
