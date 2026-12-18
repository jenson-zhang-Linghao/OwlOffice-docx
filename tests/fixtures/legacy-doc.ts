/** Minimal Word binary file with a regular WordDocument stream and a mini-stream 0Table. */
export function legacyDocFixture(storage?: "Macros" | "ObjectPool"): ArrayBuffer {
  const sectorSize = 512;
  const end = 0xfffffffe;
  const free = 0xffffffff;
  const data = new ArrayBuffer(sectorSize * 13);
  const file = new DataView(data);
  const bytes = new Uint8Array(data);
  const sector = (id: number) => (id + 1) * sectorSize;
  const u16 = (at: number, value: number) => file.setUint16(at, value, true);
  const u32 = (at: number, value: number) => file.setUint32(at, value, true);
  const wide = (at: number, value: string) => {
    for (let i = 0; i < value.length; i++) u16(at + i * 2, value.charCodeAt(i));
  };
  bytes.set([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1]);
  u16(24, 0x3e);
  u16(26, 3);
  u16(28, 0xfffe);
  u16(30, 9);
  u16(32, 6);
  u32(44, 1);
  u32(48, 1);
  u32(56, 4096);
  u32(60, 2);
  u32(64, 1);
  u32(68, end);
  for (let at = 76; at < sectorSize; at += 4) u32(at, at === 76 ? 0 : free);

  const fat = sector(0);
  bytes.fill(0xff, fat, fat + sectorSize);
  u32(fat, 0xfffffffd);
  for (let id = 1; id <= 3; id++) u32(fat + id * 4, end);
  for (let id = 4; id <= 11; id++) u32(fat + id * 4, id === 11 ? end : id + 1);

  function entry(index: number, name: string, type: number, start: number, size: number): number {
    const at = sector(1) + index * 128;
    wide(at, name);
    u16(at + 64, (name.length + 1) * 2);
    file.setUint8(at + 66, type);
    file.setUint8(at + 67, 1);
    for (const offset of [68, 72, 76]) u32(at + offset, free);
    u32(at + 116, start);
    u32(at + 120, size);
    return at;
  }
  const root = entry(0, "Root Entry", 5, 3, 512);
  const main = entry(1, "WordDocument", 2, 4, 4096);
  const tableEntry = entry(2, "0Table", 2, 0, 464);
  // An empty storage is enough to test detection. Never include executable code.
  if (storage) {
    entry(3, storage, 1, 0, 0);
    u32(tableEntry + 72, 3);
  }
  u32(root + 76, 1);
  u32(main + 68, 2);
  bytes.fill(0xff, sector(2), sector(2) + sectorSize);
  for (let id = 0; id < 8; id++) u32(sector(2) + id * 4, id === 7 ? end : id + 1);

  const word = sector(4);
  const ansi = "Hi\t";
  const unicode = "江西\u000b正文\r";
  u16(word, 0xa5ec);
  u16(word + 2, 0x00c1);
  u16(word + 32, 14);
  u16(word + 62, 22);
  u32(word + 64, 4096);
  u32(word + 76, ansi.length + unicode.length);
  u16(word + 152, 93);
  const pairs = word + 154;
  u32(pairs + 12 * 8, 33);
  u32(pairs + 12 * 8 + 4, 12);
  u32(pairs + 31 * 8, 64);
  u32(pairs + 31 * 8 + 4, 400);
  u32(pairs + 33 * 8 + 4, 33);
  wide(word + 920, unicode);
  bytes.set(new TextEncoder().encode(ansi), word + 950);

  const table = sector(3);
  file.setUint8(table, 2);
  u32(table + 1, 28);
  u32(table + 9, ansi.length);
  u32(table + 13, ansi.length + unicode.length);
  u32(table + 19, 0x40000000 | 950 * 2);
  u32(table + 27, 920);
  u32(table + 33, 920);
  u32(table + 37, 953);
  u32(table + 41, 2);
  u16(table + 64 + 90, 2);

  const chpx = word + 1024;
  u32(chpx, 920);
  u32(chpx + 4, 953);
  file.setUint8(chpx + 8, 244);
  file.setUint8(chpx + 488, 18);
  u16(chpx + 489, 0x0835);
  file.setUint8(chpx + 491, 1);
  u16(chpx + 492, 0x286f);
  file.setUint8(chpx + 494, 1);
  u16(chpx + 495, 0x8840);
  u16(chpx + 497, -10);
  u16(chpx + 499, 0x484b);
  u16(chpx + 501, 24);
  u16(chpx + 503, 0x4852);
  u16(chpx + 505, 90);
  file.setUint8(chpx + 511, 1);
  return data;
}
