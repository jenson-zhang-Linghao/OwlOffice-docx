import { SUMMARY, DOCUMENT_SUMMARY, type PropertyStreams } from "../DocMetadata";
import { Bytes } from "./Bytes";

const FREE = 0xffffffff;
const END = 0xfffffffe;
const FAT = 0xfffffffd;
const DIFAT = 0xfffffffc;
const SIZE = 512;

/** MS-CFB v3. Keep Word's three main streams in regular sectors. Property
 * streams use their exact byte lengths, including those below the 4 KiB cutoff. */
export function writeCompound(word: Uint8Array, table: Uint8Array, data: Uint8Array, metadata: PropertyStreams = {}): ArrayBuffer {
  const streams = [
    { name: "1Table", bytes: table }, { name: "WordDocument", bytes: word }, { name: "Data", bytes: data },
  ];
  if (metadata.summary?.length) streams.push({ name: SUMMARY, bytes: metadata.summary });
  if (metadata.documentSummary?.length) streams.push({ name: DOCUMENT_SUMMARY, bytes: metadata.documentSummary });

  const directorySectors = Math.ceil((1 + streams.length) / 4);
  const mini = new Bytes(), miniFat = new Bytes();
  let content = directorySectors;
  const entries = streams.map(({ name, bytes }, index) => {
    const size = index < 3 ? Math.max(4096, bytes.length) : bytes.length;
    const small = size < 4096;
    const start = small ? mini.length / 64 : content;
    const count = Math.ceil(size / (small ? 64 : SIZE));
    if (small) {
      mini.add(bytes).align(64);
      for (let j = 1; j < count; j++) miniFat.u32(start + j);
      miniFat.u32(END);
    } else content += count;
    return { name, bytes, size, start, count, small };
  });
  const miniStart = mini.length ? content : END;
  const miniCount = Math.ceil(mini.length / SIZE);
  content += miniCount;
  const miniFatStart = miniFat.length ? content : END;
  while (miniFat.length % SIZE) miniFat.u32(FREE);
  const miniFatCount = miniFat.length / SIZE;
  content += miniFatCount;
  let fat = 0, difat = 0;
  while (fat * 128 < content + fat + difat) {
    fat = Math.ceil((content + fat + difat) / 128);
    difat = Math.max(0, Math.ceil((fat - 109) / 127));
  }
  const total = content + fat + difat;
  if (total >= 0x400000) throw new RangeError("DOC exceeds 2 GiB");
  const output = new Uint8Array((total + 1) * SIZE);
  const header = new Bytes().add(Uint8Array.of(0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1))
    .zeros(16).u16(0x3e).u16(3).u16(0xfffe).u16(9).u16(6).zeros(10)
    .u32(fat).u32(0).u32(0).u32(4096).u32(miniFatStart).u32(miniFatCount).u32(difat ? content + fat : END).u32(difat);
  for (let i = 0; i < 109; i++) header.u32(i < fat ? content + i : FREE);
  output.set(header.bytes());
  const view = new DataView(output.buffer);
  for (let i = 0; i < difat; i++) {
    const at = (1 + content + fat + i) * SIZE;
    for (let j = 0; j < 127; j++) {
      const index = 109 + i * 127 + j;
      view.setUint32(at + j * 4, index < fat ? content + index : FREE, true);
    }
    view.setUint32(at + 508, i + 1 < difat ? content + fat + i + 1 : END, true);
  }

  const directory = new Bytes();
  // In CFB name order: Data, 1Table, WordDocument, then the optional
  // property streams. Keep equal black heights with red leaves at depth two.
  function entry(name: string, start: number, size: number, left = FREE, right = FREE, red = false, root = false) {
    directory.text(name).zeros(64 - name.length * 2).u16(2 * (name.length + 1)).u8(root ? 5 : 2).u8(red ? 0 : 1)
      .u32(left).u32(right).u32(root ? 1 : FREE);
    if (root) directory.u32(0x20906).u32(0).u32(0xc0).u32(0x46000000); // Word.Document.8
    else directory.zeros(16);
    directory.zeros(20).u32(start).u32(size).u32(0);
  }
  entry("Root Entry", miniStart, mini.length, FREE, FREE, false, true);
  const allocation = new Bytes();
  function chain(start: number, count: number, bytes?: Uint8Array) {
    if (!count) return;
    if (bytes) output.set(bytes, (start + 1) * SIZE);
    for (let j = 1; j < count; j++) allocation.u32(start + j);
    allocation.u32(END);
  }
  chain(0, directorySectors);
  const both = entries.length === 5;
  for (const [i, item] of entries.entries()) {
    const { name, start, size } = item;
    if (i === 0) entry(name, start, size, 3, both ? 4 : 2);
    else if (i === 1) entry(name, start, size, FREE, entries.length === 4 ? 4 : FREE, both);
    else if (i === 3 && both) entry(name, start, size, 2, 5);
    else entry(name, start, size, FREE, FREE, i >= 3);
    if (!item.small) chain(start, item.count, item.bytes);
  }
  chain(miniStart, miniCount, mini.bytes());
  chain(miniFatStart, miniFatCount, miniFat.bytes());
  output.set(directory.bytes(), SIZE);
  for (let i = 0; i < fat; i++) allocation.u32(FAT);
  for (let i = 0; i < difat; i++) allocation.u32(DIFAT);
  while (allocation.length < fat * SIZE) allocation.u32(FREE);
  output.set(allocation.bytes(), (content + 1) * SIZE);
  return output.buffer;
}
