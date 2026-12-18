import { Bytes } from "./Bytes";

interface Run {
  end: number;
  properties: Uint8Array;
}

/** A 512-byte FKP grows from both ends. FC boundaries and BX entries grow
 * upwards, while length-prefixed properties start at even offsets from the end. */
export class FormattingPages {
  private runs: Run[] = [];

  constructor(private readonly paragraph: boolean) {}

  push(end: number, properties: Uint8Array, data: Bytes): void {
    if (this.paragraph && properties.length > 486) {
      // sprmPHugePapx stores the property list without its style index.
      const offset = data.align(4).length;
      data.u16(properties.length - 2).add(properties.subarray(2));
      properties = new Bytes().add(properties.subarray(0, 2)).u16(0x6646).u32(offset).bytes();
    }
    this.runs.push({ end, properties });
  }

  write(word: Bytes, first: number): Uint8Array {
    const boundaries = new Bytes().u32(first);
    const pages = new Bytes();
    const step = this.paragraph ? 13 : 1;
    let index = 0;
    word.align(512);
    while (index < this.runs.length) {
      const page = new Uint8Array(512);
      const view = new DataView(page.buffer);
      const offsets: number[] = [];
      let tail = 510;
      view.setUint32(0, first, true);
      while (index < this.runs.length) {
        const { end, properties } = this.runs[index];
        const size = properties.length;
        const evenPap = this.paragraph && size % 2 === 0;
        const at = (tail - size - (evenPap ? 2 : 1)) & ~1;
        if (at < 4 + (offsets.length + 1) * (4 + step)) break;
        page[at + Number(evenPap)] = this.paragraph ? Math.ceil(size / 2) : size;
        page.set(properties, at + (evenPap ? 2 : 1));
        offsets.push(at / 2);
        tail = at;
        first = end;
        view.setUint32(4 * offsets.length, end, true);
        index++;
      }
      if (!offsets.length) throw new Error("Invalid DOC formatting record");
      page[511] = offsets.length;
      offsets.forEach((offset, i) => { page[4 * (offsets.length + 1) + step * i] = offset; });
      boundaries.u32(first);
      pages.u32(word.length / 512);
      word.add(page);
    }
    return boundaries.add(pages.bytes()).bytes();
  }
}
