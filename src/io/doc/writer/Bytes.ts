/** Little-endian stream. Positions and patch offsets are always in bytes. */
export class Bytes {
  private buffer = new Uint8Array(64);
  length = 0;

  private reserve(count: number): number {
    const start = this.length;
    const end = start + count;
    if (end > 0x7fffffff) throw new RangeError("DOC stream exceeds 2 GiB");
    if (end > this.buffer.length) {
      const next = new Uint8Array(Math.max(end, this.buffer.length * 2));
      next.set(this.buffer);
      this.buffer = next;
    }
    this.length = end;
    return start;
  }

  bytes(): Uint8Array { return this.buffer.subarray(0, this.length); }
  zeros(count: number): this { this.reserve(count); return this; }
  align(size: number): this { return this.zeros((size - this.length % size) % size); }

  add(bytes: Uint8Array): this {
    const offset = this.reserve(bytes.length);
    this.buffer.set(bytes, offset);
    return this;
  }

  u8(value: number): this {
    const at = this.reserve(1);
    this.buffer[at] = value;
    return this;
  }

  u16(value: number): this { return this.u8(value).u8(value >>> 8); }
  u32(value: number): this { return this.u16(value).u16(value >>> 16); }

  text(value: string): this {
    for (let i = 0; i < value.length; i++) this.u16(value.charCodeAt(i));
    return this;
  }

  set16(at: number, value: number): this {
    new DataView(this.buffer.buffer).setUint16(at, value, true);
    return this;
  }

  set32(at: number, value: number): this {
    new DataView(this.buffer.buffer).setUint32(at, value, true);
    return this;
  }
}
