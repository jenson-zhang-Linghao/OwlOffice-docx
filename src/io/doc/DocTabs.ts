import type { TabStop } from "../../model/style/ParagraphAttrs";
import { pxToTwip, twipToPx } from "../../shared/units";
import type { Bytes } from "./writer/Bytes";

const alignments = ["left", "center", "right", "decimal"] as const;
const leaders = ["none", "dot", "hyphen", "underscore", "heavy", "middleDot"];

// PChgTabsPapx deletes exact positions. PChgTabs also carries a tolerance per deletion.
export function readTabs(data: DataView, close: boolean, current?: TabStop[], inherited?: TabStop[]): TabStop[] | undefined {
  if (data.byteLength < 2) return current;
  const remove = data.getUint8(0);
  const at = 1 + remove * (close ? 4 : 2);
  if (remove > 64 || at >= data.byteLength) return current;
  const add = data.getUint8(at);
  if (add > 64 || at + 1 + add * 3 > data.byteLength) return current;
  const stops = new Map(current?.map(stop => [pxToTwip(stop.posPx), stop]));
  for (let i = 0; i < remove; i++) {
    const pos = data.getInt16(1 + i * 2, true);
    const radius = close ? data.getUint16(1 + (remove + i) * 2, true) : 0;
    const clear = (x: number) => stops.set(x, { posPx: twipToPx(x), val: "clear" });
    clear(pos);
    if (radius) {
      for (const stop of inherited ?? []) {
        const x = pxToTwip(stop.posPx);
        if (Math.abs(x - pos) <= radius) clear(x);
      }
      for (const x of stops.keys()) if (Math.abs(x - pos) <= radius) clear(x);
    }
  }
  for (let i = 0; i < add; i++) {
    const pos = data.getInt16(at + 1 + i * 2, true);
    const descriptor = data.getUint8(at + 1 + add * 2 + i);
    const val = alignments[descriptor & 7];
    if (!val) continue; // bar and list tabs are not text alignment stops
    const leader = leaders[(descriptor >> 3) & 7];
    stops.set(pos, { posPx: twipToPx(pos), val, leader: leader === "none" ? undefined : leader });
  }
  return [...stops.values()].sort((a, b) => a.posPx - b.posPx);
}

export function writeTabs(out: Bytes, tabs?: TabStop[]): void {
  if (!tabs?.length) return;
  const positions = new Map(tabs.map(stop => [pxToTwip(stop.posPx), stop]));
  const remove: number[] = [], add: number[] = [], descriptors: number[] = [];
  for (const [pos, stop] of [...positions].sort(([a], [b]) => a - b)) {
    if (!Number.isFinite(pos) || pos < -31680 || pos > 31680) throw new Error("制表位超出 DOC 限制，请另存为 DOCX。");
    if (stop.val === "clear") remove.push(pos);
    else {
      add.push(pos);
      descriptors.push(alignments.indexOf(stop.val) | Math.max(0, leaders.indexOf(stop.leader ?? "")) << 3);
    }
  }
  if (add.length > 64 || remove.length > 64) throw new Error("制表位超出 DOC 限制，请另存为 DOCX。");
  // Word applies deletion and addition as a single change. Larger lists use
  // the extended PChgTabs form with a length sentinel and per-stop tolerances.
  const size = 2 + remove.length * 2 + add.length * 3;
  const extended = size >= 255;
  out.u16(extended ? 0xc615 : 0xc60d).u8(extended ? 255 : size).u8(remove.length);
  for (const pos of remove) out.u16(pos);
  if (extended) out.zeros(remove.length * 2);
  out.u8(add.length);
  for (const pos of add) out.u16(pos);
  for (const descriptor of descriptors) out.u8(descriptor);
}
