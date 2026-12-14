import { DEFAULT_FONT, gdiText, readGdiFont, type GdiFont } from "./MetafileText";
import { EmfRecord, formatNumbers, IDENTITY, multiply, rectangle, transform, type Matrix, type Point, type Rect } from "./EmfPlusRecords";

type BitmapPreview = (record: Uint8Array, width: number, height: number) => string | undefined;

type Pen = { stroke: string; width: number; dash?: string };
type Brush = { fill: string };
type Tool = Pen | Brush | GdiFont;

interface Context {
  line: Pen;
  fill: string;
  font: GdiFont;
  ink: string;
  background: string;
  align: number;
  cursor: Point;
  world: Matrix;
  window: Point;
  viewport: Point;
  windowSize?: Point;
  viewportSize?: Point;
  clips: string[];
  evenOdd: boolean;
}

function mapping(state: Context): Matrix {
  const sx = state.viewportSize && state.windowSize ? state.viewportSize[0] / state.windowSize[0] : 1;
  const sy = state.viewportSize && state.windowSize ? state.viewportSize[1] / state.windowSize[1] : 1;
  const x = state.viewport[0] - state.window[0] * sx;
  const y = state.viewport[1] - state.window[1] * sy;
  return multiply([sx, 0, 0, sy, x, y], state.world);
}

function rgb(value: number): string {
  // COLORREF stores red in the low byte.
  return "#" + [0, 8, 16].map(shift => ((value >>> shift) & 255).toString(16).padStart(2, "0")).join("");
}

function stock(index: number): Tool | undefined {
  const fills = ["#ffffff", "#c0c0c0", "#808080", "#404040", "#000000", "none"];
  if (index < fills.length) return { fill: fills[index] };
  if ([10, 11, 12, 13, 14, 16, 17].includes(index)) return DEFAULT_FONT;
  if (index <= 8) return { stroke: ["white", "black", "none"][index - 6], width: 1 };
}

function pen(style: number, width: number, color: number): Pen {
  const pattern = ["", "6 3", "1 2", "6 2 1 2", "6 2 1 2 1 2"];
  return { stroke: (style & 15) === 5 ? "none" : rgb(color), width: Math.abs(width) || 1, dash: pattern[style & 15] };
}

/** Classic GDI drawing records only. Reject unsupported painting instead of substituting a partial drawing. */
export function metafilePreview(kind: "emf" | "wmf", bytes: Uint8Array, bitmap?: BitmapPreview): string | undefined {
  if (bytes.length > 20 * 1024 * 1024) return;
  try {
    return play(kind, new EmfRecord(bytes), bitmap);
  } catch (error) {
    if (!(error instanceof RangeError)) throw error;
    return;
  }
}

function play(kind: "emf" | "wmf", file: EmfRecord, bitmap?: BitmapPreview): string | undefined {
  const emf = kind === "emf";
  let at = 0;
  let limit: number;
  let origin: Point = [0, 0];
  let extent: Point = [0, 0];
  if (emf) {
    if (file.u32(0) !== 1 || file.u32(40) !== 0x464d4520) return;
    at = file.u32(4);
    limit = file.u32(48);
    if (at < 88 || at % 4) return;
    origin = [file.i32(8), file.i32(12)];
    extent = [file.i32(16) - origin[0] + 1, file.i32(20) - origin[1] + 1];
  } else {
    if (file.u32(0) === 0x9ac6cdd7) {
      origin = file.point(6, true);
      const end = file.point(10, true);
      extent = [end[0] - origin[0], end[1] - origin[1]];
      at = 22;
    }
    if (![1, 2].includes(file.u16(at)) || file.u16(at + 2) !== 9) return;
    limit = at + file.u32(at + 6) * 2;
    at += 18;
  }
  if (limit > file.size || limit <= at) return;
  const tools = new Map<number, Tool>();
  let next = 0;
  let state: Context = {
    line: { stroke: "black", width: 1 }, fill: "white", cursor: [0, 0],
    font: DEFAULT_FONT, ink: "black", background: "white", align: 0,
    world: IDENTITY, window: [0, 0], viewport: [0, 0], clips: [], evenOdd: true,
  };
  if (!emf && extent[0] && extent[1]) {
    state.window = origin;
    state.windowSize = extent;
    state.viewportSize = extent;
    origin = [0, 0];
  }
  const saved: Context[] = [];
  const body: string[] = [];
  const defs: string[] = [];
  let outputLength = 0;
  const clip = (rect: Rect, matrix: Matrix = IDENTITY) => {
    if (defs.length >= 4096) throw new RangeError("Too many metafile clips");
    const id = "clip" + defs.length;
    defs.push(`<clipPath id="${id}"><rect ${rectangle(rect)} transform="${transform(matrix)}"/></clipPath>`);
    return id;
  };
  const emit = (element: string) => {
    const matrix = mapping(state);
    let xml = `<g transform="${transform(matrix)}">${element}</g>`;
    for (const id of state.clips) xml = `<g clip-path="url(#${id})">${xml}</g>`;
    outputLength += xml.length;
    if (outputLength > 20 * 1024 * 1024) throw new RangeError("Metafile preview is too large");
    body.push(xml);
  };
  let mask: { id: string; box: string } | undefined;
  let path: string[] | undefined;
  let recording = false;
  let points = 0;
  let records = 0;
  const add = (geometry: string, closed: boolean, stroke = true) => {
    const { line, fill } = state;
    const dash = line.dash ? ` stroke-dasharray="${line.dash}"` : "";
    emit(`<${geometry} fill="${closed ? fill : "none"}" stroke="${stroke ? line.stroke : "none"}" stroke-width="${line.width}"${dash}/>`);
  };

  const segment = (command: string) => {
    const start = "M" + formatNumbers(state.cursor);
    if (recording && path) {
      if (!path.length) path.push(start);
      path.push(command);
    } else {
      add(`path d="${start} ${command}"`, false);
    }
  };

  while (at < limit && ++records <= 30000) {
    const size = emf ? file.u32(at + 4) : file.u32(at) * 2;
    const type = emf ? file.u32(at) : file.u16(at + 4);
    const prefix = emf ? 8 : 6;
    if (size < prefix || at + size > limit || (emf && size % 4)) return;
    const data = file.subrecord(at + prefix, size - prefix);
    at += size;
    if (mask && type !== 81) return;
    if (type === (emf ? 14 : 0)) {
      const view: Rect = [...origin, ...extent];
      if (recording || !body.length || extent[0] <= 0 || extent[1] <= 0) return;
      const scale = Math.min(2, 2048 / Math.max(...extent));
      return `<svg xmlns="http://www.w3.org/2000/svg" width="${Math.ceil(extent[0] * scale)}" height="${Math.ceil(extent[1] * scale)}" viewBox="${formatNumbers(view)}"><defs>${defs.join("")}</defs>${body.join("")}</svg>`;
    }
    // WMF stack parameters are reversed, except in embedded POINT arrays.
    const point = (offset: number): Point => {
      if (emf) return [data.i32(offset), data.i32(offset + 4)];
      const [y, x] = data.point(offset, true);
      return [x, y];
    };
    if (type === (emf ? 33 : 0x001e)) { // SaveDC
      if (saved.length >= 256) return;
      saved.push({ ...state });
    } else if (type === (emf ? 34 : 0x0127)) {
      const level = emf ? data.i32(0) : data.i16(0);
      const index = level < 0 ? saved.length + level : level - 1;
      if (!saved[index]) return;
      state = saved[index];
      saved.length = index;
    } else if (type === (emf ? 10 : 0x020b)) {
      state.window = point(0);
    } else if (type === (emf ? 12 : 0x020d)) {
      state.viewport = point(0);
    } else if (type === (emf ? 9 : 0x020c) || type === (emf ? 11 : 0x020e)) {
      const size = point(0);
      if (!size[0] || !size[1]) return;
      if (type === (emf ? 9 : 0x020c)) state.windowSize = size;
      else state.viewportSize = size;
      if (!emf && !body.length) {
        const target = state.viewportSize ?? state.windowSize!;
        extent = [Math.abs(target[0]), Math.abs(target[1])];
      }
    } else if (emf && (type === 35 || type === 36)) {
      const mode = type === 35 ? 4 : data.u32(24);
      // GDI uses row vectors. Reverse the order for SVG column vectors.
      if (mode === 1) state.world = IDENTITY;
      else if (mode === 2) state.world = multiply(state.world, data.matrix(0));
      else if (mode === 3) state.world = multiply(data.matrix(0), state.world);
      else if (mode === 4) state.world = data.matrix(0);
      else return;
    } else if (type === (emf ? 30 : 0x0416)) { // IntersectClipRect in device space
      const [x, y] = point(emf ? 0 : 4);
      const [r, b] = point(emf ? 8 : 0);
      if (state.clips.length >= 32) return;
      const id = clip([x, y, Math.max(0, r - x), Math.max(0, b - y)], mapping(state));
      state.clips = [...state.clips, id];
    } else if (emf && type === 19) {
      state.evenOdd = data.u32(0) === 1;
    } else if (emf && type === 67) { // SelectClipPath
      const mode = data.u32(0);
      if (recording || !path?.length || (mode !== 1 && mode !== 5) || defs.length >= 4096) return;
      if (mode === 5) state.clips = [];
      if (state.clips.length >= 32) return;
      const id = "clip" + defs.length;
      const rule = state.evenOdd ? "evenodd" : "nonzero";
      defs.push(`<clipPath id="${id}"><path d="${path.join(" ")}" transform="${transform(mapping(state))}" clip-rule="${rule}"/></clipPath>`);
      state.clips = [...state.clips, id];
      path = undefined;
    } else if (emf && type === 75 && data.u32(0) === 0 && data.u32(4) === 5) {
      state.clips = [];
    } else if (type === (emf ? 24 : 0x0209)) {
      state.ink = rgb(data.u32(0));
    } else if (type === (emf ? 25 : 0x0201)) {
      state.background = rgb(data.u32(0));
    } else if (type === (emf ? 22 : 0x012e)) {
      state.align = emf ? data.u32(0) : data.u16(0);
    } else if (emf ? type === 83 || type === 84 : type === 0x0521 || type === 0x0a32) {
      const xml = gdiText(data, emf, type, state, clip);
      if (xml === undefined) return;
      if (xml) emit(xml);
    } else if (emf && type === 95) { // ExtCreatePen with a solid brush
      if (data.u32(28) !== 0 || data.u32(40) !== 0) return;
      tools.set(data.u32(0), pen(data.u32(20), data.u32(24), data.u32(32)));
    } else if (emf && type === 81) { // StretchDIBits
      if (!bitmap || data.i32(24) || data.i32(28) || data.u32(56) || recording) return;
      const box = rectangle([data.i32(16), data.i32(20), data.i32(64), data.i32(68)]);
      if (data.i32(64) <= 0 || data.i32(68) <= 0) return;
      const src = bitmap(file.slice(at - size, size), data.i32(32), data.i32(36));
      if (!src) return;
      const image = `<image ${box} preserveAspectRatio="none" href="${src}"/>`;
      const op = data.u32(60);
      if (op === 0xee0086 && !mask && defs.length < 4096) {
        // SRCPAINT 的黑白掩码与紧邻的 SRCAND 彩图共同描述透明位图。
        const id = "mask" + defs.length;
        defs.push(`<mask id="${id}" maskUnits="userSpaceOnUse" ${box}>${image}</mask>`);
        mask = { id, box };
      } else if (op === 0x8800c6 && mask?.box === box) {
        emit(`<g mask="url(#${mask.id})">${image}</g>`);
        mask = undefined;
      } else if (op === 0xcc0020 && !mask) {
        emit(image);
      } else return;
    } else if (emf && type === 76 && data.u32(32) === 0xaa0029) {
      continue; // DST keeps the existing pixels.
    } else if (emf ? [38, 39, 82].includes(type) : [0x02fa, 0x02fc, 0x02fb].includes(type)) {
      const key = emf ? data.u32(0) : next;
      const pos = emf ? 4 : 0;
      if (type === (emf ? 82 : 0x02fb)) {
        tools.set(key, readGdiFont(data, emf));
      } else if (type === (emf ? 38 : 0x02fa)) {
        tools.set(key, pen(data.u16(pos), emf ? data.i32(8) : data.point(2, true)[0], data.u32(emf ? 16 : 6)));
      } else {
        const style = data.u16(pos);
        if (style > 1) return;
        tools.set(key, { fill: style === 1 ? "none" : rgb(data.u32(emf ? 8 : 2)) });
      }
      if (!emf) while (tools.has(next)) next++;
    } else if (type === (emf ? 37 : 0x012d)) {
      const key = emf ? data.u32(0) : data.u16(0);
      const flag = emf ? 0x80000000 : 0x8000;
      const tool = key >= flag ? stock(key - flag) : tools.get(key);
      if (!tool) return;
      if ("fill" in tool) state.fill = tool.fill;
      else if ("stroke" in tool) state.line = tool;
      else state.font = tool;
    } else if (type === (emf ? 40 : 0x01f0)) {
      const key = emf ? data.u32(0) : data.u16(0);
      tools.delete(key);
      next = Math.min(next, key);
    } else if (emf && type === 59) { // BeginPath
      path = [];
      recording = true;
    } else if (emf && type === 60) {
      if (!recording) return;
      recording = false;
    } else if (emf && type === 61) {
      if (!recording || !path?.length) return;
      path.push("Z");
    } else if (emf && type === 68) {
      recording = false;
      path = undefined;
    } else if (emf && type >= 62 && type <= 64) {
      if (recording || !path?.length) return;
      add(`path d="${path.join(" ")}"`, type !== 64, type !== 62);
      path = undefined;
    } else if (type === (emf ? 27 : 0x0214) || type === (emf ? 54 : 0x0213)) {
      const target = point(0);
      if (type === (emf ? 54 : 0x0213)) segment("L" + formatNumbers(target));
      else if (recording) path!.push("M" + formatNumbers(target));
      state.cursor = target;
    } else if (type === (emf ? 42 : 0x0418) || type === (emf ? 43 : 0x041b)) {
      const [x, y] = point(emf ? 0 : 4);
      const [right, bottom] = point(emf ? 8 : 0);
      if (right <= x || bottom <= y) return;
      const w = right - x, h = bottom - y;
      if (recording) {
        if (type === 42) return;
        path!.push(`M${x} ${y} H${right} V${bottom} H${x} Z`);
        continue;
      }
      add(type === (emf ? 42 : 0x0418)
        ? `ellipse cx="${x + w / 2}" cy="${y + h / 2}" rx="${w / 2}" ry="${h / 2}"`
        : `rect x="${x}" y="${y}" width="${w}" height="${h}"`, true);
    } else if (emf ? [2, 3, 4, 5, 6, 85, 86, 87, 88, 89].includes(type) : [0x0324, 0x0325].includes(type)) {
      const n = emf ? data.u32(16) : data.u16(0);
      const short = !emf || type >= 85;
      const start = emf ? 20 : 2;
      const step = short ? 4 : 8;
      points += n;
      const relativeToCursor = emf && [5, 6, 88, 89].includes(type);
      const bezier = emf && [2, 5, 85, 88].includes(type);
      if (n < (relativeToCursor ? 1 : 2) || points > 150000 || !data.has(start, step * n)) return;
      if (bezier && (n - (relativeToCursor ? 0 : 1)) % 3) return;
      const vertex = (i: number) => short ? data.point(start + i * step, true) : point(start + i * step);
      const values = Array.from({ length: n }, (_, i) => formatNumbers(vertex(i)));
      const command = bezier ? "C" : "L";
      if (relativeToCursor) {
        segment(command + values.join(" "));
        state.cursor = vertex(n - 1);
      } else {
        const closed = emf ? type === 3 || type === 86 : type === 0x0324;
        if (recording || bezier) {
          const d = `M${values[0]} ${command}${values.slice(1).join(" ")}${closed ? " Z" : ""}`;
          if (recording) path!.push(d);
          else add(`path d="${d}"`, false);
        } else {
          add(`${closed ? "polygon" : "polyline"} points="${values.join(" ")}"`, closed);
        }
      }
    } else if (!(emf ? [13, 17, 18, 20, 21, 28, 48, 58, 70, 98, 115] : [0x0102, 0x0103, 0x0106, 0x0107]).includes(type)) {
      return;
    }
  }
  return;
}
