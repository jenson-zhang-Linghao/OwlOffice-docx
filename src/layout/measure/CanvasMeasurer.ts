import type { Draw } from "../../render/canvas/Draw";
import type { RunStyle } from "../../model/style/RunStyle";
import { fontCss, glyphSizeOf } from "./FontSpec";
import type { ITextMeasurer } from "./ITextMeasurer";

interface InkBounds {
  left: number;
  right: number;
}

/** 按绘制字号测宽，避免大字号缩放在字体回退时把宽度缩没。 */
export class CanvasMeasurer implements ITextMeasurer {
  private readonly cache = new Map<string, number>();
  private readonly pairCache = new Map<string, number>();
  private readonly inkCache = new Map<string, InkBounds | undefined>();

  constructor(private readonly draw: Draw) {}

  measure(text: string, style: RunStyle | undefined, charCode: number, docxCell = false): number {
    if (!text) {
      return 0;
    }
    const font = fontCss(style, charCode, undefined, docxCell);
    const key = `${font}\0${text}`;
    let width = this.cache.get(key);
    if (width == null) {
      this.draw.setFont(font);
      width = this.draw.measureText(text);
      this.cache.set(key, width);
    }
    return width > 0 ? width : text.length * glyphSizeOf(style) * 0.5;
  }

  kerning(pair: string, style: RunStyle, charCode: number, docxCell = false): number {
    const ctx = this.draw.ctx;
    if (!("fontKerning" in ctx)) return 0;
    const font = fontCss(style, charCode, undefined, docxCell);
    const key = `${font}\0${pair}`;
    const cached = this.pairCache.get(key);
    if (cached != null) return cached;
    this.draw.setFont(font);
    const previous = ctx.fontKerning;
    try {
      // 同一字对测两次，避免把连字造成的宽度差当成字偶距。
      ctx.fontKerning = "normal";
      const width = this.draw.measureText(pair);
      ctx.fontKerning = "none";
      const delta = width - this.draw.measureText(pair);
      this.pairCache.set(key, delta);
      return delta;
    } finally {
      ctx.fontKerning = previous;
    }
  }

  inkBounds(text: string, style: RunStyle | undefined, charCode: number, docxCell = false): InkBounds | undefined {
    const font = fontCss(style, charCode, undefined, docxCell);
    const key = `${font}\0${text}`;
    if (this.inkCache.has(key)) {
      return this.inkCache.get(key);
    }
    this.draw.setFont(font);
    const { actualBoundingBoxLeft, actualBoundingBoxRight } = this.draw.ctx.measureText(text);
    const left = -actualBoundingBoxLeft;
    const right = actualBoundingBoxRight;
    const bounds = Number.isFinite(left) && Number.isFinite(right) && right > left ? { left, right } : undefined;
    this.inkCache.set(key, bounds);
    return bounds;
  }
}
