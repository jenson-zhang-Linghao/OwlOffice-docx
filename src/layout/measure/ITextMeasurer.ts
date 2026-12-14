import type { RunStyle } from "../../model/style/RunStyle";

export interface ITextMeasurer {
  measure(text: string, style: RunStyle | undefined, charCode: number, docxCell?: boolean): number;
  /** 相同字体下开启字偶距后的字对宽度差，单位为未做水平缩放的 CSS 像素。 */
  kerning?(pair: string, style: RunStyle, charCode: number, docxCell?: boolean): number;
  inkBounds?(text: string, style: RunStyle | undefined, charCode: number, docxCell?: boolean): { left: number; right: number } | undefined;
}
