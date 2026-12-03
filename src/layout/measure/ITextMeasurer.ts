import type { RunStyle } from "../../model/style/RunStyle";

export interface ITextMeasurer {
  measure(text: string, style: RunStyle | undefined, charCode: number, docxCell?: boolean): number;
  inkBounds?(text: string, style: RunStyle | undefined, charCode: number, docxCell?: boolean): { left: number; right: number } | undefined;
}
