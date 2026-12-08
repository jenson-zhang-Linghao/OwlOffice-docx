import type { Paragraph } from "../model/block/Paragraph";
import type { CharacterSpacingControl } from "../model/document/Document";
import type { ITextMeasurer } from "./measure/ITextMeasurer";

export interface LayoutConstraints {
  contentWidth: number;
  contentHeight: number;
  leftMargin?: number;
  topMargin?: number;
  /** 当前 Story 的纵坐标原点距纸张顶端的距离。 */
  storyTop?: number;
  pageWidth?: number;
  pageHeight?: number;
  linePitchPx?: number;
  sectionGridPitches?: readonly (number | undefined)[];
  adjustLineHeightInTable?: boolean;
  balanceSpaceWidth?: boolean;
  characterSpacingControl?: CharacterSpacingControl;
  defaultTabStopTwip?: number;
  decimalSymbol?: string;
  measurer: ITextMeasurer;
  paginate?: boolean;
}

export function paragraphGridPitch(
  { linePitchPx, sectionGridPitches }: Pick<LayoutConstraints, "linePitchPx" | "sectionGridPitches">,
  paragraph: Paragraph | null,
): number | undefined {
  return sectionGridPitches?.length && paragraph
    ? sectionGridPitches[Math.min(paragraph.sectionIndex, sectionGridPitches.length - 1)]
    : linePitchPx;
}
