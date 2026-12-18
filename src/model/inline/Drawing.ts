import type { RunStyle } from "../style/RunStyle";
import type { GraphicShape } from "../graphic/Shape";
import type { PictureAppearance } from "../graphic/PictureAppearance";

export type WrapType = "none" | "square" | "tight" | "through" | "nowrap";
export type WrapSide = "both" | "left" | "right" | "largest";

export interface WrapPoint {
  x: number;
  y: number;
}

export interface DrawingAnchor {
  leftFrom?: string;
  left?: number;
  leftAlign?: string;
  topFrom?: string;
  top?: number;
  topAlign?: string;
  wrapType?: WrapType;
  wrapSide?: WrapSide;
  behind?: boolean;
  zIndex?: number;
  distLeft?: number;
  distRight?: number;
  distTop?: number;
  distBottom?: number;
  polygon?: WrapPoint[];
  polygonExtent?: { width: number; height: number };
  effectExtent?: { left: number; right: number; top: number; bottom: number };
  simplePosition?: WrapPoint;
  layoutInCell?: boolean;
  allowOverlap?: boolean;
}

export interface EmbeddedPicture {
  readonly xml: string;
  readonly previewSource: string;
  readonly extension: string;
  readonly contentType: string;
  readonly base64: string;
}

export class Drawing {
  width = 0;
  height = 0;
  /** 浏览器用来绘制的 data URL。 */
  url?: string;
  /** 写回用的原始字节。EMF、WMF、TIFF 画布上用的是抽出来的位图，这里仍保留原件。 */
  sourceUrl?: string;
  /** DOC PICF uses thousandths of the goal size. Keep the factors for fractional-twip extents. */
  docPictureScale?: { x: number; y: number };
  /** Style of an optional nonprinting DOC picture prefix. */
  docPicturePrefix?: RunStyle;
  /** 原始内嵌对象及其兼容性预览。画布仍按普通图片编辑。 */
  embeddedPicture?: EmbeddedPicture;
  position: "inline" | "anchor" = "inline";
  /** 缩放时锁住宽高比，和 Word 图片默认一致。 */
  lockAspect = true;
  anchorSet?: DrawingAnchor;
  /** 移动命令本次排版的目标页，提交后写入相对纸张的偏移。 */
  dropPage?: number;
  /** 顺时针旋转角度（度）。 */
  rotation?: number;
  /** 水平翻转。 */
  flipH?: boolean;
  /** 垂直翻转。 */
  flipV?: boolean;
  /** 对象名称（选择窗格与 OOXML wp:docPr 显示）。 */
  name?: string;
  description?: string;
  pictureAppearance?: PictureAppearance;
  /** 是否在选择窗格中隐藏。 */
  hidden?: boolean;
  /** 预设形状或文本框。没有 url 时按形状画，不再画灰块。 */
  shape?: GraphicShape;
}
