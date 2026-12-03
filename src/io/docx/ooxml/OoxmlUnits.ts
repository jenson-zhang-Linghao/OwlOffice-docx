import { emuToPx, halfPointToPx, parseNumber, twipToPx } from "../../../shared/units";

const POINTS_PER_UNIT: Record<string, number> = {
  mm: 72 / 25.4,
  cm: 72 / 2.54,
  in: 72,
  pt: 1,
  pc: 12,
  pi: 12,
};

/** Strict WordprocessingML also permits a decimal measure with an explicit unit. */
function universalPoints(value: string | undefined): number | undefined {
  const match = /^([+-]?(?:\d+(?:\.\d+)?|\.\d+))(mm|cm|in|pt|pc|pi)$/.exec(value?.trim() ?? "");
  return match ? Number(match[1]) * POINTS_PER_UNIT[match[2]] : undefined;
}

export function readTwips(value: string | undefined): number | undefined {
  const points = universalPoints(value);
  return points === undefined ? parseNumber(value) : points * 20;
}

export function readHalfPoints(value: string | undefined): number | undefined {
  const points = universalPoints(value);
  return points === undefined ? parseNumber(value) : points * 2;
}

export function readTablePercentage(value: string | undefined): number | undefined {
  if (value?.trim().endsWith("%")) {
    return parseNumber(value.trim().slice(0, -1));
  }
  const raw = parseNumber(value);
  return raw === undefined ? undefined : raw / 50;
}

export class OoxmlUnits {
  twipToPx(value: string | undefined): number | undefined {
    const n = readTwips(value);
    return n == null ? undefined : twipToPx(n);
  }

  emuToPx(value: string | undefined): number | undefined {
    const n = parseNumber(value);
    return n == null ? undefined : emuToPx(n);
  }

  halfPointToPx(value: string | undefined): number | undefined {
    const n = readHalfPoints(value);
    return n == null ? undefined : halfPointToPx(n);
  }
}
