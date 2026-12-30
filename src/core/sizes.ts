/** The font sizes Larger and Smaller go through (PowerPoint's), pt */
const STEPS = [8, 9, 10, 10.5, 11, 12, 14, 16, 18, 20, 24, 28, 32, 36, 40, 44, 48, 54, 60, 66, 72, 80, 88, 96]

/** the size one step larger or smaller than `pt`: below the list by a point, above it by ten */
export function stepSize(pt: number, d: 1 | -1): number {
  if (d > 0) return pt >= 96 ? Math.min(400, Math.floor(pt / 10) * 10 + 10) : pt < 8 ? Math.floor(pt) + 1 : STEPS.find((n) => n > pt)!
  if (pt <= 8) return Math.max(1, Math.ceil(pt) - 1)
  return pt > 96 ? Math.max(96, Math.ceil(pt / 10) * 10 - 10) : [...STEPS].reverse().find((n) => n < pt)!
}
