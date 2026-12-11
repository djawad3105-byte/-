import { Point2D, ScanAdjustments, ScanFilter } from '../types/document';

export const DEFAULT_SCAN_ADJUSTMENTS: ScanAdjustments = {
  brightness: 0,
  contrast: 0,
  sharpness: 30,
};

export interface DetectionResult {
  corners: [Point2D, Point2D, Point2D, Point2D];
  confidence: number; // 0..1
  detected: boolean;
}

// Clean 88% centered inset fallback frame when sheet edges are ambiguous
export const FALLBACK_CORNERS: [Point2D, Point2D, Point2D, Point2D] = [
  { x: 0.06, y: 0.06 },
  { x: 0.94, y: 0.06 },
  { x: 0.94, y: 0.94 },
  { x: 0.06, y: 0.94 },
];

function clamp(v: number, lo: number, hi: number): number {
  return v < lo ? lo : v > hi ? hi : v;
}

/**
 * Downsamples an RGBA buffer to fit within maxDim using fast area/grid sampling
 */
export function downsampleRgba(
  src: Uint8ClampedArray,
  srcW: number,
  srcH: number,
  maxDim: number
): { data: Uint8ClampedArray; width: number; height: number } {
  const scale = Math.min(1, maxDim / Math.max(srcW, srcH));
  const dstW = Math.max(32, Math.round(srcW * scale));
  const dstH = Math.max(32, Math.round(srcH * scale));
  if (dstW === srcW && dstH === srcH) {
    return { data: new Uint8ClampedArray(src), width: srcW, height: srcH };
  }
  const out = new Uint8ClampedArray(dstW * dstH * 4);
  const rx = srcW / dstW;
  const ry = srcH / dstH;
  for (let y = 0; y < dstH; y++) {
    const sy = Math.min(srcH - 1, Math.floor((y + 0.5) * ry));
    for (let x = 0; x < dstW; x++) {
      const sx = Math.min(srcW - 1, Math.floor((x + 0.5) * rx));
      const si = (sy * srcW + sx) * 4;
      const di = (y * dstW + x) * 4;
      out[di] = src[si];
      out[di + 1] = src[si + 1];
      out[di + 2] = src[si + 2];
      out[di + 3] = 255;
    }
  }
  return { data: out, width: dstW, height: dstH };
}

function gaussianBlur5x5(src: Float32Array, w: number, h: number): Float32Array {
  const tmp = new Float32Array(w * h);
  const dst = new Float32Array(w * h);
  for (let y = 0; y < h; y++) {
    const row = y * w;
    for (let x = 0; x < w; x++) {
      const xm2 = x >= 2 ? x - 2 : 0;
      const xm1 = x >= 1 ? x - 1 : 0;
      const xp1 = x + 1 < w ? x + 1 : w - 1;
      const xp2 = x + 2 < w ? x + 2 : w - 1;
      tmp[row + x] =
        (src[row + xm2] +
          4 * src[row + xm1] +
          6 * src[row + x] +
          4 * src[row + xp1] +
          src[row + xp2]) *
        0.0625;
    }
  }
  for (let y = 0; y < h; y++) {
    const ym2 = (y >= 2 ? y - 2 : 0) * w;
    const ym1 = (y >= 1 ? y - 1 : 0) * w;
    const y0 = y * w;
    const yp1 = (y + 1 < h ? y + 1 : h - 1) * w;
    const yp2 = (y + 2 < h ? y + 2 : h - 1) * w;
    for (let x = 0; x < w; x++) {
      dst[y0 + x] =
        (tmp[ym2 + x] +
          4 * tmp[ym1 + x] +
          6 * tmp[y0 + x] +
          4 * tmp[yp1 + x] +
          tmp[yp2 + x]) *
        0.0625;
    }
  }
  return dst;
}

function orderQuadCorners(pts: Point2D[]): [Point2D, Point2D, Point2D, Point2D] {
  const cx = pts.reduce((s, p) => s + p.x, 0) / pts.length;
  const cy = pts.reduce((s, p) => s + p.y, 0) / pts.length;
  const sorted = [...pts].sort(
    (a, b) => Math.atan2(a.y - cy, a.x - cx) - Math.atan2(b.y - cy, b.x - cx)
  );
  let tlIdx = 0;
  let minSum = Infinity;
  for (let i = 0; i < sorted.length; i++) {
    const s = sorted[i].x + sorted[i].y;
    if (s < minSum) {
      minSum = s;
      tlIdx = i;
    }
  }
  return [
    sorted[tlIdx],
    sorted[(tlIdx + 1) % 4],
    sorted[(tlIdx + 2) % 4],
    sorted[(tlIdx + 3) % 4],
  ];
}

function polygonArea(pts: Point2D[]): number {
  let area = 0;
  for (let i = 0; i < pts.length; i++) {
    const j = (i + 1) % pts.length;
    area += pts[i].x * pts[j].y - pts[j].x * pts[i].y;
  }
  return Math.abs(area) * 0.5;
}

function convexHull(points: Point2D[]): Point2D[] {
  if (points.length <= 3) return points;
  const pts = [...points].sort((a, b) => (a.x === b.x ? a.y - b.y : a.x - b.x));
  const cross = (o: Point2D, a: Point2D, b: Point2D) =>
    (a.x - o.x) * (b.y - o.y) - (a.y - o.y) * (b.x - o.x);

  const lower: Point2D[] = [];
  for (const p of pts) {
    while (lower.length >= 2 && cross(lower[lower.length - 2], lower[lower.length - 1], p) <= 0) {
      lower.pop();
    }
    lower.push(p);
  }
  const upper: Point2D[] = [];
  for (let i = pts.length - 1; i >= 0; i--) {
    const p = pts[i];
    while (upper.length >= 2 && cross(upper[upper.length - 2], upper[upper.length - 1], p) <= 0) {
      upper.pop();
    }
    upper.push(p);
  }
  lower.pop();
  upper.pop();
  return lower.concat(upper);
}

function perpDistance(pt: Point2D, lineStart: Point2D, lineEnd: Point2D): number {
  const dx = lineEnd.x - lineStart.x;
  const dy = lineEnd.y - lineStart.y;
  const len = Math.hypot(dx, dy);
  if (len < 1e-6) return Math.hypot(pt.x - lineStart.x, pt.y - lineStart.y);
  return (
    Math.abs(dy * pt.x - dx * pt.y + lineEnd.x * lineStart.y - lineEnd.y * lineStart.x) / len
  );
}

function simplifyClosedPolygonDP(pts: Point2D[], epsilon: number): Point2D[] {
  if (pts.length <= 4) return pts;
  let maxDist = -1;
  let splitIdx = 1;
  for (let i = 1; i < pts.length; i++) {
    const d = Math.hypot(pts[i].x - pts[0].x, pts[i].y - pts[0].y);
    if (d > maxDist) {
      maxDist = d;
      splitIdx = i;
    }
  }
  const dp = (arr: Point2D[]): Point2D[] => {
    if (arr.length <= 2) return arr;
    let dmax = 0;
    let index = 0;
    const end = arr.length - 1;
    for (let i = 1; i < end; i++) {
      const d = perpDistance(arr[i], arr[0], arr[end]);
      if (d > dmax) {
        index = i;
        dmax = d;
      }
    }
    if (dmax > epsilon) {
      const r1 = dp(arr.slice(0, index + 1));
      const r2 = dp(arr.slice(index));
      return r1.slice(0, -1).concat(r2);
    }
    return [arr[0], arr[end]];
  };

  const part1 = dp(pts.slice(0, splitIdx + 1));
  const part2 = dp(pts.slice(splitIdx).concat([pts[0]]));
  return part1.slice(0, -1).concat(part2.slice(0, -1));
}

function hullToBestQuad(hull: Point2D[]): [Point2D, Point2D, Point2D, Point2D] | null {
  if (hull.length < 4) return null;
  let perim = 0;
  for (let i = 0; i < hull.length; i++) {
    const j = (i + 1) % hull.length;
    perim += Math.hypot(hull[j].x - hull[i].x, hull[j].y - hull[i].y);
  }
  if (perim < 1) return null;

  for (let k = 1; k <= 20; k++) {
    const simplified = simplifyClosedPolygonDP(hull, perim * (k * 0.006));
    if (simplified.length === 4) {
      return orderQuadCorners(simplified);
    }
    if (simplified.length < 4) break;
  }

  let tl = hull[0];
  let br = hull[0];
  let tr = hull[0];
  let bl = hull[0];
  let minSum = Infinity;
  let maxSum = -Infinity;
  let maxDiff = -Infinity;
  let minDiff = Infinity;
  for (const p of hull) {
    const sum = p.x + p.y;
    const diff = p.x - p.y;
    if (sum < minSum) {
      minSum = sum;
      tl = p;
    }
    if (sum > maxSum) {
      maxSum = sum;
      br = p;
    }
    if (diff > maxDiff) {
      maxDiff = diff;
      tr = p;
    }
    if (diff < minDiff) {
      minDiff = diff;
      bl = p;
    }
  }
  return orderQuadCorners([tl, tr, br, bl]);
}

function isQuadGeometryValid(
  quad: [Point2D, Point2D, Point2D, Point2D],
  w: number,
  h: number
): boolean {
  const area = polygonArea(quad);
  const ratio = area / (w * h);
  if (ratio < 0.18 || ratio > 0.975) return false;

  let sign = 0;
  for (let i = 0; i < 4; i++) {
    const a = quad[i];
    const b = quad[(i + 1) % 4];
    const c = quad[(i + 2) % 4];
    const v1x = a.x - b.x;
    const v1y = a.y - b.y;
    const v2x = c.x - b.x;
    const v2y = c.y - b.y;
    const cross = v1x * v2y - v1y * v2x;
    if (Math.abs(cross) < 1e-4) return false;
    const curSign = cross > 0 ? 1 : -1;
    if (sign === 0) sign = curSign;
    else if (sign !== curSign) return false;

    const len1 = Math.hypot(v1x, v1y);
    const len2 = Math.hypot(v2x, v2y);
    if (len1 < Math.min(w, h) * 0.22 || len2 < Math.min(w, h) * 0.22) return false;
    const cosAng = clamp((v1x * v2x + v1y * v2y) / (len1 * len2), -1, 1);
    const angleDeg = (Math.acos(cosAng) * 180) / Math.PI;
    if (angleDeg < 50 || angleDeg > 130) return false;
  }
  return true;
}

/**
 * Scores candidate quadrilateral strongly favoring OUTER physical paper boundary over inner tables/clutter:
 * - Verifies ALL 4 sides individually have real edge gradient support
 * - Penalizes quads where outside-side pixels are bright white paper (indicating inner table box!)
 */
function scoreOuterSheetQuad(
  quad: [Point2D, Point2D, Point2D, Point2D],
  mag: Float32Array,
  blurred: Float32Array,
  borderMeanLum: number,
  w: number,
  h: number
): number {
  let edgeStrengthSum = 0;
  let outerTransitionSteps = 0;
  let innerTablePenalty = 0;
  let minSideHitRatio = 1;
  const samples = 24;

  const cx = (quad[0].x + quad[1].x + quad[2].x + quad[3].x) * 0.25;
  const cy = (quad[0].y + quad[1].y + quad[2].y + quad[3].y) * 0.25;

  for (let e = 0; e < 4; e++) {
    const p1 = quad[e];
    const p2 = quad[(e + 1) % 4];
    let sideEdgeHits = 0;
    for (let s = 1; s < samples; s++) {
      const t = s / samples;
      const px = p1.x + (p2.x - p1.x) * t;
      const py = p1.y + (p2.y - p1.y) * t;

      let localMax = 0;
      const ix = clamp(Math.round(px), 1, w - 2);
      const iy = clamp(Math.round(py), 1, h - 2);
      for (let dy = -2; dy <= 2; dy++) {
        const yy = clamp(iy + dy, 0, h - 1);
        for (let dx = -2; dx <= 2; dx++) {
          const xx = clamp(ix + dx, 0, w - 1);
          const m = mag[yy * w + xx];
          if (m > localMax) localMax = m;
        }
      }
      edgeStrengthSum += Math.min(110, localMax);
      if (localMax > 18) sideEdgeHits++;

      const nx = cx - px;
      const ny = cy - py;
      const nLen = Math.hypot(nx, ny) || 1;
      const inX = clamp(Math.round(px + (nx / nLen) * 7), 0, w - 1);
      const inY = clamp(Math.round(py + (ny / nLen) * 7), 0, h - 1);
      const outX = clamp(Math.round(px - (nx / nLen) * 7), 0, w - 1);
      const outY = clamp(Math.round(py - (ny / nLen) * 7), 0, h - 1);

      const inLum = blurred[inY * w + inX];
      const outLum = blurred[outY * w + outX];

      if (inLum > outLum + 12) {
        outerTransitionSteps++;
      } else if (outLum > borderMeanLum + 28 && Math.abs(inLum - outLum) < 16) {
        innerTablePenalty++;
      }
    }
    const sideRatio = sideEdgeHits / (samples - 1);
    if (sideRatio < minSideHitRatio) minSideHitRatio = sideRatio;
  }

  // Reject incomplete quads where a whole side has virtually no supporting edge
  if (minSideHitRatio < 0.28) return -10;

  const totalProbes = 4 * (samples - 1);
  const areaRatio = polygonArea(quad) / (w * h);
  const avgEdge = edgeStrengthSum / totalProbes;
  const stepRatio = outerTransitionSteps / totalProbes;
  const innerPenaltyRatio = innerTablePenalty / totalProbes;

  return (
    avgEdge * 0.48 +
    stepRatio * 54 +
    minSideHitRatio * 24 +
    areaRatio * 30 -
    innerPenaltyRatio * 52
  );
}

/**
 * Expands quad corners slightly outward from centroid (~1.4% safe margin)
 * so borders hug the physical edge accurately without clipping outer lines or numerals.
 */
function expandQuadWithSafeMargin(
  corners: [Point2D, Point2D, Point2D, Point2D],
  marginPct = 0.014
): [Point2D, Point2D, Point2D, Point2D] {
  const cx = (corners[0].x + corners[1].x + corners[2].x + corners[3].x) * 0.25;
  const cy = (corners[0].y + corners[1].y + corners[2].y + corners[3].y) * 0.25;
  const scale = 1 + marginPct * 2;
  return corners.map((pt) => ({
    x: clamp(cx + (pt.x - cx) * scale, 0.005, 0.995),
    y: clamp(cy + (pt.y - cy) * scale, 0.005, 0.995),
  })) as [Point2D, Point2D, Point2D, Point2D];
}

interface HoughLine {
  thetaRad: number;
  rho: number;
  votes: number;
  cos: number;
  sin: number;
}

function intersectHoughLines(l1: HoughLine, l2: HoughLine): Point2D | null {
  const det = l1.cos * l2.sin - l2.cos * l1.sin;
  if (Math.abs(det) < 0.25) return null; // Nearly parallel lines
  const x = (l2.sin * l1.rho - l1.sin * l2.rho) / det;
  const y = (l1.cos * l2.rho - l2.cos * l1.rho) / det;
  return { x, y };
}

function findHoughQuadCandidates(
  strong: Uint8Array,
  gxArr: Float32Array,
  gyArr: Float32Array,
  mag: Float32Array,
  w: number,
  h: number
): Array<[Point2D, Point2D, Point2D, Point2D]> {
  const numAngles = 180;
  const diag = Math.ceil(Math.hypot(w, h));
  const numRhos = diag * 2 + 1;
  const accum = new Float32Array(numAngles * numRhos);
  const cosTab = new Float32Array(numAngles);
  const sinTab = new Float32Array(numAngles);

  for (let a = 0; a < numAngles; a++) {
    const rad = (a * Math.PI) / 180;
    cosTab[a] = Math.cos(rad);
    sinTab[a] = Math.sin(rad);
  }

  // Gradient-guided Hough voting: only vote +/- 7 deg around gradient normal
  for (let y = 2; y < h - 2; y++) {
    const row = y * w;
    for (let x = 2; x < w - 2; x++) {
      const idx = row + x;
      if (!strong[idx]) continue;
      let gradDeg = Math.round((Math.atan2(gyArr[idx], gxArr[idx]) * 180) / Math.PI);
      if (gradDeg < 0) gradDeg += 180;
      if (gradDeg >= 180) gradDeg -= 180;
      const weight = Math.min(3.5, Math.max(1, mag[idx] / 36));

      for (let da = -7; da <= 7; da++) {
        let a = gradDeg + da;
        if (a < 0) a += 180;
        else if (a >= 180) a -= 180;
        const rho = Math.round(x * cosTab[a] + y * sinTab[a]) + diag;
        if (rho >= 0 && rho < numRhos) {
          accum[a * numRhos + rho] += weight;
        }
      }
    }
  }

  // Peak extraction with non-max suppression in (theta, rho)
  const rawPeaks: HoughLine[] = [];
  const minVotes = Math.min(w, h) * 0.24;

  for (let a = 0; a < numAngles; a++) {
    const rowBase = a * numRhos;
    for (let r = 2; r < numRhos - 2; r++) {
      const v = accum[rowBase + r];
      if (v < minVotes) continue;
      rawPeaks.push({
        thetaRad: (a * Math.PI) / 180,
        rho: r - diag,
        votes: v,
        cos: cosTab[a],
        sin: sinTab[a],
      });
    }
  }
  rawPeaks.sort((p, q) => q.votes - p.votes);

  const peaks: HoughLine[] = [];
  for (const cand of rawPeaks) {
    const tooClose = peaks.some((k) => {
      const dot = k.cos * cand.cos + k.sin * cand.sin;
      const dAng = Math.acos(Math.min(1, Math.abs(dot)));
      const dRho = dot >= 0 ? Math.abs(k.rho - cand.rho) : Math.abs(k.rho + cand.rho);
      return dAng < 0.14 && dRho < Math.min(w, h) * 0.08;
    });
    if (!tooClose) {
      peaks.push(cand);
      if (peaks.length >= 24) break;
    }
  }

  // Partition peaks into Top, Bottom (horizontal-ish: |sin| > 0.72), Left, Right (vertical-ish: |cos| > 0.72)
  const tops: HoughLine[] = [];
  const bottoms: HoughLine[] = [];
  const lefts: HoughLine[] = [];
  const rights: HoughLine[] = [];
  const cxMid = w * 0.5;
  const cyMid = h * 0.5;

  for (const l of peaks) {
    if (Math.abs(l.sin) >= 0.72) {
      const yAtMid = (l.rho - cxMid * l.cos) / l.sin;
      if (yAtMid > 0 && yAtMid < cyMid) tops.push(l);
      else if (yAtMid >= cyMid && yAtMid < h) bottoms.push(l);
    } else if (Math.abs(l.cos) >= 0.72) {
      const xAtMid = (l.rho - cyMid * l.sin) / l.cos;
      if (xAtMid > 0 && xAtMid < cxMid) lefts.push(l);
      else if (xAtMid >= cxMid && xAtMid < w) rights.push(l);
    }
  }

  const quads: Array<[Point2D, Point2D, Point2D, Point2D]> = [];
  const tList = tops.slice(0, 4);
  const rList = rights.slice(0, 4);
  const bList = bottoms.slice(0, 4);
  const lList = lefts.slice(0, 4);

  for (const tLine of tList) {
    for (const rLine of rList) {
      const tr = intersectHoughLines(tLine, rLine);
      if (!tr || tr.x < 0 || tr.x > w || tr.y < 0 || tr.y > h) continue;
      for (const bLine of bList) {
        const br = intersectHoughLines(rLine, bLine);
        if (!br || br.x < 0 || br.x > w || br.y < 0 || br.y > h) continue;
        for (const lLine of lList) {
          const bl = intersectHoughLines(bLine, lLine);
          const tl = intersectHoughLines(lLine, tLine);
          if (!bl || !tl) continue;
          if (
            tl.x < -w * 0.03 ||
            tl.x > w * 1.03 ||
            tl.y < -h * 0.03 ||
            tl.y > h * 1.03 ||
            bl.x < -w * 0.03 ||
            bl.x > w * 1.03 ||
            bl.y < -h * 0.03 ||
            bl.y > h * 1.03
          ) {
            continue;
          }
          const ordered = orderQuadCorners([
            { x: clamp(tl.x, 1, w - 1), y: clamp(tl.y, 1, h - 1) },
            { x: clamp(tr.x, 1, w - 1), y: clamp(tr.y, 1, h - 1) },
            { x: clamp(br.x, 1, w - 1), y: clamp(br.y, 1, h - 1) },
            { x: clamp(bl.x, 1, w - 1), y: clamp(bl.y, 1, h - 1) },
          ]);
          if (isQuadGeometryValid(ordered, w, h)) {
            quads.push(ordered);
          }
        }
      }
    }
  }
  return quads;
}

/**
 * Automatic OUTER sheet boundary & corner detection:
 * Combines Gradient-Guided Hough Quad intersection + Hole-Filled Sheet Segmentation + Canny contour,
 * rejecting incomplete edges & inner tables, and falling back to clean 88% inset frame if uncertain.
 */
export function detectDocumentCornersFromRgba(
  rgba: Uint8ClampedArray,
  srcW: number,
  srcH: number
): DetectionResult {
  const ds = downsampleRgba(rgba, srcW, srcH, 320);
  const w = ds.width;
  const h = ds.height;
  const pix = ds.data;
  const total = w * h;

  const gray = new Float32Array(total);
  for (let i = 0, p = 0; i < pix.length; i += 4, p++) {
    gray[p] = 0.299 * pix[i] + 0.587 * pix[i + 1] + 0.114 * pix[i + 2];
  }

  const blurred = gaussianBlur5x5(gray, w, h);

  let bLumSum = 0;
  let bRSum = 0;
  let bGSum = 0;
  let bBSum = 0;
  let bCount = 0;
  const borderBand = Math.max(3, Math.round(Math.min(w, h) * 0.032));
  for (let y = 0; y < h; y++) {
    for (let x = 0; x < w; x++) {
      if (x < borderBand || x >= w - borderBand || y < borderBand || y >= h - borderBand) {
        const idx = y * w + x;
        const pi = idx * 4;
        bLumSum += blurred[idx];
        bRSum += pix[pi];
        bGSum += pix[pi + 1];
        bBSum += pix[pi + 2];
        bCount++;
      }
    }
  }
  const borderMeanLum = bLumSum / Math.max(1, bCount);
  const borderMeanR = bRSum / Math.max(1, bCount);
  const borderMeanG = bGSum / Math.max(1, bCount);
  const borderMeanB = bBSum / Math.max(1, bCount);

  const gxArr = new Float32Array(total);
  const gyArr = new Float32Array(total);
  const mag = new Float32Array(total);
  const magSample: number[] = [];

  for (let y = 1; y < h - 1; y++) {
    const ym1 = (y - 1) * w;
    const y0 = y * w;
    const yp1 = (y + 1) * w;
    for (let x = 1; x < w - 1; x++) {
      const gx =
        -blurred[ym1 + x - 1] +
        blurred[ym1 + x + 1] -
        2 * blurred[y0 + x - 1] +
        2 * blurred[y0 + x + 1] -
        blurred[yp1 + x - 1] +
        blurred[yp1 + x + 1];
      const gy =
        -blurred[ym1 + x - 1] -
        2 * blurred[ym1 + x] -
        blurred[ym1 + x + 1] +
        blurred[yp1 + x - 1] +
        2 * blurred[yp1 + x] +
        blurred[yp1 + x + 1];
      const m = Math.hypot(gx, gy);
      const idx = y0 + x;
      gxArr[idx] = gx;
      gyArr[idx] = gy;
      mag[idx] = m;
      if ((x & 1) === 0 && (y & 1) === 0) magSample.push(m);
    }
  }

  magSample.sort((a, b) => a - b);
  const p85 = magSample[Math.floor(magSample.length * 0.85)] || 30;
  const highThresh = Math.max(22, Math.min(110, p85 * 1.1));
  const lowThresh = highThresh * 0.42;

  const nms = new Uint8Array(total);
  const strong = new Uint8Array(total);
  for (let y = 1; y < h - 1; y++) {
    const y0 = y * w;
    for (let x = 1; x < w - 1; x++) {
      const idx = y0 + x;
      const m = mag[idx];
      if (m < lowThresh) continue;
      let angle = (Math.atan2(gyArr[idx], gxArr[idx]) * 180) / Math.PI;
      if (angle < 0) angle += 180;

      let m1 = 0;
      let m2 = 0;
      if (angle < 22.5 || angle >= 157.5) {
        m1 = mag[idx - 1];
        m2 = mag[idx + 1];
      } else if (angle < 67.5) {
        m1 = mag[(y - 1) * w + x + 1];
        m2 = mag[(y + 1) * w + x - 1];
      } else if (angle < 112.5) {
        m1 = mag[(y - 1) * w + x];
        m2 = mag[(y + 1) * w + x];
      } else {
        m1 = mag[(y - 1) * w + x - 1];
        m2 = mag[(y + 1) * w + x + 1];
      }

      if (m >= m1 && m >= m2) {
        nms[idx] = m >= highThresh ? 2 : 1;
        if (m >= highThresh) strong[idx] = 1;
      }
    }
  }

  for (let pass = 0; pass < 2; pass++) {
    for (let y = 1; y < h - 1; y++) {
      for (let x = 1; x < w - 1; x++) {
        const idx = y * w + x;
        if (nms[idx] === 1 && !strong[idx]) {
          if (
            strong[idx - 1] ||
            strong[idx + 1] ||
            strong[idx - w] ||
            strong[idx + w] ||
            strong[idx - w - 1] ||
            strong[idx - w + 1] ||
            strong[idx + w - 1] ||
            strong[idx + w + 1]
          ) {
            strong[idx] = 1;
          }
        }
      }
    }
  }

  const closedEdges = new Uint8Array(total);
  for (let y = 1; y < h - 1; y++) {
    for (let x = 1; x < w - 1; x++) {
      const idx = y * w + x;
      if (
        strong[idx] ||
        strong[idx - 1] ||
        strong[idx + 1] ||
        strong[idx - w] ||
        strong[idx + w]
      ) {
        closedEdges[idx] = 1;
      }
    }
  }

  const candidates: Array<[Point2D, Point2D, Point2D, Point2D]> = [];
  const queue = new Int32Array(total);

  // Candidate 1: Gradient-Guided Hough Straight-Line Quad Intersections
  const houghQuads = findHoughQuadCandidates(strong, gxArr, gyArr, mag, w, h);
  for (const hq of houghQuads) {
    candidates.push(hq);
  }

  // Candidate 2: Hole-filled Physical Paper Sheet Mask (with clear border vs paper separation)
  let paperMax = 0;
  for (let i = 0; i < total; i++) {
    if (blurred[i] > paperMax) paperMax = blurred[i];
  }
  const lumDelta = paperMax - borderMeanLum;
  if (lumDelta > 24) {
    const lumThresh = borderMeanLum + Math.max(18, lumDelta * 0.34);
    const rawPaper = new Uint8Array(total);
    for (let i = 0; i < total; i++) {
      const pi = i * 4;
      const colorDist =
        Math.abs(pix[pi] - borderMeanR) +
        Math.abs(pix[pi + 1] - borderMeanG) +
        Math.abs(pix[pi + 2] - borderMeanB);
      if (blurred[i] >= lumThresh || (colorDist > 80 && blurred[i] > borderMeanLum + 10)) {
        rawPaper[i] = 1;
      }
    }

    const outerBg = new Uint8Array(total);
    let qHead = 0;
    let qTail = 0;
    for (let x = 0; x < w; x++) {
      if (!rawPaper[x]) {
        outerBg[x] = 1;
        queue[qTail++] = x;
      }
      const bIdx = (h - 1) * w + x;
      if (!rawPaper[bIdx] && !outerBg[bIdx]) {
        outerBg[bIdx] = 1;
        queue[qTail++] = bIdx;
      }
    }
    for (let y = 1; y < h - 1; y++) {
      const lIdx = y * w;
      if (!rawPaper[lIdx] && !outerBg[lIdx]) {
        outerBg[lIdx] = 1;
        queue[qTail++] = lIdx;
      }
      const rIdx = y * w + (w - 1);
      if (!rawPaper[rIdx] && !outerBg[rIdx]) {
        outerBg[rIdx] = 1;
        queue[qTail++] = rIdx;
      }
    }

    while (qHead < qTail) {
      const curr = queue[qHead++];
      const cx = curr % w;
      const cy = (curr - cx) / w;
      if (cx > 0) {
        const n = curr - 1;
        if (!rawPaper[n] && !outerBg[n]) {
          outerBg[n] = 1;
          queue[qTail++] = n;
        }
      }
      if (cx + 1 < w) {
        const n = curr + 1;
        if (!rawPaper[n] && !outerBg[n]) {
          outerBg[n] = 1;
          queue[qTail++] = n;
        }
      }
      if (cy > 0) {
        const n = curr - w;
        if (!rawPaper[n] && !outerBg[n]) {
          outerBg[n] = 1;
          queue[qTail++] = n;
        }
      }
      if (cy + 1 < h) {
        const n = curr + w;
        if (!rawPaper[n] && !outerBg[n]) {
          outerBg[n] = 1;
          queue[qTail++] = n;
        }
      }
    }

    const solidSheet = new Uint8Array(total);
    for (let i = 0; i < total; i++) {
      if (!outerBg[i]) solidSheet[i] = 1;
    }

    const visMask = new Uint8Array(total);
    let bestArea = 0;
    let bestBoundaryPts: Point2D[] = [];
    for (let y = 2; y < h - 2; y += 2) {
      for (let x = 2; x < w - 2; x += 2) {
        const sIdx = y * w + x;
        if (!solidSheet[sIdx] || visMask[sIdx]) continue;
        let ch = 0;
        let ct = 0;
        queue[ct++] = sIdx;
        visMask[sIdx] = 1;
        const bPts: Point2D[] = [];
        while (ch < ct) {
          const curr = queue[ch++];
          const cx = curr % w;
          const cy = (curr - cx) / w;
          if (cx <= 0 || cx >= w - 1 || cy <= 0 || cy >= h - 1) {
            bPts.push({ x: cx, y: cy });
            continue;
          }
          const n4 = [curr - 1, curr + 1, curr - w, curr + w];
          let isB = false;
          for (const ni of n4) {
            if (!solidSheet[ni]) isB = true;
            else if (!visMask[ni]) {
              visMask[ni] = 1;
              queue[ct++] = ni;
            }
          }
          if (isB) bPts.push({ x: cx, y: cy });
        }
        if (ct > bestArea && ct > total * 0.18) {
          bestArea = ct;
          bestBoundaryPts = bPts;
        }
      }
    }

    if (bestBoundaryPts.length >= 16) {
      const hull = convexHull(bestBoundaryPts);
      const quad = hullToBestQuad(hull);
      if (quad && isQuadGeometryValid(quad, w, h)) {
        candidates.push(quad);
      }
    }
  }

  // Candidate 3: Single largest closed outer Canny edge component
  const visited = new Uint8Array(total);
  let bestSpanArea = 0;
  let bestCompPts: Point2D[] = [];

  for (let y = 2; y < h - 2; y++) {
    for (let x = 2; x < w - 2; x++) {
      const startIdx = y * w + x;
      if (!closedEdges[startIdx] || visited[startIdx]) continue;
      let qHead = 0;
      let qTail = 0;
      queue[qTail++] = startIdx;
      visited[startIdx] = 1;
      let minX = x;
      let maxX = x;
      let minY = y;
      let maxY = y;
      const pts: Point2D[] = [];

      while (qHead < qTail) {
        const curr = queue[qHead++];
        const cx = curr % w;
        const cy = (curr - cx) / w;
        if (cx < minX) minX = cx;
        if (cx > maxX) maxX = cx;
        if (cy < minY) minY = cy;
        if (cy > maxY) maxY = cy;
        if ((pts.length & 1) === 0 || qTail < 450) {
          pts.push({ x: cx, y: cy });
        }
        for (let dy = -1; dy <= 1; dy++) {
          const ny = cy + dy;
          if (ny < 1 || ny >= h - 1) continue;
          for (let dx = -1; dx <= 1; dx++) {
            const nx = cx + dx;
            if (nx < 1 || nx >= w - 1) continue;
            const nIdx = ny * w + nx;
            if (closedEdges[nIdx] && !visited[nIdx]) {
              visited[nIdx] = 1;
              queue[qTail++] = nIdx;
            }
          }
        }
      }

      const spanW = maxX - minX;
      const spanH = maxY - minY;
      const spanArea = spanW * spanH;
      if (spanW > w * 0.36 && spanH > h * 0.36 && spanArea > bestSpanArea) {
        bestSpanArea = spanArea;
        bestCompPts = pts;
      }
    }
  }

  if (bestCompPts.length >= 16) {
    const hull = convexHull(bestCompPts);
    const quad = hullToBestQuad(hull);
    if (quad && isQuadGeometryValid(quad, w, h)) {
      candidates.push(quad);
    }
  }

  let bestQuad: [Point2D, Point2D, Point2D, Point2D] | null = null;
  let bestScore = -1;
  for (const cand of candidates) {
    const score = scoreOuterSheetQuad(cand, mag, blurred, borderMeanLum, w, h);
    if (score > bestScore) {
      bestScore = score;
      bestQuad = cand;
    }
  }

  if (bestQuad && bestScore >= 32) {
    const normalized: [Point2D, Point2D, Point2D, Point2D] = [
      { x: clamp(bestQuad[0].x / w, 0.005, 0.995), y: clamp(bestQuad[0].y / h, 0.005, 0.995) },
      { x: clamp(bestQuad[1].x / w, 0.005, 0.995), y: clamp(bestQuad[1].y / h, 0.005, 0.995) },
      { x: clamp(bestQuad[2].x / w, 0.005, 0.995), y: clamp(bestQuad[2].y / h, 0.005, 0.995) },
      { x: clamp(bestQuad[3].x / w, 0.005, 0.995), y: clamp(bestQuad[3].y / h, 0.005, 0.995) },
    ];
    const withMargin = expandQuadWithSafeMargin(normalized, 0.014);
    return {
      corners: withMargin,
      confidence: clamp((bestScore - 24) / 55, 0.42, 0.99),
      detected: true,
    };
  }

  return {
    corners: FALLBACK_CORNERS.map((p) => ({ ...p })) as [Point2D, Point2D, Point2D, Point2D],
    confidence: 0.15,
    detected: false,
  };
}

export function solveHomography(
  srcPts: [Point2D, Point2D, Point2D, Point2D],
  dstW: number,
  dstH: number
): number[] {
  const dstPts: Point2D[] = [
    { x: 0, y: 0 },
    { x: dstW, y: 0 },
    { x: dstW, y: dstH },
    { x: 0, y: dstH },
  ];

  const A: number[][] = [];
  const b: number[] = [];

  for (let i = 0; i < 4; i++) {
    const sx = srcPts[i].x;
    const sy = srcPts[i].y;
    const dx = dstPts[i].x;
    const dy = dstPts[i].y;
    A.push([dx, dy, 1, 0, 0, 0, -dx * sx, -dy * sx]);
    b.push(sx);
    A.push([0, 0, 0, dx, dy, 1, -dx * sy, -dy * sy]);
    b.push(sy);
  }

  const n = 8;
  for (let col = 0; col < n; col++) {
    let maxRow = col;
    for (let row = col + 1; row < n; row++) {
      if (Math.abs(A[row][col]) > Math.abs(A[maxRow][col])) maxRow = row;
    }
    [A[col], A[maxRow]] = [A[maxRow], A[col]];
    [b[col], b[maxRow]] = [b[maxRow], b[col]];

    const pivot = A[col][col] || 1e-10;
    for (let row = col + 1; row < n; row++) {
      const factor = A[row][col] / pivot;
      for (let k = col; k < n; k++) A[row][k] -= factor * A[col][k];
      b[row] -= factor * b[col];
    }
  }

  const h = new Array<number>(9).fill(1);
  for (let i = n - 1; i >= 0; i--) {
    let sum = b[i];
    for (let j = i + 1; j < n; j++) sum -= A[i][j] * h[j];
    h[i] = sum / (A[i][i] || 1e-10);
  }
  return h;
}

export function warpPerspectiveRgba(
  sPix: Uint8ClampedArray,
  srcW: number,
  srcH: number,
  absCorners: [Point2D, Point2D, Point2D, Point2D],
  dstW: number,
  dstH: number
): Uint8ClampedArray {
  const h = solveHomography(absCorners, dstW, dstH);
  const dPix = new Uint8ClampedArray(dstW * dstH * 4);
  const maxX = srcW - 1;
  const maxY = srcH - 1;

  for (let y = 0; y < dstH; y++) {
    const hy1 = h[1] * y + h[2];
    const hy4 = h[4] * y + h[5];
    const hy7 = h[7] * y + 1;
    const rowBase = y * dstW;

    for (let x = 0; x < dstW; x++) {
      const denom = h[6] * x + hy7;
      const sx = (h[0] * x + hy1) / denom;
      const sy = (h[3] * x + hy4) / denom;

      const x0 = Math.floor(sx);
      const y0 = Math.floor(sy);
      const cx0 = x0 < 0 ? 0 : x0 > maxX ? maxX : x0;
      const cy0 = y0 < 0 ? 0 : y0 > maxY ? maxY : y0;
      const cx1 = x0 + 1 < 0 ? 0 : x0 + 1 > maxX ? maxX : x0 + 1;
      const cy1 = y0 + 1 < 0 ? 0 : y0 + 1 > maxY ? maxY : y0 + 1;

      const fx = sx - x0;
      const fy = sy - y0;
      const wfx = fx < 0 ? 0 : fx > 1 ? 1 : fx;
      const wfy = fy < 0 ? 0 : fy > 1 ? 1 : fy;
      const ifx = 1 - wfx;
      const ify = 1 - wfy;

      const w00 = ifx * ify;
      const w10 = wfx * ify;
      const w01 = ifx * wfy;
      const w11 = wfx * wfy;

      const i00 = (cy0 * srcW + cx0) * 4;
      const i10 = (cy0 * srcW + cx1) * 4;
      const i01 = (cy1 * srcW + cx0) * 4;
      const i11 = (cy1 * srcW + cx1) * 4;
      const outIdx = (rowBase + x) * 4;

      dPix[outIdx] =
        sPix[i00] * w00 + sPix[i10] * w10 + sPix[i01] * w01 + sPix[i11] * w11 + 0.5;
      dPix[outIdx + 1] =
        sPix[i00 + 1] * w00 + sPix[i10 + 1] * w10 + sPix[i01 + 1] * w01 + sPix[i11 + 1] * w11 + 0.5;
      dPix[outIdx + 2] =
        sPix[i00 + 2] * w00 + sPix[i10 + 2] * w10 + sPix[i01 + 2] * w01 + sPix[i11 + 2] * w11 + 0.5;
      dPix[outIdx + 3] = 255;
    }
  }
  return dPix;
}

/**
 * Estimates smooth background paper illumination per RGB channel by morphological dilation
 * (max-filtering across tiles so dark ink & table lines vanish) followed by separable smoothing.
 */
function estimateBackgroundIllumination(
  pix: Uint8ClampedArray,
  w: number,
  h: number
): { bgR: Float32Array; bgG: Float32Array; bgB: Float32Array; gw: number; gh: number } {
  const gw = Math.max(28, Math.min(112, Math.round(w / 18)));
  const gh = Math.max(28, Math.min(144, Math.round(h / 18)));
  const bgR = new Float32Array(gw * gh);
  const bgG = new Float32Array(gw * gh);
  const bgB = new Float32Array(gw * gh);

  const cellW = w / gw;
  const cellH = h / gh;

  for (let gy = 0; gy < gh; gy++) {
    const yStart = Math.floor(gy * cellH);
    const yEnd = Math.min(h, Math.ceil((gy + 1) * cellH));
    for (let gx = 0; gx < gw; gx++) {
      const xStart = Math.floor(gx * cellW);
      const xEnd = Math.min(w, Math.ceil((gx + 1) * cellW));
      let bestR = 0;
      let bestG = 0;
      let bestB = 0;
      let maxLum = -1;
      const stepY = Math.max(1, Math.floor((yEnd - yStart) / 4));
      const stepX = Math.max(1, Math.floor((xEnd - xStart) / 4));
      for (let y = yStart; y < yEnd; y += stepY) {
        const row = y * w;
        for (let x = xStart; x < xEnd; x += stepX) {
          const i = (row + x) * 4;
          const lum = 0.299 * pix[i] + 0.587 * pix[i + 1] + 0.114 * pix[i + 2];
          if (lum > maxLum) {
            maxLum = lum;
            bestR = pix[i];
            bestG = pix[i + 1];
            bestB = pix[i + 2];
          }
        }
      }
      const gi = gy * gw + gx;
      bgR[gi] = bestR;
      bgG[gi] = bestG;
      bgB[gi] = bestB;
    }
  }

  const smoothGrid = (arr: Float32Array) => {
    const tmp = new Float32Array(arr.length);
    for (let pass = 0; pass < 2; pass++) {
      for (let y = 0; y < gh; y++) {
        const r = y * gw;
        for (let x = 0; x < gw; x++) {
          let sum = 0;
          for (let dx = -2; dx <= 2; dx++) {
            sum += arr[r + clamp(x + dx, 0, gw - 1)];
          }
          tmp[r + x] = sum * 0.2;
        }
      }
      for (let y = 0; y < gh; y++) {
        for (let x = 0; x < gw; x++) {
          let sum = 0;
          for (let dy = -2; dy <= 2; dy++) {
            sum += tmp[clamp(y + dy, 0, gh - 1) * gw + x];
          }
          arr[y * gw + x] = sum * 0.2;
        }
      }
    }
  };

  smoothGrid(bgR);
  smoothGrid(bgG);
  smoothGrid(bgB);

  return { bgR, bgG, bgB, gw, gh };
}

function sampleIllumBilinear(
  grid: Float32Array,
  gw: number,
  gh: number,
  u: number,
  v: number
): number {
  const gx = clamp(u * (gw - 1), 0, gw - 1);
  const gy = clamp(v * (gh - 1), 0, gh - 1);
  const x0 = Math.floor(gx);
  const y0 = Math.floor(gy);
  const x1 = Math.min(gw - 1, x0 + 1);
  const y1 = Math.min(gh - 1, y0 + 1);
  const fx = gx - x0;
  const fy = gy - y0;
  const top = grid[y0 * gw + x0] * (1 - fx) + grid[y0 * gw + x1] * fx;
  const bot = grid[y1 * gw + x0] * (1 - fx) + grid[y1 * gw + x1] * fx;
  return top * (1 - fy) + bot * fy;
}

/**
 * Text-Safe Document Enhancement Pipeline:
 * - Removes uneven shadows smoothly without breaking thin strokes, table lines, or small numbers.
 * - Preserves ink darkness & stamps, then applies controlled Unsharp Mask text clarity.
 */
export function enhanceDocumentRgba(
  src: Uint8ClampedArray,
  w: number,
  h: number,
  filter: ScanFilter,
  adjustments: ScanAdjustments = DEFAULT_SCAN_ADJUSTMENTS
): Uint8ClampedArray {
  const out = new Uint8ClampedArray(src.length);
  const total = w * h;

  const { brightness, contrast, sharpness } = adjustments;
  const hasManualAdjust = brightness !== 0 || contrast !== 0 || sharpness > 0;

  if (filter === 'original' && !hasManualAdjust) {
    out.set(src);
    return out;
  }

  const needsIllum =
    filter === 'auto_lighten' || filter === 'magic' || filter === 'bw' || filter === 'grayscale';
  const illum = needsIllum ? estimateBackgroundIllumination(src, w, h) : null;

  if (filter === 'bw' && illum) {
    // Text-safe soft multi-tone dark-ink mode (avoids harsh binary breaks on small text & table strokes!)
    const normLum = new Float32Array(total);
    for (let y = 0; y < h; y++) {
      const v = (y + 0.5) / h;
      const row = y * w;
      for (let x = 0; x < w; x++) {
        const u = (x + 0.5) / w;
        const i = (row + x) * 4;
        const lum = 0.299 * src[i] + 0.587 * src[i + 1] + 0.114 * src[i + 2];
        const bgLum =
          0.299 * sampleIllumBilinear(illum.bgR, illum.gw, illum.gh, u, v) +
          0.587 * sampleIllumBilinear(illum.bgG, illum.gw, illum.gh, u, v) +
          0.114 * sampleIllumBilinear(illum.bgB, illum.gw, illum.gh, u, v);
        normLum[row + x] = clamp((lum / Math.max(36, bgLum)) * 246, 0, 255);
      }
    }

    const stride = w + 1;
    const sumInt = new Float64Array((w + 1) * (h + 1));
    const sqInt = new Float64Array((w + 1) * (h + 1));
    for (let y = 1; y <= h; y++) {
      let rowSum = 0;
      let rowSq = 0;
      const srcRow = (y - 1) * w;
      const intRow = y * stride;
      const prevRow = (y - 1) * stride;
      for (let x = 1; x <= w; x++) {
        const val = normLum[srcRow + x - 1];
        rowSum += val;
        rowSq += val * val;
        sumInt[intRow + x] = sumInt[prevRow + x] + rowSum;
        sqInt[intRow + x] = sqInt[prevRow + x] + rowSq;
      }
    }

    const radius = clamp(Math.round(Math.min(w, h) * 0.022), 14, 34);
    const k = clamp(0.18 - brightness / 280 + contrast / 340, 0.06, 0.36);

    for (let y = 0; y < h; y++) {
      const y1 = Math.max(0, y - radius);
      const y2 = Math.min(h - 1, y + radius);
      const r1 = y1 * stride;
      const r2 = (y2 + 1) * stride;
      const row = y * w;
      for (let x = 0; x < w; x++) {
        const x1 = Math.max(0, x - radius);
        const x2 = Math.min(w - 1, x + radius);
        const count = (x2 - x1 + 1) * (y2 - y1 + 1);
        const s =
          sumInt[r2 + x2 + 1] - sumInt[r1 + x2 + 1] - sumInt[r2 + x1] + sumInt[r1 + x1];
        const sq = sqInt[r2 + x2 + 1] - sqInt[r1 + x2 + 1] - sqInt[r2 + x1] + sqInt[r1 + x1];
        const mean = s / count;
        const std = Math.sqrt(Math.max(0, sq / count - mean * mean));
        const sauvolaT = mean * (1 + k * (std / 128 - 1));
        const val = normLum[row + x];

        // Wide anti-aliased multi-tone transition [sauvolaT - 26 .. sauvolaT + 14] preserves thin strokes & numerals!
        let outVal = val;
        if (val >= 224 && std < 14) {
          outVal = 255;
        } else if (val <= sauvolaT - 26) {
          outVal = 14;
        } else if (val >= sauvolaT + 14) {
          outVal = val > 212 ? 255 : Math.round(clamp(val + (255 - val) * 0.72, 180, 255));
        } else {
          const t = (val - (sauvolaT - 26)) / 40;
          const smoothT = t * t * (3 - 2 * t);
          outVal = Math.round(14 + smoothT * 241);
        }

        const i = (row + x) * 4;
        out[i] = out[i + 1] = out[i + 2] = outVal;
        out[i + 3] = 255;
      }
    }
  } else {
    for (let y = 0; y < h; y++) {
      const v = (y + 0.5) / h;
      const row = y * w;
      for (let x = 0; x < w; x++) {
        const u = (x + 0.5) / w;
        const i = (row + x) * 4;
        let r = src[i];
        let g = src[i + 1];
        let b = src[i + 2];

        if (filter === 'auto_lighten' && illum) {
          // "مستند نظيف": shadow & tint removal preserving thin ink & colored stamps naturally
          const bgR = Math.max(40, sampleIllumBilinear(illum.bgR, illum.gw, illum.gh, u, v));
          const bgG = Math.max(40, sampleIllumBilinear(illum.bgG, illum.gw, illum.gh, u, v));
          const bgB = Math.max(40, sampleIllumBilinear(illum.bgB, illum.gw, illum.gh, u, v));
          r = clamp((r / bgR) * 248, 0, 255);
          g = clamp((g / bgG) * 248, 0, 255);
          b = clamp((b / bgB) * 248, 0, 255);

          const lum = 0.299 * r + 0.587 * g + 0.114 * b;
          const maxC = Math.max(r, g, b);
          const minC = Math.min(r, g, b);
          const sat = maxC > 0 ? (maxC - minC) / maxC : 0;

          if (lum > 206 && sat < 0.18) {
            const lift = clamp((lum - 206) / 44, 0, 1);
            r = r + (255 - r) * lift * 0.84;
            g = g + (255 - g) * lift * 0.84;
            b = b + (255 - b) * lift * 0.84;
          } else if (lum < 175) {
            // Subtle ink & hairline table contrast boost
            const c = 1.12;
            r = clamp((r - 135) * c + 128, 0, 255);
            g = clamp((g - 135) * c + 128, 0, 255);
            b = clamp((b - 135) * c + 128, 0, 255);
          }
        } else if (filter === 'magic' && illum) {
          // "تباين واضح": crisp white paper + rich dark text + vivid stamps without breaking strokes
          const bgR = Math.max(40, sampleIllumBilinear(illum.bgR, illum.gw, illum.gh, u, v));
          const bgG = Math.max(40, sampleIllumBilinear(illum.bgG, illum.gw, illum.gh, u, v));
          const bgB = Math.max(40, sampleIllumBilinear(illum.bgB, illum.gw, illum.gh, u, v));
          r = clamp((r / bgR) * 252, 0, 255);
          g = clamp((g / bgG) * 252, 0, 255);
          b = clamp((b / bgB) * 252, 0, 255);

          const lum = 0.299 * r + 0.587 * g + 0.114 * b;
          const maxC = Math.max(r, g, b);
          const minC = Math.min(r, g, b);
          const sat = maxC > 0 ? (maxC - minC) / maxC : 0;

          if (lum > 196 && sat < 0.2) {
            const wBoost = clamp((lum - 196) / 36, 0.35, 1);
            r = r + (255 - r) * wBoost;
            g = g + (255 - g) * wBoost;
            b = b + (255 - b) * wBoost;
          } else {
            const contrastGain = 1.28;
            r = clamp((r - 136) * contrastGain + 124, 0, 255);
            g = clamp((g - 136) * contrastGain + 124, 0, 255);
            b = clamp((b - 136) * contrastGain + 124, 0, 255);
            if (sat > 0.14) {
              const avg = (r + g + b) / 3;
              r = clamp(avg + (r - avg) * 1.24, 0, 255);
              g = clamp(avg + (g - avg) * 1.24, 0, 255);
              b = clamp(avg + (b - avg) * 1.24, 0, 255);
            }
          }
        } else if (filter === 'grayscale' && illum) {
          const lum = 0.299 * r + 0.587 * g + 0.114 * b;
          const bgLum = Math.max(
            40,
            0.299 * sampleIllumBilinear(illum.bgR, illum.gw, illum.gh, u, v) +
              0.587 * sampleIllumBilinear(illum.bgG, illum.gw, illum.gh, u, v) +
              0.114 * sampleIllumBilinear(illum.bgB, illum.gw, illum.gh, u, v)
          );
          let gVal = clamp((lum / bgLum) * 246, 0, 255);
          gVal = clamp((gVal - 138) * 1.24 + 136, 0, 255);
          if (gVal > 218) gVal = clamp(gVal + (255 - gVal) * 0.78, 0, 255);
          r = g = b = gVal;
        }

        // Manual Brightness (-50..50) & Contrast (-50..50)
        if (brightness !== 0) {
          const shift = brightness * 1.65;
          r = clamp(r + shift, 0, 255);
          g = clamp(g + shift, 0, 255);
          b = clamp(b + shift, 0, 255);
        }
        if (contrast !== 0) {
          const cf = (100 + contrast * 1.35) / 100;
          r = clamp((r - 128) * cf + 128, 0, 255);
          g = clamp((g - 128) * cf + 128, 0, 255);
          b = clamp((b - 128) * cf + 128, 0, 255);
        }

        out[i] = r;
        out[i + 1] = g;
        out[i + 2] = b;
        out[i + 3] = 255;
      }
    }
  }

  // Controlled 3x3 Unsharp Mask (sharpness 0..100) with halo cap so fine Arabic glyphs & numbers remain crisp
  const effectiveSharpness = filter === 'bw' ? Math.min(sharpness, 25) : sharpness;
  if (effectiveSharpness > 0) {
    const amount = effectiveSharpness / 62;
    const copy = new Uint8ClampedArray(out);
    for (let y = 1; y < h - 1; y++) {
      const ym = (y - 1) * w;
      const y0 = y * w;
      const yp = (y + 1) * w;
      for (let x = 1; x < w - 1; x++) {
        const idx = (y0 + x) * 4;
        for (let c = 0; c < 3; c++) {
          const blur =
            (copy[(ym + x - 1) * 4 + c] +
              2 * copy[(ym + x) * 4 + c] +
              copy[(ym + x + 1) * 4 + c] +
              2 * copy[(y0 + x - 1) * 4 + c] +
              4 * copy[idx + c] +
              2 * copy[(y0 + x + 1) * 4 + c] +
              copy[(yp + x - 1) * 4 + c] +
              2 * copy[(yp + x) * 4 + c] +
              copy[(yp + x + 1) * 4 + c]) *
            0.0625;
          const detail = clamp(amount * (copy[idx + c] - blur), -46, 46);
          out[idx + c] = clamp(copy[idx + c] + detail, 0, 255);
        }
      }
    }
  }

  return out;
}
