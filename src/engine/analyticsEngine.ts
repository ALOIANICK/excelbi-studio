import { RegressionType } from '../types/dashboard';

export interface DataPoint {
  x: number;
  y: number;
  label?: string;
}

export interface RegressionResult {
  type: Exclude<RegressionType, 'none' | 'auto'>;
  label: string;
  equation: string;
  r2: number;
  adjustedR2: number;
  pearsonR?: number;
  stdError: number;
  coefficients: number[];
  predict: (x: number) => number;
  predictedPoints: { x: number; y: number; lower: number; upper: number }[];
  forecastPoints: { x: number; y: number; lower: number; upper: number }[];
}

export interface DescriptiveStats {
  count: number;
  mean: number;
  median: number;
  stdDev: number;
  min: number;
  max: number;
  q1: number;
  q3: number;
  iqr: number;
}

export function computeDescriptiveStats(values: number[]): DescriptiveStats {
  const clean = values.filter((v) => Number.isFinite(v));
  if (clean.length === 0) {
    return { count: 0, mean: 0, median: 0, stdDev: 0, min: 0, max: 0, q1: 0, q3: 0, iqr: 0 };
  }
  const sorted = [...clean].sort((a, b) => a - b);
  const n = sorted.length;
  const mean = sorted.reduce((s, v) => s + v, 0) / n;
  const variance = n > 1 ? sorted.reduce((s, v) => s + (v - mean) ** 2, 0) / (n - 1) : 0;
  const quantile = (q: number) => {
    const pos = (n - 1) * q;
    const base = Math.floor(pos);
    const rest = pos - base;
    if (sorted[base + 1] !== undefined) {
      return sorted[base] + rest * (sorted[base + 1] - sorted[base]);
    }
    return sorted[base];
  };
  const q1 = quantile(0.25);
  const median = quantile(0.5);
  const q3 = quantile(0.75);

  return {
    count: n,
    mean,
    median,
    stdDev: Math.sqrt(variance),
    min: sorted[0],
    max: sorted[n - 1],
    q1,
    q3,
    iqr: q3 - q1,
  };
}

function solveLinearSystem(A: number[][], b: number[]): number[] | null {
  const n = A.length;
  const M = A.map((row, i) => [...row, b[i]]);

  for (let col = 0; col < n; col++) {
    let pivotRow = col;
    for (let row = col + 1; row < n; row++) {
      if (Math.abs(M[row][col]) > Math.abs(M[pivotRow][col])) {
        pivotRow = row;
      }
    }
    if (Math.abs(M[pivotRow][col]) < 1e-12) return null;
    [M[col], M[pivotRow]] = [M[pivotRow], M[col]];

    const pivot = M[col][col];
    for (let j = col; j <= n; j++) M[col][j] /= pivot;

    for (let row = 0; row < n; row++) {
      if (row === col) continue;
      const factor = M[row][col];
      for (let j = col; j <= n; j++) {
        M[row][j] -= factor * M[col][j];
      }
    }
  }
  return M.map((row) => row[n]);
}

function fmtCoef(n: number): string {
  if (!Number.isFinite(n)) return '0';
  const abs = Math.abs(n);
  if (abs >= 1000) return n.toLocaleString('pt-BR', { maximumFractionDigits: 1 });
  if (abs >= 1) return n.toLocaleString('pt-BR', { maximumFractionDigits: 2 });
  if (abs >= 0.001) return n.toLocaleString('pt-BR', { maximumFractionDigits: 4 });
  return n.toExponential(2);
}

function computeR2(actual: number[], predicted: number[], paramsCount: number) {
  const n = actual.length;
  if (n === 0) return { r2: 0, adjustedR2: 0, stdError: 0 };
  const meanY = actual.reduce((s, v) => s + v, 0) / n;
  let ssRes = 0;
  let ssTot = 0;
  for (let i = 0; i < n; i++) {
    const err = actual[i] - predicted[i];
    ssRes += err * err;
    ssTot += (actual[i] - meanY) ** 2;
  }
  const r2 = ssTot === 0 ? 1 : Math.max(0, 1 - ssRes / ssTot);
  const dof = Math.max(1, n - paramsCount);
  const adjustedR2 = n > paramsCount ? Math.max(0, 1 - ((1 - r2) * (n - 1)) / (n - paramsCount)) : r2;
  const stdError = Math.sqrt(ssRes / dof);
  return { r2, adjustedR2, stdError };
}

function buildPredictionCurves(
  xs: number[],
  predict: (x: number) => number,
  stdError: number,
  forecastPeriods: number,
): {
  predictedPoints: { x: number; y: number; lower: number; upper: number }[];
  forecastPoints: { x: number; y: number; lower: number; upper: number }[];
} {
  const sortedX = [...xs].sort((a, b) => a - b);
  const meanX = sortedX.reduce((s, v) => s + v, 0) / Math.max(1, sortedX.length);
  const sxx = sortedX.reduce((s, v) => s + (v - meanX) ** 2, 0) || 1;
  const n = Math.max(1, sortedX.length);

  // 95% confidence margin (~1.96 * SE * leverage)
  const margin = (x: number, isForecast = false) => {
    const lev = Math.sqrt((isForecast ? 1 : 0) + 1 / n + ((x - meanX) ** 2) / sxx);
    return 1.96 * stdError * lev;
  };

  const predictedPoints = xs.map((x) => {
    const y = predict(x);
    const m = margin(x, false);
    return { x, y, lower: y - m, upper: y + m };
  });

  const forecastPoints: { x: number; y: number; lower: number; upper: number }[] = [];
  if (forecastPeriods > 0 && sortedX.length >= 2) {
    const step =
      sortedX.length > 1
        ? (sortedX[sortedX.length - 1] - sortedX[0]) / (sortedX.length - 1) || 1
        : 1;
    const lastX = sortedX[sortedX.length - 1];
    for (let k = 1; k <= forecastPeriods; k++) {
      const fx = lastX + step * k;
      const fy = predict(fx);
      const m = margin(fx, true);
      forecastPoints.push({ x: fx, y: fy, lower: fy - m, upper: fy + m });
    }
  }

  return { predictedPoints, forecastPoints };
}

function fitLinear(points: DataPoint[], forecastPeriods: number): RegressionResult | null {
  const n = points.length;
  if (n < 2) return null;
  let sumX = 0,
    sumY = 0,
    sumXY = 0,
    sumXX = 0,
    sumYY = 0;
  for (const p of points) {
    sumX += p.x;
    sumY += p.y;
    sumXY += p.x * p.y;
    sumXX += p.x * p.x;
    sumYY += p.y * p.y;
  }
  const denom = n * sumXX - sumX * sumX;
  if (Math.abs(denom) < 1e-12) return null;

  const slope = (n * sumXY - sumX * sumY) / denom;
  const intercept = (sumY - slope * sumX) / n;
  const predict = (x: number) => slope * x + intercept;
  const actual = points.map((p) => p.y);
  const pred = points.map((p) => predict(p.x));
  const { r2, adjustedR2, stdError } = computeR2(actual, pred, 2);

  const pearsonDenom = Math.sqrt((n * sumXX - sumX ** 2) * (n * sumYY - sumY ** 2));
  const pearsonR = pearsonDenom > 0 ? (n * sumXY - sumX * sumY) / pearsonDenom : 0;

  const sign = intercept >= 0 ? '+' : '-';
  const equation = `y = ${fmtCoef(slope)}x ${sign} ${fmtCoef(Math.abs(intercept))}`;
  const { predictedPoints, forecastPoints } = buildPredictionCurves(
    points.map((p) => p.x),
    predict,
    stdError,
    forecastPeriods,
  );

  return {
    type: 'linear',
    label: 'Regressão Linear (OLS)',
    equation,
    r2,
    adjustedR2,
    pearsonR,
    stdError,
    coefficients: [intercept, slope],
    predict,
    predictedPoints,
    forecastPoints,
  };
}

function fitPolynomial(
  points: DataPoint[],
  degree: 2 | 3,
  forecastPeriods: number,
): RegressionResult | null {
  const n = points.length;
  if (n <= degree) return null;
  const size = degree + 1;

  // Normalize x for numerical stability
  const xs = points.map((p) => p.x);
  const meanX = xs.reduce((s, v) => s + v, 0) / n;
  const scaleX = Math.max(
    1e-9,
    Math.sqrt(xs.reduce((s, v) => s + (v - meanX) ** 2, 0) / n),
  );
  const norm = points.map((p) => ({ x: (p.x - meanX) / scaleX, y: p.y }));

  const A: number[][] = Array.from({ length: size }, () => Array(size).fill(0));
  const b: number[] = Array(size).fill(0);

  for (let i = 0; i < size; i++) {
    for (let j = 0; j < size; j++) {
      let sum = 0;
      for (const p of norm) sum += p.x ** (i + j);
      A[i][j] = sum;
    }
    let sumY = 0;
    for (const p of norm) sumY += p.y * p.x ** i;
    b[i] = sumY;
  }

  const coeffsNorm = solveLinearSystem(A, b);
  if (!coeffsNorm) return null;

  const predict = (x: number) => {
    const u = (x - meanX) / scaleX;
    let res = 0;
    for (let i = 0; i < coeffsNorm.length; i++) res += coeffsNorm[i] * u ** i;
    return res;
  };

  // Convert normalized coefficients back to original x for readable equation
  // For degree 2 & 3 expand polynomial via Taylor at x=0
  const origCoeffs = Array(size).fill(0);
  const binom = (nVal: number, kVal: number): number => {
    if (kVal === 0 || kVal === nVal) return 1;
    let r = 1;
    for (let i = 1; i <= kVal; i++) r = (r * (nVal - i + 1)) / i;
    return r;
  };
  for (let i = 0; i < size; i++) {
    const ci = coeffsNorm[i] / scaleX ** i;
    for (let k = 0; k <= i; k++) {
      origCoeffs[k] += ci * binom(i, k) * (-meanX) ** (i - k);
    }
  }

  const actual = points.map((p) => p.y);
  const pred = points.map((p) => predict(p.x));
  const { r2, adjustedR2, stdError } = computeR2(actual, pred, size);

  const terms: string[] = [];
  for (let deg: number = degree; deg >= 0; deg--) {
    const c = origCoeffs[deg];
    if (Math.abs(c) < 1e-12 && deg > 0) continue;
    const prefix = terms.length === 0 ? (c < 0 ? '-' : '') : c < 0 ? ' - ' : ' + ';
    const valStr = fmtCoef(Math.abs(c));
    if (deg === 0) terms.push(`${prefix}${valStr}`);
    else if (deg === 1) terms.push(`${prefix}${valStr}x`);
    else terms.push(`${prefix}${valStr}x^${deg}`);
  }
  const equation = `y = ${terms.join('') || '0'}`;

  const { predictedPoints, forecastPoints } = buildPredictionCurves(
    xs,
    predict,
    stdError,
    forecastPeriods,
  );

  return {
    type: degree === 2 ? 'polynomial2' : 'polynomial3',
    label: degree === 2 ? 'Polinomial (Grau 2)' : 'Polinomial (Grau 3)',
    equation,
    r2,
    adjustedR2,
    stdError,
    coefficients: origCoeffs,
    predict,
    predictedPoints,
    forecastPoints,
  };
}

function fitExponential(points: DataPoint[], forecastPeriods: number): RegressionResult | null {
  const valid = points.filter((p) => p.y > 0);
  if (valid.length < 2) return null;
  const transformed = valid.map((p) => ({ x: p.x, y: Math.log(p.y) }));
  const lin = fitLinear(transformed, 0);
  if (!lin) return null;

  const a = Math.exp(lin.coefficients[0]);
  const b = lin.coefficients[1];
  const predict = (x: number) => a * Math.exp(b * x);
  const actual = points.map((p) => p.y);
  const pred = points.map((p) => predict(p.x));
  const { r2, adjustedR2, stdError } = computeR2(actual, pred, 2);

  const equation = `y = ${fmtCoef(a)} · e^(${fmtCoef(b)}x)`;
  const { predictedPoints, forecastPoints } = buildPredictionCurves(
    points.map((p) => p.x),
    predict,
    stdError,
    forecastPeriods,
  );

  return {
    type: 'exponential',
    label: 'Regressão Exponencial',
    equation,
    r2,
    adjustedR2,
    stdError,
    coefficients: [a, b],
    predict,
    predictedPoints,
    forecastPoints,
  };
}

function fitLogarithmic(points: DataPoint[], forecastPeriods: number): RegressionResult | null {
  // Shift x if 0-indexed so ln(x) is valid
  const minX = Math.min(...points.map((p) => p.x));
  const shift = minX <= 0 ? Math.abs(minX) + 1 : 0;
  const transformed = points.map((p) => ({ x: Math.log(p.x + shift), y: p.y }));
  const lin = fitLinear(transformed, 0);
  if (!lin) return null;

  const b = lin.coefficients[0];
  const a = lin.coefficients[1];
  const predict = (x: number) => a * Math.log(Math.max(1e-6, x + shift)) + b;
  const actual = points.map((p) => p.y);
  const pred = points.map((p) => predict(p.x));
  const { r2, adjustedR2, stdError } = computeR2(actual, pred, 2);

  const sign = b >= 0 ? '+' : '-';
  const xLabel = shift > 0 ? `(x+${shift})` : 'x';
  const equation = `y = ${fmtCoef(a)}·ln${xLabel} ${sign} ${fmtCoef(Math.abs(b))}`;
  const { predictedPoints, forecastPoints } = buildPredictionCurves(
    points.map((p) => p.x),
    predict,
    stdError,
    forecastPeriods,
  );

  return {
    type: 'logarithmic',
    label: 'Regressão Logarítmica',
    equation,
    r2,
    adjustedR2,
    stdError,
    coefficients: [b, a],
    predict,
    predictedPoints,
    forecastPoints,
  };
}

function fitPower(points: DataPoint[], forecastPeriods: number): RegressionResult | null {
  const minX = Math.min(...points.map((p) => p.x));
  const shift = minX <= 0 ? Math.abs(minX) + 1 : 0;
  const valid = points.filter((p) => p.y > 0 && p.x + shift > 0);
  if (valid.length < 2) return null;

  const transformed = valid.map((p) => ({ x: Math.log(p.x + shift), y: Math.log(p.y) }));
  const lin = fitLinear(transformed, 0);
  if (!lin) return null;

  const a = Math.exp(lin.coefficients[0]);
  const b = lin.coefficients[1];
  const predict = (x: number) => a * Math.max(1e-6, x + shift) ** b;
  const actual = points.map((p) => p.y);
  const pred = points.map((p) => predict(p.x));
  const { r2, adjustedR2, stdError } = computeR2(actual, pred, 2);

  const equation = `y = ${fmtCoef(a)} · x^(${fmtCoef(b)})`;
  const { predictedPoints, forecastPoints } = buildPredictionCurves(
    points.map((p) => p.x),
    predict,
    stdError,
    forecastPeriods,
  );

  return {
    type: 'power',
    label: 'Regressão de Potência',
    equation,
    r2,
    adjustedR2,
    stdError,
    coefficients: [a, b],
    predict,
    predictedPoints,
    forecastPoints,
  };
}

export function computeRegression(
  points: DataPoint[],
  type: RegressionType,
  forecastPeriods = 0,
): RegressionResult | null {
  if (type === 'none' || points.length < 2) return null;
  if (type === 'linear') return fitLinear(points, forecastPeriods);
  if (type === 'polynomial2') return fitPolynomial(points, 2, forecastPeriods);
  if (type === 'polynomial3') return fitPolynomial(points, 3, forecastPeriods);
  if (type === 'exponential') return fitExponential(points, forecastPeriods);
  if (type === 'logarithmic') return fitLogarithmic(points, forecastPeriods);
  if (type === 'power') return fitPower(points, forecastPeriods);

  // Auto: testa todos os modelos válidos e escolhe o maior R² ajustado
  const candidates = [
    fitLinear(points, forecastPeriods),
    fitPolynomial(points, 2, forecastPeriods),
    fitPolynomial(points, 3, forecastPeriods),
    fitExponential(points, forecastPeriods),
    fitLogarithmic(points, forecastPeriods),
    fitPower(points, forecastPeriods),
  ].filter((c): c is RegressionResult => c !== null && Number.isFinite(c.adjustedR2));

  if (candidates.length === 0) return null;
  candidates.sort((a, b) => b.adjustedR2 - a.adjustedR2);
  const best = candidates[0];
  return {
    ...best,
    label: `Auto (${best.label})`,
  };
}

export function computeMovingAverage(values: number[], windowSize: number): (number | null)[] {
  if (windowSize < 2) return values.map(() => null);
  return values.map((_, idx) => {
    if (idx < windowSize - 1) return null;
    let sum = 0;
    for (let k = idx - windowSize + 1; k <= idx; k++) {
      sum += values[k];
    }
    return sum / windowSize;
  });
}

export function detectOutliers(values: number[]): boolean[] {
  const stats = computeDescriptiveStats(values);
  if (stats.count < 4) return values.map(() => false);
  const lowIqr = stats.q1 - 1.5 * stats.iqr;
  const highIqr = stats.q3 + 1.5 * stats.iqr;
  return values.map((v) => {
    if (!Number.isFinite(v)) return false;
    const z = stats.stdDev > 0 ? Math.abs((v - stats.mean) / stats.stdDev) : 0;
    return v < lowIqr || v > highIqr || z > 2.2;
  });
}

export function computeParetoCumulative(values: number[]): number[] {
  const total = values.reduce((s, v) => s + Math.max(0, v), 0);
  if (total === 0) return values.map(() => 0);
  let acc = 0;
  return values.map((v) => {
    acc += Math.max(0, v);
    return Number(((acc / total) * 100).toFixed(1));
  });
}
