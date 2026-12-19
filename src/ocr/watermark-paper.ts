const MIN_PAPER = 192
const MIN_PAPER_SHARE = 0.06
type CopyPixels = (source: Uint8Array) => Uint8Array

export function paperDiagonal(data: Uint8Array, width: number, height: number, copy: CopyPixels): Uint8Array {
  const step = Math.max(2, Math.round(Math.min(width, height) / 220), Math.ceil(Math.sqrt(width * height / 120_000)))
  const cols = Math.floor(width / step), rows = Math.floor(height / step), mid = Math.floor(step / 2)
  const count = new Uint32Array(256), red = new Uint32Array(256), blue = new Uint32Array(256)
  const all = new Uint32Array(256), extraRed = new Uint32Array(256), extraBlue = new Uint32Array(256)
  let plain = 0, cast = 0, extra = 0
  // 바탕 후보 두 가지의 최빈값을 한 번에 센다. 어두운 채널이 있어도 평균이 밝고 채널 차가 작아야 한다.
  for (let y = 0; y < rows; y++) {
    let p = ((y * step + mid) * width + mid) * 4
    for (let x = 0; x < cols; x++, p += step * 4) {
      if (data[p + 3] !== 255) continue
      const r = data[p], g = data[p + 1], b = data[p + 2]
      const low = Math.min(r, g, b)
      if (low >= MIN_PAPER) {
        red[g] += r; blue[g] += b
        if (++count[g] > count[plain]) plain = g
      } else {
        if (r + g + b < 3 * MIN_PAPER || Math.max(r, g, b) - low > 255 - MIN_PAPER) continue
        extra++; extraRed[g] += r; extraBlue[g] += b
      }
      if (++all[g] > all[cast]) cast = g
    }
  }
  const min = rows * cols * MIN_PAPER_SHARE
  if (count[plain] >= min) {
    const result = reduceOnPaper(data, width, height, step, copy, plain, Math.round(red[plain] / count[plain]),
      Math.round(blue[plain] / count[plain]), false)
    if (result) return result
  }
  // 기존 검사에서 바탕을 확인하지 못했을 때만 색이 밴 종이를 따로 검사한다.
  if (extra < min || all[cast] < min) return data
  const r = Math.round((red[cast] + extraRed[cast]) / all[cast])
  const b = Math.round((blue[cast] + extraBlue[cast]) / all[cast])
  return reduceOnPaper(data, width, height, step, copy, cast, r, b, true) ?? data
}

/** 바탕이 불확실할 때만 undefined를 반환한다. 문구의 근거가 모자라면 원본을 유지한다. */
function reduceOnPaper(data: Uint8Array, width: number, height: number, step: number, copy: CopyPixels,
  paper: number, r: number, b: number, tinted: boolean): Uint8Array | undefined {
  const cols = Math.floor(width / step), rows = Math.floor(height / step), n = cols * rows
  const side = Math.min(cols, rows), mid = Math.floor(step / 2)
  const offset = (x: number, y: number) => ((y * step + mid) * width + x * step + mid) * 4
  const hist = new Uint32Array(256), red = new Uint32Array(256), blue = new Uint32Array(256)
  const tolerance = (tinted ? 8 : 4) * paper
  const neutral = (p: number, g: number) => data[p + 3] === 255 &&
    Math.abs(data[p] * paper - r * g) <= tolerance && Math.abs(data[p + 2] * paper - b * g) <= tolerance

  const colors = new Uint32Array(256)
  const tones = new Uint8Array(n)
  let peak = 0, color = 0, background = 0
  for (let y = 0, i = 0; y < rows; y++) for (let x = 0; x < cols; x++, i++) {
    const p = offset(x, y), g = data[p + 1]
    const shaded = g >= paper * 0.62 && g <= paper * 0.88
    if (!neutral(p, g)) {
      if (shaded && data[p + 3] === 255 && data[p] <= r && data[p + 2] <= b) {
        red[g] += data[p]; blue[g] += data[p + 2]
        if (++colors[g] > colors[color]) color = g
      }
      continue
    }
    tones[i] = g
    if (Math.abs(g - paper) <= 6) background++
    if (shaded && ++hist[g] > hist[peak]) peak = g
  }
  if (background < n * 0.3) return undefined
  const inStroke = (i: number) => Math.abs(tones[i] - peak) <= 5 ? 1 : 0
  const strokeCenters: number[] = []
  function findStrokes() {
    strokeCenters.length = 0
    for (let y = 1; y < rows - 1; y++) for (let x = 1; x < cols - 1; x++) {
      const i = y * cols + x
      if (inStroke(i) && inStroke(i - 1) + inStroke(i + 1) + inStroke(i - cols) + inStroke(i + cols) >= 3) strokeCenters.push(i)
    }
  }

  let matches = neutral
  const hasGray = hist[peak] >= n * 0.001
  if (hasGray) findStrokes()
  // 가는 회색 괘선·글자 가장자리는 같은 농도가 많아도 굵은 획이 되지 않는다.
  // 회색 획이 모자라고 유색 음영이 더 뚜렷할 때만 바탕과의 혼합 비율을 확인한다.
  if (strokeCenters.length < n * 0.0015) {
    if (colors[color] < n * 0.001 || colors[color] <= hist[peak]) return data
    peak = color
    const dr = (r - red[peak] / colors[peak]) / (paper - peak)
    const db = (b - blue[peak] / colors[peak]) / (paper - peak)
    matches = (p, g) => data[p + 3] === 255 && !neutral(p, g) &&
      Math.abs(data[p] - r + dr * (paper - g)) <= 4 && Math.abs(data[p + 2] - b + db * (paper - g)) <= 4
    for (let y = 0, i = 0; y < rows; y++) for (let x = 0; x < cols; x++, i++) {
      const p = offset(x, y), g = data[p + 1]
      if (Math.abs(g - peak) <= 5) tones[i] = matches(p, g) ? g : 0
    }
    findStrokes()
  }

  const count = strokeCenters.length
  if (count < n * 0.0015 || count > n * 0.05) return data
  let sx = 0, sy = 0, xx = 0, yy = 0, xy = 0
  for (const i of strokeCenters) {
    const x = i % cols, y = Math.floor(i / cols)
    sx += x; sy += y; xx += x * x; yy += y * y; xy += x * y
  }
  const mx = sx / count, my = sy / count
  const vx = xx / count - mx * mx, vy = yy / count - my * my, cov = xy / count - mx * my
  if (Math.min(vx, vy) < (side * 0.07) ** 2 || cov * cov < 0.6 * vx * vy) return data
  const angle = Math.atan2(2 * cov, vx - vy) / 2
  const dx = Math.cos(angle), dy = Math.sin(angle)

  let alongGaps = 0, blank = 0, acrossGaps = 0, crossings = 0
  for (let u = -side; u <= side; u++) {
    let last = -Infinity, gap = -Infinity, ink = false
    for (let v = -Math.ceil(side * 0.1); v <= side * 0.1; v++) {
      const x = Math.round(mx + dx * u - dy * v), y = Math.round(my + dy * u + dx * v)
      if (x < 0 || x >= cols || y < 0 || y >= rows) continue
      const i = y * cols + x
      if (inStroke(i)) {
        if (v === 0) {
          if (blank >= 2) alongGaps++
          blank = 0
        }
        if (gap >= 3) acrossGaps++
        if (ink && v - last <= 3 && gap === 0) crossings++
        ink = false
        last = v
        gap = 0
      } else if (Math.abs(tones[i] - paper) <= 6) {
        if (v === 0) blank++
        gap++
      } else if (data[offset(x, y) + 1] < peak / 2) ink = true
    }
  }
  if (alongGaps < 5 || acrossGaps < side * 0.08 || crossings < 2) return data

  const radius = step * 2, stride = width * 4
  const ink = (p: number) => data[p + 1] < peak - 12
  // 두 색이 경쟁한 경우 그림 가장자리의 비슷한 혼합색을 지우지 않도록 실제 획에 닿아야 한다.
  const mixed = hasGray && matches !== neutral
  // 단색 획에서 같은 혼합 비율을 픽셀마다 다시 계산하지 않는다.
  const first = strokeCenters[0], sample = offset(first % cols, Math.floor(first / cols))
  const sr = data[sample], sg = data[sample + 1], sb = data[sample + 2]
  const same = (p: number) => data[p] === sr && data[p + 1] === sg && data[p + 2] === sb && data[p + 3] === 255
  const core = (p: number) => same(p) || Math.abs(data[p + 1] - peak) <= 5 && matches(p, data[p + 1])
  // 색 오차를 넓게 허용한 경우 가장자리·인쇄 망점을 건드리지 않도록 5×5 전체가 같은 획일 때만 바꾼다.
  function insideStroke(p: number): boolean {
    for (let y = -2; y <= 2; y++) {
      for (let x = -2; x <= 2; x++) if (!core(p + y * stride + x * 4)) return false
    }
    return true
  }
  const pad = tinted ? 2 : 1
  let out: Uint8Array | undefined
  const bottom = new Uint32Array(width)
  for (const i of strokeCenters) {
    const cx = i % cols, cy = Math.floor(i / cols)
    if (Math.abs(dx * (cy - my) - dy * (cx - mx)) > side * 0.1) continue
    const x = cx * step + mid, y = cy * step + mid
    // 중심의 y가 줄지 않으므로 열마다 이미 검사한 마지막 행 아래에서 이어 간다.
    const end = Math.min(height - 1 - pad, y + radius)
    for (let k = Math.max(pad, x - radius); k <= Math.min(width - 1 - pad, x + radius); k++) {
      const start = Math.max(pad, bottom[k] + 1, y - radius)
      bottom[k] = end
      for (let j = start; j <= end; j++) {
        const p = j * stride + k * 4, g = data[p + 1]
        if (tinted) {
          if (Math.abs(g - peak) > 5 || !insideStroke(p)) continue
        } else {
          if (g < peak - 7 || g >= paper - 12 || (!same(p) && !matches(p, g))) continue
          if (ink(p - 4) || ink(p + 4) || ink(p - stride) || ink(p + stride)) continue
          if (mixed && !core(p - 4) && !core(p + 4) && !core(p - stride) && !core(p + stride)) continue
        }
        out ??= copy(data)
        out[p] = r; out[p + 1] = paper; out[p + 2] = b
      }
    }
  }
  return out ?? data
}
