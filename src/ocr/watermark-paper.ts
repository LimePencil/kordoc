export function paperDiagonal(data: Uint8Array, width: number, height: number,
  copy: (source: Uint8Array) => Uint8Array): Uint8Array {
  const step = Math.max(2, Math.round(Math.min(width, height) / 220), Math.ceil(Math.sqrt(width * height / 120_000)))
  const cols = Math.floor(width / step), rows = Math.floor(height / step), n = cols * rows
  const side = Math.min(cols, rows), mid = Math.floor(step / 2)
  const offset = (i: number) => ((Math.floor(i / cols) * step + mid) * width + i % cols * step + mid) * 4
  const hist = new Uint32Array(256), red = new Uint32Array(256), blue = new Uint32Array(256)
  let paper = 0
  for (let i = 0; i < n; i++) {
    const p = offset(i), g = data[p + 1]
    if (data[p + 3] !== 255 || Math.min(data[p], g, data[p + 2]) < 192) continue
    red[g] += data[p]
    blue[g] += data[p + 2]
    if (++hist[g] > hist[paper]) paper = g
  }
  if (hist[paper] < n * 0.06) return data
  const r = Math.round(red[paper] / hist[paper]), b = Math.round(blue[paper] / hist[paper])
  const neutral = (p: number, g: number) => data[p + 3] === 255 &&
    Math.abs(data[p] - r * g / paper) <= 4 && Math.abs(data[p + 2] - b * g / paper) <= 4

  hist.fill(0); red.fill(0); blue.fill(0)
  const colors = new Uint32Array(256)
  const tones = new Uint8Array(n)
  let peak = 0, color = 0, background = 0
  for (let i = 0; i < n; i++) {
    const p = offset(i), g = data[p + 1]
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
  if (background < n * 0.3) return data
  let matches = neutral
  // 회색 획이 없으면 가장 흔한 유색 음영과 바탕색 사이의 혼합색만 후보로 삼는다.
  // 가장자리의 반투명 픽셀도 같은 비율로 세 채널이 변해야 한다.
  if (hist[peak] < n * 0.001) {
    if (colors[color] < n * 0.001) return data
    peak = color
    const dr = (r - red[peak] / colors[peak]) / (paper - peak)
    const db = (b - blue[peak] / colors[peak]) / (paper - peak)
    matches = (p, g) => data[p + 3] === 255 && !neutral(p, g) &&
      Math.abs(data[p] - r + dr * (paper - g)) <= 4 && Math.abs(data[p + 2] - b + db * (paper - g)) <= 4
    for (let i = 0; i < n; i++) {
      const p = offset(i), g = data[p + 1]
      if (Math.abs(g - peak) <= 5) tones[i] = matches(p, g) ? g : 0
    }
  }

  const inStroke = (i: number) => Math.abs(tones[i] - peak) <= 5 ? 1 : 0
  const strokeCenters: number[] = []
  let sx = 0, sy = 0, xx = 0, yy = 0, xy = 0
  for (let y = 1; y < rows - 1; y++) for (let x = 1; x < cols - 1; x++) {
    const i = y * cols + x
    if (!inStroke(i) || inStroke(i - 1) + inStroke(i + 1) + inStroke(i - cols) + inStroke(i + cols) < 3) continue
    strokeCenters.push(i)
    sx += x; sy += y; xx += x * x; yy += y * y; xy += x * y
  }
  const count = strokeCenters.length
  if (count < n * 0.0015 || count > n * 0.05) return data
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
      } else if (data[offset(i) + 1] < peak / 2) ink = true
    }
  }
  if (alongGaps < 5 || acrossGaps < side * 0.08 || crossings < 2) return data

  const out = copy(data), radius = step * 2, stride = width * 4
  const ink = (p: number) => data[p + 1] < peak - 12
  for (const i of strokeCenters) {
    const cx = i % cols, cy = Math.floor(i / cols)
    if (Math.abs(dx * (cy - my) - dy * (cx - mx)) > side * 0.1) continue
    const x = cx * step + mid, y = cy * step + mid
    for (let j = Math.max(1, y - radius); j <= Math.min(height - 2, y + radius); j++) {
      for (let k = Math.max(1, x - radius); k <= Math.min(width - 2, x + radius); k++) {
        const p = j * stride + k * 4, g = data[p + 1]
        if (g < peak - 7 || g >= paper - 12 || !matches(p, g)) continue
        if (ink(p - 4) || ink(p + 4) || ink(p - stride) || ink(p + stride)) continue
        out[p] = r; out[p + 1] = paper; out[p + 2] = b
      }
    }
  }
  return out
}
