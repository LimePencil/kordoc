const PALE_TONE = 225

type CopyPixels = (source: Uint8Array) => Uint8Array
const copyPixels: CopyPixels = source => new Uint8Array(source)

/**
 * 스캔에 합성된 연한 글씨를 OCR 입력이나 별도 출력용 사본에서 완화한다.
 * OCR 전에 쪽 전체를 이진화하면 가는 획과 소수점까지 손상된다. 작은 격자에서 비슷한
 * 밝기의 넓은 획을 찾고 그 주변만 보정한다. 원본은 수정하지 않는다.
 */
export class WatermarkFilter {
  // 문서마다 한 인스턴스. 앞쪽의 격자 밝기만 보관하며 다른 판형에서는 쓰지 않는다.
  private previous?: { width: number; height: number; tones: Uint8Array }

  apply(data: Uint8Array, width: number, height: number, target: "builtin" | "provider" | "export" = "builtin",
    copy: CopyPixels = copyPixels): Uint8Array {
    const builtin = target === "builtin"
    const side = Math.min(width, height)
    // 보정본은 최대 48 MB. 원본과 크기가 항상 같아야 좌표가 맞는다.
    const prev = this.previous
    this.previous = undefined
    if (data.length === 0 || side < 256 || width * height > 12_000_000) return data
    const step = Math.max(3, Math.round(side / 440))
    const cols = Math.floor(width / step), rows = Math.floor(height / step)
    const n = cols * rows
    const { tones, colors, solid, count, white, paleTiles } = sampleTiles(data, width, step, cols, n)
    if (white < width * height * 0.62 || count < 24) return data
    // 유색 막 때문에 음영 상한을 넘은 경우에도 나머지 음영은 14%를 넘을 수 없다.
    // 내장 OCR에서만 짧은 변 기준 6% 이내의 유색 격자를 검사하고 쪽 간 근거로 쓰지 않는다.
    const shadeLimit = n * 0.14
    const dense = count > shadeLimit
    if (dense) {
      if (!builtin || count > n * 0.2) return data
      let coloredCount = 0
      for (let i = 0; i < n; i++) {
        if (colors[i] > 24 && 255 - tones[i] - colors[i] < 18) coloredCount++
        else tones[i] = 0
      }
      if (coloredCount > Math.min(cols, rows) ** 2 * 0.06 || count - coloredCount > shadeLimit) return data
    }

    // 차트 축·표 선이 대각선과 닿으면 하나의 큰 성분으로 합쳐진다. 묶기 전에 긴 직선을 분리한다.
    const prior = !dense && prev?.width === width && prev.height === height ? prev.tones : undefined
    const rules = straightRules(tones, cols, rows)
    if (!dense) this.previous = { width, height, tones }
    const seen = new Uint8Array(n), queue = new Int32Array(count)
    const histogram = new Uint32Array(256)
    let result: Uint8Array | undefined
    for (let start = 0; start < n; start++) {
      const tone = tones[start]
      if (!tone || seen[start]) continue
      let left = cols, right = 0, top = rows, bottom = 0, repeated = 0, colorSum = 0
      queue[0] = start
      seen[start] = 1
      let size = 1, cores = 0
      for (let k = 0; k < size; k++) {
        const i = queue[k], x = i % cols, y = Math.floor(i / cols)
        colorSum += colors[i]
        cores += solid[i]
        left = Math.min(left, x)
        right = Math.max(right, x)
        top = Math.min(top, y)
        bottom = Math.max(bottom, y)
        if (prior && Math.abs(prior[i] - tones[i]) <= 10) repeated++
        // 본문 획이 가로막은 한 격자 간격은 건너뛴다.
        for (let r = Math.max(0, y - 2); r <= Math.min(rows - 1, y + 2); r++) {
          for (let c = Math.max(0, x - 2); c <= Math.min(cols - 1, x + 2); c++) {
            const j = r * cols + c
            if (seen[j] || Math.abs(tones[j] - tone) > 14) continue
            seen[j] = 1
            queue[size++] = j
          }
        }
      }
      // 작은 글자·긴 직선·사각형 채움 제외. 같은 위치와 농도로 반복된 획은 작은 것도 허용한다.
      const w = right - left + 1, h = bottom - top + 1
      if (size < 24 || Math.min(w, h) < 5 || size > w * h * 0.8) continue
      const span = Math.max(w, h) * step / side
      if (span < 0.025) continue
      const short = h * step <= side * 0.055
      if (short && isLabel(tones, cols, left, top, w, h, tone)) continue
      // 작은 세로 문구의 첫 쪽 보정은 내장 엔진에서만 검증됐다. 외부 OCR은 반복 근거가 있어야 한다.
      let column: number[] | undefined
      if ((span < 0.045 || size < 60) && repeated < size * 0.6) {
        if (!builtin) continue
        column = marginColumn(tones, cols, rows, left, top, w, h, tone)
        if (!column) continue
      }
      const colored = colorSum > 24 * size
      const margin = Math.min(left, top, cols - right - 1, rows - bottom - 1)
      const nearEdge = margin < Math.min(rows, cols) * 0.1
      // 촬영한 종이 가장자리의 그림자는 약간의 색을 띠고 균일한 격자가 드물다.
      if (!column && nearEdge && colorSum > 0 && cores * 10 < size) continue
      // 긴 영수증은 쪽 높이로 위아래 여백을 잰다. 끝에만 있는 회색 획은 균일한 격자가
      // 절반 이상일 때 내장 OCR에서만 보정한다. 여백 문구와 반복 획은 별도 근거가 있다.
      const atPageEnd = Math.min(bottom + 1, rows - top) <= rows * 0.1
      if (!column && colored && atPageEnd && rules && overlapsColorBand(rules, colors, cols, left, top, w, h)) continue
      const isolated = !column && repeated < size * 0.6
      if (isolated) {
        if (!cores && (!colored || tone >= 210)) continue
        if (!colored && atPageEnd && (!builtin || cores * 2 < size)) continue
      }
      // 스캔지의 옅은 음영과 번진 가로선은 넓은 획처럼 이어져도 격자마다 농도가 다르다.
      // 종이와 대비가 작거나 가로로 긴 회색 성분은 같은 농도의 격자가 충분할 때만 쓴다.
      const weak = isolated && cores * 3 < size * 2 && (tone >= 210 || (short && colorSum > 0))
      if (!colored && (weak || tone >= 210 || w > 6 * h)) {
        histogram.fill(0)
        let sum = 0, peak = 0
        for (let k = 0; k < size; k++) {
          const v = tones[queue[k]]
          sum += v
          peak = Math.max(peak, ++histogram[v])
        }
        const pale = sum >= PALE_TONE * size
        // 직선을 가르고 남은 용지 끝의 그림자는 격자 끝에서 떨어져 있을 수도 있다.
        if (pale && isolated && count - size > shadeLimit / 2) continue
        // 긴 영수증은 옅은 음영의 넓이를 짧은 변 기준으로 잰다. 여백의 얼룩도 세로 문구처럼 모일 수 있다.
        if (pale && repeated < size * 0.6 && paleTiles - size > Math.min(rows, cols) ** 2 * 0.07) continue
        if (pale && !column && (atPageEnd || nearEdge)) continue
        if ((weak || pale || w > 6 * h) && peak * 3 < size * 2) continue
      }
      const tint = dense ? overprint(data, width, height, step, cols, queue.subarray(0, size)) : undefined
      if (dense && tint === undefined) continue
      result ??= copy(data)
      for (const i of column ?? queue.subarray(0, size)) {
        const x = (i % cols) * step, y = Math.floor(i / cols) * step
        const bg = prior && Math.abs(prior[i] - tones[i]) <= 10 ? Math.max(prior[i], tones[i]) : tones[i]
        // 겹친 격자도 매번 원본에서 읽어 같은 픽셀을 거듭 밝히지 않는다.
        for (let dy = Math.max(0, y - step); dy < Math.min(height, y + step * 2); dy++) {
          for (let dx = Math.max(0, x - step); dx < Math.min(width, x + step * 2); dx++) {
            if (rules && dx < cols * step && rules[Math.floor(dy / step) * cols + Math.floor(dx / step)]) continue
            const p = (dy * width + dx) * 4
            const low = Math.min(data[p], data[p + 1], data[p + 2])
            if (low >= 250 || data[p + 3] !== 255) continue
            const high = Math.max(data[p], data[p + 1], data[p + 2])
            // 유색 막이 검은 획 위에 올라가도 채널 차는 남는다. 바탕의 농도와 채널 차가
            // 맞을 때만 어두운 픽셀까지 역보정한다. 무채색 잉크와 다른 색 글자는 보호한다.
            const chroma = high - low
            // 유색 획 주변의 옅은 점은 채널 차보다 회색 성분이 크면 출력에 그대로 남긴다.
            if (target === "export" && colored && chroma <= 24 && chroma < 255 - high) continue
            const tinted = colored && chroma > 24 && Math.abs(255 - bg - chroma) < 18
            if (tint !== undefined && (!tinted || !sameTint(data, p, tint))) continue
            if (!tinted && low < bg - 20) continue
            const v = !tinted && chroma > 24 ? high : Math.min(255, Math.round(low * 255 / bg))
            result[p] = result[p + 1] = result[p + 2] = v
          }
        }
      }
    }
    return result ?? data
  }
}

/** 무채색 종이와 잉크에 같은 색을 덧씌우면 세 채널의 밝기 변화량이 같다. */
function sameTint(data: Uint8Array, p: number, q: number): boolean {
  const r = data[p] - data[q], g = data[p + 1] - data[q + 1], b = data[p + 2] - data[q + 2]
  return Math.max(r, g, b) - Math.min(r, g, b) <= 14
}

/** 잉크 양쪽의 종이까지 같은 색을 띠어야 한다. 두 색 면의 경계나 한 점의 잡음은 제외한다. */
function overprint(data: Uint8Array, width: number, height: number, step: number, cols: number, tiles: Int32Array) {
  const mid = Math.floor(step / 2)
  let first: number | undefined
  for (const i of tiles) {
    const x = i % cols * step, y = Math.floor(i / cols) * step
    const p = ((y + mid) * width + x + mid) * 4
    const low = Math.min(data[p], data[p + 1], data[p + 2])
    if (low < 145 || Math.max(data[p], data[p + 1], data[p + 2]) - low <= 24 || data[p + 3] !== 255) continue
    for (let dy = Math.max(0, y - step); dy < Math.min(height, y + step * 2); dy++) {
      for (let dx = Math.max(0, x - step); dx < Math.min(width, x + step * 2); dx++) {
        const q = (dy * width + dx) * 4
        if (data[q + 3] !== 255 || Math.min(data[q], data[q + 1], data[q + 2]) >= 145 || !sameTint(data, p, q)) continue
        const rx = 2 * dx - x - mid, ry = 2 * dy - y - mid
        if (rx < 0 || rx >= width || ry < 0 || ry >= height) continue
        const r = (ry * width + rx) * 4
        if (data[r + 3] !== 255 || Math.min(data[r], data[r + 1], data[r + 2]) < 145 || !sameTint(data, p, r)) continue
        if (first === undefined) first = q
        else if (first !== q && sameTint(data, first, q)) return first
      }
    }
  }
}

/** 격자마다 흰 여백과 본문 잉크를 제외한 중간 밝기의 면적·균일도·채널 차를 잰다. */
function sampleTiles(data: Uint8Array, width: number, step: number, cols: number, n: number) {
  const tones = new Uint8Array(n), colors = new Uint8Array(n), solid = new Uint8Array(n)
  const pixels = new DataView(data.buffer, data.byteOffset, data.byteLength)
  const opaqueWhite = -1
  let white = 0, count = 0, paleTiles = 0
  for (let i = 0, y = 0; i < n; y += step) for (let x = 0; x < cols * step; x += step, i++) {
    let sum = 0, color = 0, hits = 0, low = 255, high = 0
    for (let dy = 0; dy < step; dy++) {
      let p = ((y + dy) * width + x) * 4
      const end = Math.min(p + step * 4, data.byteLength - 3)
      for (; p < end; p += 4) {
        const rgba = pixels.getInt32(p, true)
        if (rgba === opaqueWhite) {
          white++
          continue
        }
        if ((rgba >>> 24) !== 255) continue
        const r = rgba & 255, g = (rgba >>> 8) & 255, b = (rgba >>> 16) & 255
        const v = Math.min(r, g, b)
        if (v >= 245) white++
        if (v < 145 || v > 237) continue
        sum += v
        color += Math.max(r, g, b) - v
        low = Math.min(low, v)
        high = Math.max(high, v)
        hits++
      }
    }
    if (hits >= step * step * 0.42 && high - low <= 24) {
      tones[i] = Math.round(sum / hits)
      if (tones[i] >= PALE_TONE) paleTiles++
      colors[i] = Math.round(color / hits)
      if (hits === step * step && high - low <= 5) solid[i] = 1
      count++
    }
  }
  return { tones, colors, solid, count, white, paleTiles }
}

/** 머리말·꼬리말에서 색 띠를 직선으로 분리하고 남은 로고 조각을 보호한다. 보정 범위처럼 한 칸 더 본다. */
function overlapsColorBand(rules: Uint8Array, colors: Uint8Array, cols: number, left: number, top: number, w: number, h: number) {
  const right = Math.min(cols, left + w + 1), bottom = Math.min(rules.length / cols, top + h + 1)
  for (let y = Math.max(0, top - 1); y < bottom; y++) {
    for (let x = Math.max(0, left - 1); x < right; x++) {
      const i = y * cols + x
      if (rules[i] && colors[i] > 24) return true
    }
  }
  return false
}

/** 작은 빈 사각형과 같은 높이로 이어지는 가로 글줄은 반복되더라도 보호한다. */
function isLabel(tones: Uint8Array, cols: number, left: number, top: number, w: number, h: number, tone: number): boolean {
  const matches = (x: number, y: number) => Math.abs(tones[y * cols + x] - tone) <= 14
  if (Math.abs(w - h) <= 2 && matches(left, top) && matches(left + w - 1, top) &&
      matches(left, top + h - 1) && matches(left + w - 1, top + h - 1)) {
    let hollow = true
    for (let y = Math.floor(h / 3); y < Math.ceil(2 * h / 3); y++) {
      for (let x = Math.floor(w / 3); x < Math.ceil(2 * w / 3); x++) {
        if (matches(left + x, top + y)) hollow = false
      }
    }
    if (hollow) return true
  }
  for (const dir of [-1, 1]) {
    let filled = 0
    for (let i = 1; i <= 2 * h; i++) {
      const x = (dir < 0 ? left : left + w - 1) + dir * i
      if (x < 0 || x >= cols) break
      let first = h, last = -1
      for (let y = 0; y < h; y++) {
        if (!matches(x, top + y)) continue
        first = Math.min(first, y)
        last = y
      }
      if (last - first >= h * 0.6) filled++
    }
    if (filled >= h * 0.55) return true
  }
  return false
}

/** 여백에서 비슷한 크기와 농도의 글자가 세로로 세 개 이상 줄지으면 첫 쪽도 보정한다. */
function marginColumn(tones: Uint8Array, cols: number, rows: number, left: number, top: number,
  w: number, h: number, tone: number): number[] | undefined {
  if (Math.min(left, cols - left - w) + w > cols * 0.13 || h < w * 0.7 || h > w * 1.3) return
  // 글자 크기로 검색 범위를 한정한다. 위·아래 이웃이 모두 있거나 한쪽으로 두 글자가 이어져야 한다.
  const pitch = Math.round(Math.max(w, h) * 1.25)
  const nearby = (offset: number) => {
    const y0 = top + offset * pitch
    if (y0 < 0 || y0 + h > rows) return false
    let hits = 0
    for (let y = y0; y < y0 + h; y++) {
      for (let x = left; x < left + w; x++) if (Math.abs(tones[y * cols + x] - tone) <= 14) hits++
    }
    return hits >= w * h * 0.21 && hits <= w * h * 0.8
  }
  const above = nearby(-1), below = nearby(1)
  const first = above && below ? -1 : above && nearby(-2) ? -2 : below && nearby(2) ? 0 : undefined
  if (first === undefined) return
  // 줄을 확인한 뒤에는 분리된 자모까지 한꺼번에 보정한다. 일부만 남기면 OCR이 숫자로 읽기도 한다.
  const tiles: number[] = []
  const pad = Math.ceil(w / 4)
  for (let y = Math.max(0, top + first * pitch - pad); y < Math.min(rows, top + (first + 2) * pitch + h + pad); y++) {
    for (let x = Math.max(0, left - pad); x < Math.min(cols, left + w + pad); x++) {
      const i = y * cols + x
      if (Math.abs(tones[i] - tone) <= 14) tiles.push(i)
    }
  }
  return tiles
}

/** 양 방향을 원래 격자에서 검사해야 교차 지점에서 다른 방향의 선이 끊기지 않는다. */
function straightRules(tones: Uint8Array, cols: number, rows: number): Uint8Array | undefined {
  const minRun = Math.max(24, Math.ceil(Math.min(cols, rows) * 0.09))
  let mask: Uint8Array | undefined
  function scan(start: number, stride: number, length: number) {
    let run = 0
    for (let k = 0; k <= length; k++) {
      const i = start + k * stride
      if (k < length && tones[i]) {
        run++
        continue
      }
      if (run >= minRun) {
        mask ??= new Uint8Array(tones.length)
        for (let j = 1; j <= run; j++) mask[i - j * stride] = 1
      }
      run = 0
    }
  }
  for (let y = 0; y < rows; y++) scan(y * cols, 1, cols)
  for (let x = 0; x < cols; x++) scan(x, cols, rows)
  if (mask) for (let i = 0; i < tones.length; i++) if (mask[i]) tones[i] = 0
  return mask
}
