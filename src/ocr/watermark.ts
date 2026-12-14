/**
 * 스캔에 합성된 연한 글씨를 OCR 입력에서만 약하게 한다. 색 순서(RGBA·BGRA)에 무관하다.
 * OCR 전에 쪽 전체를 이진화하면 가는 획과 소수점까지 손상된다. 작은 격자에서 비슷한
 * 밝기의 넓은 획을 찾고 그 주변만 보정한다. 원본은 괘선·페이지 이미지에 그대로 쓴다.
 */
export class WatermarkFilter {
  // 문서마다 한 인스턴스. 앞쪽의 격자 밝기만 보관하며 다른 판형에서는 쓰지 않는다.
  private previous?: { width: number; height: number; tones: Uint8Array }

  apply(data: Uint8Array, width: number, height: number): Uint8Array {
    const side = Math.min(width, height)
    // 보정본은 최대 48 MB. 원본과 크기가 항상 같아야 좌표가 맞는다.
    const prev = this.previous
    this.previous = undefined
    if (side < 256 || width * height > 12_000_000) return data
    const step = Math.max(3, Math.round(side / 440))
    const cols = Math.floor(width / step), rows = Math.floor(height / step)
    const n = cols * rows
    const prior = prev?.width === width && prev.height === height ? prev.tones : undefined
    const { tones, colors, count, white } = sampleTiles(data, width, step, cols, n)
    // 사진·넓은 음영 면은 건드리지 않는다.
    if (white < width * height * 0.62 || count < 24 || count > n * 0.14) return data

    this.previous = { width, height, tones }
    const seen = new Uint8Array(n), queue = new Int32Array(count)
    let result: Uint8Array | undefined
    for (let start = 0; start < n; start++) {
      const tone = tones[start]
      if (!tone || seen[start]) continue
      let left = cols, right = 0, top = rows, bottom = 0, repeated = 0, colorSum = 0
      queue[0] = start
      seen[start] = 1
      let size = 1
      for (let k = 0; k < size; k++) {
        const i = queue[k], x = i % cols, y = Math.floor(i / cols)
        colorSum += colors[i]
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
      const repeat = repeated >= size * 0.6
      if (size < (repeat ? 24 : 60) || Math.min(w, h) < 5 || size > w * h * 0.8 ||
          Math.max(w, h) * step < side * (repeat ? 0.025 : 0.045)) continue
      const colored = colorSum > 24 * size
      result ??= new Uint8Array(data)
      for (let k = 0; k < size; k++) {
        const i = queue[k], x = (i % cols) * step, y = Math.floor(i / cols) * step
        const bg = prior && Math.abs(prior[i] - tones[i]) <= 10 ? Math.max(prior[i], tones[i]) : tones[i]
        // 가장자리의 반투명 픽셀까지 포함. 원본에서 매번 읽어 겹친 부위를 거듭 밝히지 않는다.
        for (let dy = Math.max(0, y - step); dy < Math.min(height, y + step * 2); dy++) {
          for (let dx = Math.max(0, x - step); dx < Math.min(width, x + step * 2); dx++) {
            const p = (dy * width + dx) * 4
            const low = Math.min(data[p], data[p + 1], data[p + 2])
            if (low >= 250 || data[p + 3] !== 255) continue
            const high = Math.max(data[p], data[p + 1], data[p + 2])
            // 유색 막이 검은 획 위에 올라가도 채널 차는 남는다. 바탕의 농도와 채널 차가
            // 맞을 때만 어두운 픽셀까지 역보정한다. 무채색 잉크와 다른 색 글자는 보호한다.
            const chroma = high - low
            const tinted = colored && chroma > 24 && Math.abs(255 - bg - chroma) < 18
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

/** 격자마다 흰 여백과 본문 잉크를 제외한 중간 밝기의 면적·균일도·채널 차를 잰다. */
function sampleTiles(data: Uint8Array, width: number, step: number, cols: number, n: number) {
  const tones = new Uint8Array(n), colors = new Uint8Array(n)
  let white = 0, count = 0
  for (let i = 0; i < n; i++) {
    const x = (i % cols) * step, y = Math.floor(i / cols) * step
    let sum = 0, color = 0, hits = 0, low = 255, high = 0
    for (let dy = 0; dy < step; dy++) {
      let p = ((y + dy) * width + x) * 4
      for (let dx = 0; dx < step; dx++, p += 4) {
        if (data[p + 3] !== 255) continue
        const v = Math.min(data[p], data[p + 1], data[p + 2])
        if (v >= 245) white++
        if (v < 145 || v > 237) continue
        sum += v
        color += Math.max(data[p], data[p + 1], data[p + 2]) - v
        low = Math.min(low, v)
        high = Math.max(high, v)
        hits++
      }
    }
    if (hits >= step * step * 0.42 && high - low <= 24) {
      tones[i] = Math.round(sum / hits)
      colors[i] = Math.round(color / hits)
      count++
    }
  }
  return { tones, colors, count, white }
}
