import type { ImageRegion } from "../pdf/image-regions.js"

interface Fill extends ImageRegion { tone: number; chroma: number }

/** 보정 PNG에서 삽화와 PDF가 직접 칠한 사각형을 구별할 때만 보관한다. */
export class PageArtwork {
  readonly figures: ImageRegion[] = []
  readonly captioned: ImageRegion[] = []
  private readonly fills: Fill[] = []
  private images: ImageRegion[] = []

  constructor(readonly width: number, readonly height: number) {}

  /** 흰 종이에 채움색과 불투명도를 적용한 값. 배경 그림이나 다른 도형이 있으면 아래에서 실제 화소와 대조한다. */
  readonly fill = (r: ImageRegion, rgb: number, alpha: number): void => {
    if (this.fills.length >= 512 || !rgb || rgb === 0xffffff) return
    const red = rgb >> 16, green = (rgb >> 8) & 255, blue = rgb & 255
    const lo = Math.min(red, green, blue)
    const tone = 255 - (255 - lo) * alpha
    if (tone < 128 || tone >= 245) return
    const chroma = (Math.max(red, green, blue) - lo) * alpha
    this.fills.push({ ...r, tone, chroma })
  }

  /** 전면·분할 스캔은 제외한다. 작은 장식을 더해 상한을 넘는 경우 기존 삽화만 보호한다. */
  prepare(regions: ImageRegion[]): boolean {
    const area = (r: ImageRegion) => (r.x2 - r.x1) * (r.y2 - r.y1)
    let remaining = this.width * this.height / 2
    for (const r of regions) {
      remaining -= area(r)
      if (remaining < 0) return false
    }
    this.images = regions
    for (const list of [this.figures, this.captioned]) {
      if (!list.length) continue
      const extra = list.reduce((sum, r) => sum + area(r), 0)
      if (extra > remaining) continue
      this.images = this.images.concat(list)
      remaining -= extra
    }
    return this.images.length > 0 || this.fills.length > 0
  }

  /** PDF 좌하단 기준 좌표를 격자로 옮긴다. 한 칸의 번짐만 허용해 삽화를 벗어나는 획은 계속 처리한다. */
  project(width: number, height: number, step: number, tones: Uint8Array, colors: Uint8Array, tolerance: number) {
    const cols = Math.floor(width / step), rows = Math.floor(height / step)
    const sx = width / (step * this.width), sy = height / (step * this.height)
    let mask: Uint8Array | undefined
    return (left: number, top: number, right: number, bottom: number, tiles: Int32Array, size: number): boolean => {
      if (this.images.some(r => left >= Math.floor(r.x1 * sx) - 1 && right <= Math.ceil(r.x2 * sx) &&
          top >= Math.floor((this.height - r.y2) * sy) - 1 && bottom <= Math.ceil((this.height - r.y1) * sy))) return true
      if (!this.fills.length) return false
      mask ??= this.shades(tones, colors, cols, rows, sx, sy, tolerance)
      let covered = 0
      for (let k = 0; k < size; k++) covered += mask[tiles[k]]
      // 경계의 혼색을 감안해도 성분의 90%가 PDF에 기록된 채움과 일치해야 한다.
      return covered * 10 >= size * 9
    }
  }

  /** 서로 맞닿은 칸은 한 성분으로 이어질 수 있다. 사각형 안에서 채움과 농도·채도가 맞는 격자만 센다. */
  private shades(tones: Uint8Array, colors: Uint8Array, cols: number, rows: number, sx: number, sy: number, tolerance: number): Uint8Array {
    const mask = new Uint8Array(tones.length)
    let remaining = tones.length
    for (const r of this.fills) {
      const x0 = Math.max(0, Math.floor(r.x1 * sx)), x1 = Math.min(cols, Math.ceil(r.x2 * sx))
      const y0 = Math.max(0, Math.floor((this.height - r.y2) * sy)), y1 = Math.min(rows, Math.ceil((this.height - r.y1) * sy))
      if (x0 >= x1 || y0 >= y1) continue
      const n = (x1 - x0) * (y1 - y0)
      // 쪽 바탕은 제외한다. 겹친 채움이 많아도 쪽 하나만큼만 검사한다.
      if (n > tones.length / 2 || n > remaining) continue
      remaining -= n
      for (let y = y0; y < y1; y++) for (let x = x0; x < x1; x++) {
        const i = y * cols + x
        if (Math.abs(r.tone - tones[i]) <= tolerance && Math.abs(r.chroma - colors[i]) <= tolerance) mask[i] = 1
      }
    }
    return mask
  }
}
