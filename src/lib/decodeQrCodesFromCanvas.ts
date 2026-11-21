import { Exception } from '@zxing/library'

type QrResultPoint = {
  getX(): number
  getY(): number
}

type QrScanResult = {
  getText(): string
  getResultPoints(): QrResultPoint[]
}

type CanvasQrReader = {
  decodeFromCanvas(canvas: HTMLCanvasElement): QrScanResult
}

const thresholdCanvasForQr = (canvas: HTMLCanvasElement) => {
  const context = canvas.getContext('2d')
  if (!context || canvas.width === 0 || canvas.height === 0) return false

  let imageData: ImageData
  try {
    imageData = context.getImageData(0, 0, canvas.width, canvas.height)
  } catch {
    return false
  }

  const { data } = imageData
  const histogram = new Uint32Array(256)
  const luminances = new Uint8Array(canvas.width * canvas.height)
  let totalLuminance = 0

  for (let pixelIndex = 0; pixelIndex < luminances.length; pixelIndex += 1) {
    const offset = pixelIndex * 4
    const alpha = data[offset + 3] / 255
    const red = data[offset] * alpha + 255 * (1 - alpha)
    const green = data[offset + 1] * alpha + 255 * (1 - alpha)
    const blue = data[offset + 2] * alpha + 255 * (1 - alpha)
    const luminance = Math.round(0.299 * red + 0.587 * green + 0.114 * blue)
    luminances[pixelIndex] = luminance
    histogram[luminance] += 1
    totalLuminance += luminance
  }

  let backgroundWeight = 0
  let backgroundLuminance = 0
  let maximumVariance = -1
  let threshold = 127

  for (let level = 0; level < histogram.length; level += 1) {
    backgroundWeight += histogram[level]
    if (backgroundWeight === 0) continue

    const foregroundWeight = luminances.length - backgroundWeight
    if (foregroundWeight === 0) break

    backgroundLuminance += level * histogram[level]
    const backgroundMean = backgroundLuminance / backgroundWeight
    const foregroundMean = (totalLuminance - backgroundLuminance) / foregroundWeight
    const variance = backgroundWeight * foregroundWeight * (backgroundMean - foregroundMean) ** 2

    if (variance > maximumVariance) {
      maximumVariance = variance
      threshold = level
    }
  }

  for (let pixelIndex = 0; pixelIndex < luminances.length; pixelIndex += 1) {
    const value = luminances[pixelIndex] <= threshold ? 0 : 255
    const offset = pixelIndex * 4
    data[offset] = value
    data[offset + 1] = value
    data[offset + 2] = value
    data[offset + 3] = 255
  }

  context.putImageData(imageData, 0, 0)
  return true
}

export const decodeQrCodesFromCanvas = (
  canvas: HTMLCanvasElement,
  reader: CanvasQrReader,
  fallbackReaders: CanvasQrReader[] = [],
) => {
  const context = canvas.getContext('2d')
  if (!context) throw new Error('Não foi possível criar o canvas para ler os códigos QR.')

  const qrTexts: string[] = []
  const scannedCenters: Array<{ x: number; y: number; size: number }> = []
  const readers = [reader, ...fallbackReaders]
  let thresholdApplied = false

  for (let attempt = 0; attempt < 32; attempt += 1) {
    let result: QrScanResult | undefined
    for (const candidateReader of readers) {
      try {
        result = candidateReader.decodeFromCanvas(canvas)
        break
      } catch (error) {
        if (!(error instanceof Exception)) throw error
      }
    }
    if (!result) {
      if (!thresholdApplied && thresholdCanvasForQr(canvas)) {
        thresholdApplied = true
        attempt -= 1
        continue
      }
      break
    }

    const points = result.getResultPoints()
    if (points.length < 3) {
      qrTexts.push(result.getText())
      break
    }

    const xValues = points.map((point) => point.getX())
    const yValues = points.map((point) => point.getY())
    const minX = Math.min(...xValues)
    const maxX = Math.max(...xValues)
    const minY = Math.min(...yValues)
    const maxY = Math.max(...yValues)
    const center = { x: (minX + maxX) / 2, y: (minY + maxY) / 2 }
    const size = Math.max(maxX - minX, maxY - minY)
    const repeatedCenter = scannedCenters.some((scanned) =>
      Math.hypot(scanned.x - center.x, scanned.y - center.y) < Math.max(12, Math.min(scanned.size, size) * 0.1),
    )
    if (repeatedCenter) break

    qrTexts.push(result.getText())
    scannedCenters.push({ ...center, size })

    const padding = Math.max(12, size * 0.4)
    const left = Math.max(0, minX - padding)
    const top = Math.max(0, minY - padding)
    const right = Math.min(canvas.width, maxX + padding)
    const bottom = Math.min(canvas.height, maxY + padding)
    context.fillStyle = '#fff'
    context.fillRect(left, top, right - left, bottom - top)
  }

  return qrTexts
}
