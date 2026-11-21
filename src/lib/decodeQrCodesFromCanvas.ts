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

export const decodeQrCodesFromCanvas = (canvas: HTMLCanvasElement, reader: CanvasQrReader) => {
  const context = canvas.getContext('2d')
  if (!context) throw new Error('Não foi possível criar o canvas para ler os códigos QR.')

  const qrTexts: string[] = []
  const scannedCenters: Array<{ x: number; y: number; size: number }> = []

  for (let attempt = 0; attempt < 32; attempt += 1) {
    let result: QrScanResult
    try {
      result = reader.decodeFromCanvas(canvas)
    } catch (error) {
      if (error instanceof Exception) break
      throw error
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
