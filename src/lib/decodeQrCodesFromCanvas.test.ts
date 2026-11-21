import { NotFoundException } from '@zxing/library'
import { describe, expect, it, vi } from 'vitest'

import { decodeQrCodesFromCanvas } from './decodeQrCodesFromCanvas'

const createResult = (text: string, offset: number) => ({
  getText: () => text,
  getResultPoints: () => [
    { getX: () => offset, getY: () => offset },
    { getX: () => offset + 40, getY: () => offset },
    { getX: () => offset, getY: () => offset + 40 },
  ],
})

describe('decodeQrCodesFromCanvas', () => {
  it('returns codes decoded before ZXing reports no more codes', () => {
    const fillRect = vi.fn()
    const canvas = {
      width: 200,
      height: 200,
      getContext: () => ({ fillStyle: '', fillRect }),
    } as unknown as HTMLCanvasElement
    const reader = {
      decodeFromCanvas: vi.fn()
        .mockReturnValueOnce(createResult('invoice-page-2', 10))
        .mockImplementationOnce(() => { throw NotFoundException.getNotFoundInstance() }),
    }

    expect(decodeQrCodesFromCanvas(canvas, reader)).toEqual(['invoice-page-2'])
    expect(fillRect).toHaveBeenCalledOnce()
  })

  it('continues decoding after masking a code and returns every found result', () => {
    const canvas = {
      width: 200,
      height: 200,
      getContext: () => ({ fillStyle: '', fillRect: vi.fn() }),
    } as unknown as HTMLCanvasElement
    const reader = {
      decodeFromCanvas: vi.fn()
        .mockReturnValueOnce(createResult('invoice-1', 10))
        .mockReturnValueOnce(createResult('invoice-2', 100))
        .mockImplementationOnce(() => { throw NotFoundException.getNotFoundInstance() }),
    }

    expect(decodeQrCodesFromCanvas(canvas, reader)).toEqual(['invoice-1', 'invoice-2'])
  })
})
