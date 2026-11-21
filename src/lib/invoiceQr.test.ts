import { describe, expect, it } from 'vitest'

import {
  hasRequiredInvoiceDetails,
  parseInvoiceQr,
  selectBestInvoiceQr,
  selectInvoiceQrCandidates,
} from './invoiceQr'

describe('parseInvoiceQr', () => {
  it('reads a valid invoice QR and validates the total against base + IVA', () => {
    const qr = 'F:06/01/2026*O:88,50*A:123456789*D:FT*G:INV-104*H:ATCUD-1*N:15,50*B:73,00'

    const result = parseInvoiceQr(qr)

    expect(result.errors).toHaveLength(0)
    expect(result.fields.date).toBe('2026-01-06')
    expect(result.fields.amount).toBe(88.5)
    expect(result.fields.nif).toBe('123456789')
    expect(result.fields.documentType).toBe('FT')
    expect(result.fields.documentNumber).toBe('INV-104')
    expect(result.fields.atcud).toBe('ATCUD-1')
    expect(result.fields.iva).toBe(15.5)
    expect(result.fields.base).toBe(73)
  })

  it('accepts the variant QR structure using compact date and I3/I4 fields', () => {
    const qr = 'A:516150359*B:504076418*C:Desconhecido*D:FT*E:N*F:20261102*G:FT Nav-F2026/832378*H:J665H2ST-832378*I1:PT*I3:28.30*I4:1.70*N:1.70*O:30.00*Q:Z9mB*R:1783'

    const result = parseInvoiceQr(qr)

    expect(result.errors).toHaveLength(0)
    expect(result.fields.date).toBe('2026-11-02')
    expect(result.fields.amount).toBe(30)
    expect(result.fields.nif).toBe('516150359')
    expect(result.fields.documentType).toBe('FT')
    expect(result.fields.documentNumber).toBe('FT Nav-F2026/832378')
    expect(result.fields.atcud).toBe('J665H2ST-832378')
    expect(result.fields.iva).toBe(1.7)
    expect(result.fields.base).toBe(28.3)
  })

  it('returns errors when the required fields are missing or invalid', () => {
    const result = parseInvoiceQr('F:99/99/2026*O:invalid*D:FT')

    expect(result.errors.length).toBeGreaterThan(0)
    expect(result.fields.date).toBeUndefined()
  })
})

describe('hasRequiredInvoiceDetails', () => {
  it('requires a valid NIF, invoice number and issue date', () => {
    expect(hasRequiredInvoiceDetails({
      nif: '123 456 789',
      documentNumber: 'INV-104',
      date: '2026-01-06',
    })).toBe(true)
    expect(hasRequiredInvoiceDetails({
      nif: '12345678',
      documentNumber: 'INV-104',
      date: '2026-01-06',
    })).toBe(false)
    expect(hasRequiredInvoiceDetails({
      nif: '123456789',
      documentNumber: '',
      date: '2026-01-06',
    })).toBe(false)
    expect(hasRequiredInvoiceDetails({
      nif: '123456789',
      documentNumber: 'INV-104',
      date: '',
    })).toBe(false)
  })
})

describe('selectBestInvoiceQr', () => {
  it('prefers an invoice QR with required details over an unrelated earlier QR', () => {
    const unrelatedQr = 'URL:https://example.com'
    const invoiceQr = 'F:06/01/2026*A:123456789*G:INV-104'

    expect(selectBestInvoiceQr([unrelatedQr, invoiceQr])).toBe(invoiceQr)
  })
})

describe('selectInvoiceQrCandidates', () => {
  it('keeps every valid invoice QR and ignores unrelated codes', () => {
    const firstInvoiceQr = 'F:06/01/2026*A:123456789*G:INV-104'
    const secondInvoiceQr = 'F:07/01/2026*A:987654321*G:INV-105'

    expect(selectInvoiceQrCandidates([
      'URL:https://example.com',
      firstInvoiceQr,
      'A:123456789*G:INV-106',
      secondInvoiceQr,
    ])).toEqual([firstInvoiceQr, secondInvoiceQr])
  })

  it('keeps one best partial QR when there are no complete invoices', () => {
    const partialQr = 'A:123456789*G:INV-104'

    expect(selectInvoiceQrCandidates(['URL:https://example.com', partialQr])).toEqual([partialQr])
  })
})
