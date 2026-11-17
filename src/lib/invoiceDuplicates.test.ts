import { describe, expect, it } from 'vitest'

import { findDuplicateInvoice } from './invoiceDuplicates'

describe('findDuplicateInvoice', () => {
  it('detects duplicates by reference even when casing differs', () => {
    const invoices = [{ ref: 'FT-2026-001', supplier: 'Alpha', date: '2026-01-10', amount: 100 }]

    const duplicate = findDuplicateInvoice(invoices, {
      ref: 'ft-2026-001',
      supplier: 'Beta',
      date: '2026-01-11',
      amount: 150,
    })

    expect(duplicate).toEqual(invoices[0])
  })

  it('detects duplicates by supplier, date and amount when reference is different', () => {
    const invoices = [{ ref: 'FT-2026-002', supplier: 'Acme', date: '2026-01-12', amount: 50.5 }]

    const duplicate = findDuplicateInvoice(invoices, {
      ref: 'FT-2026-999',
      supplier: 'acme',
      date: '2026-01-12',
      amount: 50.5,
    })

    expect(duplicate).toEqual(invoices[0])
  })
})
