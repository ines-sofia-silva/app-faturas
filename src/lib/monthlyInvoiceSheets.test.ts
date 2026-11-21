import { describe, expect, it } from 'vitest'

import {
  getInvoiceMonthSheetName,
  getInvoiceMonthSheetNameFromValue,
  groupInvoicesByMonth,
  invoiceMonthSheetNames,
} from './monthlyInvoiceSheets'

describe('invoiceMonthSheetNames', () => {
  it('provides the twelve Portuguese month tab names', () => {
    expect(invoiceMonthSheetNames).toHaveLength(12)
    expect(invoiceMonthSheetNames[0]).toBe('Janeiro')
    expect(invoiceMonthSheetNames[11]).toBe('Dezembro')
  })
})

describe('getInvoiceMonthSheetName', () => {
  it('uses the invoice issue month and rejects invalid dates', () => {
    expect(getInvoiceMonthSheetName('2026-03-19')).toBe('Março')
    expect(getInvoiceMonthSheetName('invalid')).toBeUndefined()
    expect(getInvoiceMonthSheetName('2026-13-19')).toBeUndefined()
  })
})

describe('getInvoiceMonthSheetNameFromValue', () => {
  it('handles ISO, Portuguese and spreadsheet serial dates', () => {
    expect(getInvoiceMonthSheetNameFromValue('2026-03-19')).toBe('Março')
    expect(getInvoiceMonthSheetNameFromValue('19/03/2026')).toBe('Março')
    expect(getInvoiceMonthSheetNameFromValue(46000)).toBe('Dezembro')
  })

  it('rejects values that do not represent a usable date', () => {
    expect(getInvoiceMonthSheetNameFromValue('')).toBeUndefined()
    expect(getInvoiceMonthSheetNameFromValue('31/13/2026')).toBeUndefined()
    expect(getInvoiceMonthSheetNameFromValue(Number.NaN)).toBeUndefined()
  })
})

describe('groupInvoicesByMonth', () => {
  it('creates a sheet for each month of every invoice year', () => {
    const sheets = groupInvoicesByMonth([
      { date: '2025-01-12', ref: 'January' },
      { date: '2025-12-03', ref: 'December' },
      { date: '2026-01-01', ref: 'Next year' },
    ])

    expect(sheets).toHaveLength(24)
    expect(sheets[0]).toEqual({
      name: 'Janeiro 2025',
      invoices: [{ date: '2025-01-12', ref: 'January' }],
    })
    expect(sheets[11]).toEqual({
      name: 'Dezembro 2025',
      invoices: [{ date: '2025-12-03', ref: 'December' }],
    })
    expect(sheets[12]).toEqual({
      name: 'Janeiro 2026',
      invoices: [{ date: '2026-01-01', ref: 'Next year' }],
    })
    expect(sheets[1].invoices).toEqual([])
  })

  it('creates twelve empty month sheets when there are no invoices', () => {
    const sheets = groupInvoicesByMonth([], 2026)

    expect(sheets).toHaveLength(12)
    expect(sheets.every((sheet) => sheet.invoices.length === 0)).toBe(true)
    expect(sheets[0].name).toBe('Janeiro 2026')
  })

  it('keeps invoices with invalid dates in a separate sheet', () => {
    const sheets = groupInvoicesByMonth([
      { date: 'not-a-date', ref: 'No date' },
      { date: '2025-13-01', ref: 'Invalid month' },
      { date: '2025-02-01', ref: 'February' },
    ])

    expect(sheets).toHaveLength(13)
    expect(sheets[1]).toEqual({
      name: 'Fevereiro 2025',
      invoices: [{ date: '2025-02-01', ref: 'February' }],
    })
    expect(sheets[12]).toEqual({
      name: 'Sem data',
      invoices: [
        { date: 'not-a-date', ref: 'No date' },
        { date: '2025-13-01', ref: 'Invalid month' },
      ],
    })
  })
})
