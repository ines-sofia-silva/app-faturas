export type InvoiceQrFields = {
  date?: string
  amount?: number
  nif?: string
  documentType?: string
  documentNumber?: string
  atcud?: string
  iva?: number
  base?: number
  raw: Record<string, string>
}

export type InvoiceQrResult = {
  fields: InvoiceQrFields
  errors: string[]
  warnings: string[]
}

export const hasRequiredInvoiceDetails = (
  fields: Pick<InvoiceQrFields, 'nif' | 'documentNumber' | 'date'>,
) =>
  /^\d{9}$/.test(String(fields.nif ?? '').replace(/\D/g, '')) &&
  Boolean(fields.documentNumber?.trim()) &&
  Boolean(fields.date)

const normalizeKey = (key: string) => key.trim().toUpperCase()

const toNumber = (value: string) => {
  const sanitized = value.replace(/[^0-9,.-]/g, '')
  if (!sanitized) {
    return null
  }

  const normalized = sanitized.includes(',') && sanitized.includes('.')
    ? sanitized.replace(/\./g, '').replace(',', '.')
    : sanitized.replace(',', '.')

  if (!normalized || Number.isNaN(Number(normalized))) {
    return null
  }

  return Number(normalized)
}

const toIsoDate = (value: string) => {
  const trimmed = value.trim()

  if (!trimmed) {
    return ''
  }

  const compactMatch = trimmed.match(/^\d{8}$/)
  if (compactMatch) {
    const year = Number(trimmed.slice(0, 4))
    const month = Number(trimmed.slice(4, 6))
    const day = Number(trimmed.slice(6, 8))

    if (!day || !month || !year) {
      return ''
    }

    const normalizedDate = new Date(Date.UTC(year, month - 1, day))
    if (
      Number.isNaN(normalizedDate.getTime()) ||
      normalizedDate.getUTCFullYear() !== year ||
      normalizedDate.getUTCMonth() !== month - 1 ||
      normalizedDate.getUTCDate() !== day
    ) {
      return ''
    }

    return normalizedDate.toISOString().slice(0, 10)
  }

  const match = trimmed.match(/^\d{4}-\d{2}-\d{2}$/)
  if (match) {
    return trimmed
  }

  const euMatch = trimmed.match(/^\d{1,2}[/-]\d{1,2}[/-]\d{2,4}$/)
  if (!euMatch) {
    return ''
  }

  const parts = trimmed.replace(/\//g, '-').split('-')
  const [first, second, third] = parts

  const day = Number(first)
  const month = Number(second)
  const year = Number(third.length === 2 ? `20${third}` : third)

  if (!day || !month || !year) {
    return ''
  }

  const normalizedDate = new Date(Date.UTC(year, month - 1, day))
  if (
    Number.isNaN(normalizedDate.getTime()) ||
    normalizedDate.getUTCFullYear() !== year ||
    normalizedDate.getUTCMonth() !== month - 1 ||
    normalizedDate.getUTCDate() !== day
  ) {
    return ''
  }

  return normalizedDate.toISOString().slice(0, 10)
}

const parseBaseCandidates = (raw: Record<string, string>) => {
  const knownBaseKeys = ['B', 'BASE', 'BASES', 'I3']
  const candidates: number[] = []

  for (const [key, value] of Object.entries(raw)) {
    const normalizedKey = normalizeKey(key)

    if (raw['I3'] && (normalizedKey === 'B' || normalizedKey === 'BASE' || normalizedKey === 'BASES')) {
      continue
    }

    if (knownBaseKeys.includes(normalizedKey) || normalizedKey.startsWith('BASE')) {
      const number = toNumber(value)
      if (number !== null) {
        candidates.push(number)
      }
    }
  }

  return candidates
}

export const parseInvoiceQr = (qrText: string): InvoiceQrResult => {
  const raw: Record<string, string> = {}
  const errors: string[] = []
  const warnings: string[] = []

  for (const part of qrText.split('*')) {
    const normalizedPart = part.trim()
    if (!normalizedPart || !normalizedPart.includes(':')) {
      continue
    }

    const separatorIndex = normalizedPart.indexOf(':')
    const key = normalizeKey(normalizedPart.slice(0, separatorIndex))
    const value = normalizedPart.slice(separatorIndex + 1).trim()

    if (!key || !value) {
      continue
    }

    raw[key] = value
  }

  const dateRaw = raw['F'] ?? raw['DATA'] ?? ''
  const date = toIsoDate(dateRaw)
  const amountRaw = raw['O'] ?? raw['VALOR'] ?? ''
  const amount = amountRaw ? toNumber(amountRaw) : null
  const nif = raw['A'] ?? raw['NIF'] ?? ''
  const documentType = raw['D'] ?? raw['TIPO'] ?? ''
  const documentNumber = raw['G'] ?? raw['NUMERO'] ?? ''
  const atcud = raw['H'] ?? raw['ATCUD'] ?? ''

  const iva = raw['N'] ?? raw['IVA'] ?? raw['I4'] ?? ''
  const ivaNumeric = iva ? toNumber(iva) : null

  const altBase = raw['I3'] ?? ''
  const baseCandidates = parseBaseCandidates(raw)
  const baseFromCandidates = baseCandidates.length > 0 ? baseCandidates.reduce((total, value) => total + value, 0) : null
  const base = altBase ? toNumber(altBase) ?? baseFromCandidates : baseFromCandidates

  if (!date) {
    errors.push('Data inválida ou ausente.')
  }

  if (amount === null || amount <= 0) {
    errors.push('Valor do documento inválido.')
  }

  if (!nif || !/^\d{9}$/.test(String(nif).replace(/\s+/g, ''))) {
    errors.push('NIF do emitente inválido ou ausente.')
  }

  if (!documentType) {
    errors.push('Tipo de documento ausente.')
  }

  if (!documentNumber) {
    errors.push('Número do documento ausente.')
  }

  if (!atcud) {
    errors.push('ATCUD ausente.')
  }

  if (ivaNumeric === null || ivaNumeric < 0) {
    errors.push('IVA ausente ou inválido.')
  }

  if (base === null || base <= 0) {
    errors.push('Base tributável ausente ou inválida.')
  }

  if (amount !== null && base !== null && ivaNumeric !== null) {
    const expectedTotal = base + ivaNumeric
    if (Math.abs(amount - expectedTotal) > 0.05) {
      warnings.push('O valor do documento não corresponde, aproximadamente, à soma da base com o IVA.')
    }
  }

  return {
    fields: {
      date: date || undefined,
      amount: amount ?? undefined,
      nif: nif || undefined,
      documentType: documentType || undefined,
      documentNumber: documentNumber || undefined,
      atcud: atcud || undefined,
      iva: ivaNumeric ?? undefined,
      base: base ?? undefined,
      raw,
    },
    errors,
    warnings,
  }
}

export const selectBestInvoiceQr = (qrTexts: string[]) => {
  let bestQrText: string | undefined
  let bestScore = -1

  for (const qrText of qrTexts) {
    const fields = parseInvoiceQr(qrText).fields
    if (hasRequiredInvoiceDetails(fields)) return qrText

    const score = [
      /^\d{9}$/.test(String(fields.nif ?? '').replace(/\D/g, '')),
      Boolean(fields.documentNumber?.trim()),
      Boolean(fields.date),
    ].filter(Boolean).length

    if (score > bestScore) {
      bestQrText = qrText
      bestScore = score
    }
  }

  return bestQrText
}

export const selectInvoiceQrCandidates = (qrTexts: string[]) => {
  const validCandidates = qrTexts.filter((qrText) =>
    hasRequiredInvoiceDetails(parseInvoiceQr(qrText).fields),
  )

  if (validCandidates.length) return validCandidates

  const bestCandidate = selectBestInvoiceQr(qrTexts)
  return bestCandidate ? [bestCandidate] : []
}
