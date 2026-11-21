const monthNames = Array.from({ length: 12 }, (_, index) =>
  new Intl.DateTimeFormat('pt-PT', { month: 'long', timeZone: 'UTC' }).format(new Date(Date.UTC(2020, index, 1))),
)

export const invoiceMonthSheetNames = monthNames.map((monthName) =>
  `${monthName[0].toLocaleUpperCase('pt-PT')}${monthName.slice(1)}`,
)

export const getInvoiceMonthSheetName = (date: string) => {
  const dateParts = date.match(/^(\d{4})-(\d{2})-\d{2}$/)
  const month = dateParts ? Number(dateParts[2]) : NaN

  if (!Number.isInteger(month) || month < 1 || month > 12) return undefined
  return invoiceMonthSheetNames[month - 1]
}

export const getInvoiceMonthSheetNameFromValue = (value: unknown) => {
  let date: string | undefined

  if (typeof value === 'number' && Number.isFinite(value)) {
    const milliseconds = Date.UTC(1899, 11, 30) + Math.floor(value) * 86_400_000
    const dateValue = new Date(milliseconds)
    if (!Number.isNaN(dateValue.getTime())) date = dateValue.toISOString().slice(0, 10)
  } else if (typeof value === 'string') {
    const isoDate = value.match(/^(\d{4}-\d{2}-\d{2})/)
    const portugueseDate = value.match(/^(\d{1,2})[/-](\d{1,2})[/-](\d{4})$/)
    date = isoDate?.[1] ?? (
      portugueseDate
        ? `${portugueseDate[3]}-${portugueseDate[2].padStart(2, '0')}-${portugueseDate[1].padStart(2, '0')}`
        : undefined
    )
  }

  return date ? getInvoiceMonthSheetName(date) : undefined
}

export const groupInvoicesByMonth = <T extends { date: string }>(
  invoices: T[],
  fallbackYear = new Date().getFullYear(),
) => {
  const groupedInvoices = new Map<string, T[]>()
  const years = new Set<number>()
  const invoicesWithoutDate: T[] = []

  for (const invoice of invoices) {
    const dateParts = invoice.date.match(/^(\d{4})-(\d{2})-\d{2}$/)
    const year = dateParts ? Number(dateParts[1]) : NaN
    const month = dateParts ? Number(dateParts[2]) : NaN

    if (!Number.isInteger(year) || !Number.isInteger(month) || month < 1 || month > 12) {
      invoicesWithoutDate.push(invoice)
      continue
    }

    years.add(year)
    const key = `${year}-${String(month).padStart(2, '0')}`
    groupedInvoices.set(key, [...(groupedInvoices.get(key) ?? []), invoice])
  }

  if (years.size === 0) years.add(fallbackYear)

  const sheets = [...years]
    .sort((left, right) => left - right)
    .flatMap((year) =>
      invoiceMonthSheetNames.map((monthName, index) => {
        const monthNumber = String(index + 1).padStart(2, '0')
        return {
          name: `${monthName} ${year}`,
          invoices: groupedInvoices.get(`${year}-${monthNumber}`) ?? [],
        }
      }),
    )

  if (invoicesWithoutDate.length > 0) {
    sheets.push({ name: 'Sem data', invoices: invoicesWithoutDate })
  }

  return sheets
}
