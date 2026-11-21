const monthNames = Array.from({ length: 12 }, (_, index) =>
  new Intl.DateTimeFormat('pt-PT', { month: 'long', timeZone: 'UTC' }).format(new Date(Date.UTC(2020, index, 1))),
)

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
      monthNames.map((monthName, index) => {
        const monthNumber = String(index + 1).padStart(2, '0')
        return {
          name: `${monthName[0].toLocaleUpperCase('pt-PT')}${monthName.slice(1)} ${year}`,
          invoices: groupedInvoices.get(`${year}-${monthNumber}`) ?? [],
        }
      }),
    )

  if (invoicesWithoutDate.length > 0) {
    sheets.push({ name: 'Sem data', invoices: invoicesWithoutDate })
  }

  return sheets
}
