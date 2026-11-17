type InvoiceLike = {
  ref?: string | null
  supplier?: string | null
  date?: string | null
  amount?: number | string | null
}

const normalizeText = (value?: string | null) => value?.trim().toLowerCase() ?? ''

export const findDuplicateInvoice = (invoices: InvoiceLike[], candidate: InvoiceLike) => {
  const candidateRef = normalizeText(candidate.ref)
  const candidateSupplier = normalizeText(candidate.supplier)
  const candidateAmount = Number(candidate.amount ?? 0)
  const candidateDate = candidate.date ?? ''

  return invoices.find((invoice) => {
    const sameReference = candidateRef.length > 0 && normalizeText(invoice.ref) === candidateRef

    const sameSupplier = candidateSupplier.length > 0 && normalizeText(invoice.supplier) === candidateSupplier
    const sameDate = candidateDate.length > 0 && invoice.date === candidateDate
    const sameAmount =
      Number.isFinite(candidateAmount) &&
      Number.isFinite(Number(invoice.amount ?? 0)) &&
      Math.abs(Number(invoice.amount ?? 0) - candidateAmount) < 0.01

    return sameReference || (sameSupplier && sameDate && sameAmount)
  })
}
