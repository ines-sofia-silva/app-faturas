import { type ChangeEvent, type FormEvent, useMemo, useRef, useState } from 'react'
import './App.css'

type InvoiceStatus = 'Pendente' | 'Paga' | 'Em revisão' | 'Duplicada'

type Invoice = {
  id: string
  ref: string
  supplier: string
  date: string
  status: InvoiceStatus
  amount: number
}

type Activity = {
  id: string
  message: string
  timestamp: string
}

type InvoiceFormState = {
  ref: string
  supplier: string
  date: string
  status: InvoiceStatus
  amount: string
}

const initialInvoices: Invoice[] = [
  { id: 'inv-1', ref: 'FT-2025-0142', supplier: 'Lojas do Vale', date: '2025-06-12', status: 'Pendente', amount: 1280 },
  { id: 'inv-2', ref: 'FT-2025-0140', supplier: 'NorteTech', date: '2025-06-10', status: 'Paga', amount: 890.5 },
  { id: 'inv-3', ref: 'FT-2025-0138', supplier: 'AquaPro', date: '2025-06-08', status: 'Em revisão', amount: 640.2 },
  { id: 'inv-4', ref: 'FT-2025-0136', supplier: 'MobiForm', date: '2025-06-05', status: 'Duplicada', amount: 430 },
]

const initialActivities: Activity[] = [
  { id: 'act-1', message: 'Fatura FT-2025-0142 marcada como pendente', timestamp: 'Hoje, 09:30' },
  { id: 'act-2', message: 'Nova fatura FT-2025-0140 sincronizada', timestamp: 'Ontem, 17:10' },
  { id: 'act-3', message: 'Duplicado detectado em MobiForm', timestamp: 'Ontem, 12:45' },
]

const defaultFormState: InvoiceFormState = {
  ref: '',
  supplier: '',
  date: new Date().toISOString().slice(0, 10),
  status: 'Pendente',
  amount: '',
}

const statusOptions: InvoiceStatus[] = ['Pendente', 'Paga', 'Em revisão', 'Duplicada']
const allStatusFilters = ['Todas', ...statusOptions] as const

type StatusFilter = typeof allStatusFilters[number]
type SortKey = 'date' | 'ref' | 'amount' | 'supplier'
type SortDirection = 'asc' | 'desc'

const formatCurrency = (amount: number) =>
  new Intl.NumberFormat('pt-PT', {
    style: 'currency',
    currency: 'EUR',
    minimumFractionDigits: 2,
  }).format(amount)

const formatDate = (value: string) =>
  new Date(`${value}T00:00:00`).toLocaleDateString('pt-PT', {
    day: '2-digit',
    month: 'short',
    year: 'numeric',
  })

const getStatusClassName = (status: InvoiceStatus) =>
  status.toLowerCase().replace(/\s+/g, '-')

const buildSummaryCards = (invoices: Invoice[]) => {
  const totalAmount = invoices.reduce((total, invoice) => total + invoice.amount, 0)
  const pendingCount = invoices.filter((invoice) => invoice.status === 'Pendente').length
  const paidCount = invoices.filter((invoice) => invoice.status === 'Paga').length
  const duplicateCount = invoices.filter((invoice) => invoice.status === 'Duplicada').length

  return [
    {
      label: 'Total emitidas',
      value: String(invoices.length),
      change: invoices.length ? `${formatCurrency(totalAmount)} em valor` : 'Sem registos',
    },
    {
      label: 'Pendentes',
      value: String(pendingCount),
      change: pendingCount ? `${pendingCount} a validar` : 'Tudo em dia',
    },
    {
      label: 'Pagas',
      value: String(paidCount),
      change: paidCount
        ? `${Math.round((paidCount / Math.max(invoices.length, 1)) * 100)}% do total`
        : 'Ainda sem pagamentos',
    },
    {
      label: 'Duplicadas',
      value: String(duplicateCount),
      change: duplicateCount ? `${duplicateCount} precisam revisão` : 'Nenhuma duplicada',
    },
  ]
}

function App() {
  const [invoices, setInvoices] = useState<Invoice[]>(initialInvoices)
  const [formState, setFormState] = useState<InvoiceFormState>(defaultFormState)
  const [duplicateWarning, setDuplicateWarning] = useState('')
  const [searchTerm, setSearchTerm] = useState('')
  const [statusFilter, setStatusFilter] = useState<StatusFilter>('Todas')
  const [sortKey, setSortKey] = useState<SortKey>('date')
  const [sortDirection, setSortDirection] = useState<SortDirection>('desc')
  const [selectedInvoiceId, setSelectedInvoiceId] = useState<string>(initialInvoices[0]?.id ?? '')
  const [activities, setActivities] = useState<Activity[]>(initialActivities)
  const formRef = useRef<HTMLFormElement | null>(null)

  const summaryCards = useMemo(() => buildSummaryCards(invoices), [invoices])
  const selectedInvoice = useMemo(
    () => invoices.find((invoice) => invoice.id === selectedInvoiceId) ?? invoices[0] ?? null,
    [invoices, selectedInvoiceId],
  )
  const visibleInvoices = useMemo(() => {
    const normalizedSearch = searchTerm.trim().toLowerCase()

    const filtered = invoices.filter((invoice) => {
      const matchesSearch =
        normalizedSearch.length === 0 ||
        invoice.ref.toLowerCase().includes(normalizedSearch) ||
        invoice.supplier.toLowerCase().includes(normalizedSearch)

      const matchesStatus = statusFilter === 'Todas' || invoice.status === statusFilter

      return matchesSearch && matchesStatus
    })

    return [...filtered].sort((left, right) => {
      const direction = sortDirection === 'asc' ? 1 : -1

      switch (sortKey) {
        case 'ref':
          return left.ref.localeCompare(right.ref) * direction
        case 'amount':
          return (left.amount - right.amount) * direction
        case 'supplier':
          return left.supplier.localeCompare(right.supplier) * direction
        case 'date':
        default:
          return (new Date(left.date).getTime() - new Date(right.date).getTime()) * direction
      }
    })
  }, [invoices, searchTerm, statusFilter, sortKey, sortDirection])
  const paidValue = useMemo(
    () => invoices.filter((invoice) => invoice.status === 'Paga').reduce((total, invoice) => total + invoice.amount, 0),
    [invoices],
  )
  const pendingValue = useMemo(
    () => invoices.filter((invoice) => invoice.status === 'Pendente').reduce((total, invoice) => total + invoice.amount, 0),
    [invoices],
  )
  const paymentQueue = useMemo(
    () => invoices.filter((invoice) => invoice.status !== 'Paga').slice(0, 3),
    [invoices],
  )
  const supplierSuggestions = useMemo(() => {
    const uniqueSuppliers = [...new Set(invoices.map((invoice) => invoice.supplier))]
    const typedValue = formState.supplier.trim().toLowerCase()

    if (!typedValue) {
      return uniqueSuppliers.slice(0, 5)
    }

    return uniqueSuppliers.filter((supplier) => supplier.toLowerCase().includes(typedValue)).slice(0, 5)
  }, [formState.supplier, invoices])

  const handleFieldChange = (event: ChangeEvent<HTMLInputElement | HTMLSelectElement>) => {
    const { name, value } = event.target

    setFormState((current) => ({
      ...current,
      [name]: value,
    }))

    if (duplicateWarning) {
      setDuplicateWarning('')
    }
  }

  const handleSubmit = (event: FormEvent<HTMLFormElement>) => {
    event.preventDefault()

    const trimmedRef = formState.ref.trim()
    const trimmedSupplier = formState.supplier.trim()
    const amount = Number(formState.amount)

    if (!trimmedRef || !trimmedSupplier || !formState.date || Number.isNaN(amount) || amount <= 0) {
      return
    }

    const duplicateMatch = invoices.find((invoice) => {
      const sameReference = invoice.ref.toLowerCase() === trimmedRef.toLowerCase()
      const sameSupplierAndDate = invoice.supplier.toLowerCase() === trimmedSupplier.toLowerCase() && invoice.date === formState.date
      const sameAmount = Math.abs(invoice.amount - amount) < 0.01

      return sameReference || (sameSupplierAndDate && sameAmount)
    })

    const nextStatus: InvoiceStatus = duplicateMatch ? 'Duplicada' : formState.status

    if (duplicateMatch) {
      setDuplicateWarning(
        `Fatura duplicada: já existe uma referência ou registo com o mesmo fornecedor, data e valor.`,
      )
    } else {
      setDuplicateWarning('')
    }

    const newInvoice: Invoice = {
      id: globalThis.crypto?.randomUUID?.() ?? `INV-${Date.now()}`,
      ref: trimmedRef,
      supplier: trimmedSupplier,
      date: formState.date,
      status: nextStatus,
      amount,
    }

    setInvoices((current) => [newInvoice, ...current])
    setFormState(defaultFormState)
  }

  const handleStatusChange = (id: string, nextStatus: InvoiceStatus) => {
    setInvoices((current) =>
      current.map((invoice) =>
        invoice.id === id
          ? {
              ...invoice,
              status: nextStatus,
            }
          : invoice,
      ),
    )

    const updatedInvoice = invoices.find((invoice) => invoice.id === id)

    if (updatedInvoice) {
      setActivities((current) => [
        {
          id: `act-${Date.now()}`,
          message: `Fatura ${updatedInvoice.ref} marcada como ${nextStatus.toLowerCase()}`,
          timestamp: 'Agora',
        },
        ...current,
      ])
    }
  }

  const handleDeleteInvoice = (id: string) => {
    const invoiceToDelete = invoices.find((invoice) => invoice.id === id)

    if (!invoiceToDelete) {
      return
    }

    const confirmed = window.confirm(`Tem a certeza que deseja remover a fatura ${invoiceToDelete.ref}?`)

    if (!confirmed) {
      return
    }

    setInvoices((current) => {
      const filtered = current.filter((invoice) => invoice.id !== id)

      if (selectedInvoiceId === id) {
        setSelectedInvoiceId(filtered[0]?.id ?? '')
      }

      return filtered
    })
  }

  const handleSort = (nextSortKey: SortKey) => {
    setSortKey((currentKey) => {
      if (currentKey === nextSortKey) {
        setSortDirection((currentDirection) => (currentDirection === 'asc' ? 'desc' : 'asc'))
        return currentKey
      }

      setSortDirection('desc')
      return nextSortKey
    })
  }

  const handleExport = () => {
    const payload = JSON.stringify(invoices, null, 2)
    const blob = new Blob([payload], { type: 'application/json' })
    const url = URL.createObjectURL(blob)
    const link = document.createElement('a')

    link.href = url
    link.download = 'faturas.json'
    document.body.appendChild(link)
    link.click()
    link.remove()
    URL.revokeObjectURL(url)
  }

  return (
    <div className="app-shell">
      <aside className="sidebar">
        <div className="brand-block">
          <div className="brand-mark">F</div>
          <div>
            <p className="eyebrow">Gestão</p>
            <h1>Faturas+</h1>
          </div>
        </div>

        <nav className="nav" aria-label="Navegação principal">
          <button type="button" className="nav-item active">Dashboard</button>
          <button type="button" className="nav-item">Faturas</button>
          <button type="button" className="nav-item">Fornecedores</button>
          <button type="button" className="nav-item">Pagamentos</button>
          <button type="button" className="nav-item">Relatórios</button>
        </nav>

        <div className="sidebar-card">
          <p className="card-label">Status</p>
          <strong>Operação normal</strong>
          <span>Sincronização Google Drive ativa</span>
        </div>
      </aside>

      <main className="main-panel">
        <header className="topbar">
          <div>
            <p className="eyebrow">Visão geral</p>
            <h2>Controlo de faturação</h2>
          </div>

          <div className="topbar-actions">
            <button type="button" className="secondary-button" onClick={handleExport}>
              Exportar
            </button>
            <button
              type="button"
              className="primary-button"
              onClick={() => formRef.current?.scrollIntoView({ behavior: 'smooth', block: 'start' })}
            >
              Nova fatura
            </button>
          </div>
        </header>

        <section className="summary-grid" aria-label="Resumo financeiro">
          {summaryCards.map((card) => (
            <article key={card.label} className="summary-card">
              <span>{card.label}</span>
              <strong>{card.value}</strong>
              <small>{card.change}</small>
            </article>
          ))}
        </section>

        <section className="content-grid">
          <article className="panel panel-large">
            <div className="panel-header">
              <div>
                <p className="eyebrow">Últimas entradas</p>
                <h3>Faturas recentes</h3>
              </div>
              <button type="button" className="link-button">Ver todas</button>
            </div>

            <div className="table-toolbar">
              <label className="search-field">
                <span className="sr-only">Pesquisar</span>
                <input
                  type="search"
                  value={searchTerm}
                  onChange={(event) => setSearchTerm(event.target.value)}
                  placeholder="Pesquisar por referência ou fornecedor"
                />
              </label>

              <div className="filter-pills" aria-label="Filtrar por status">
                {allStatusFilters.map((filter) => (
                  <button
                    key={filter}
                    type="button"
                    className={filter === statusFilter ? 'filter-pill active' : 'filter-pill'}
                    onClick={() => setStatusFilter(filter)}
                  >
                    {filter}
                  </button>
                ))}
              </div>
            </div>

            <table>
              <thead>
                <tr>
                  <th>
                    <button type="button" className="sort-button" onClick={() => handleSort('ref')}>
                      Referência
                    </button>
                  </th>
                  <th>
                    <button type="button" className="sort-button" onClick={() => handleSort('supplier')}>
                      Fornecedor
                    </button>
                  </th>
                  <th>
                    <button type="button" className="sort-button" onClick={() => handleSort('date')}>
                      Data
                    </button>
                  </th>
                  <th>Status</th>
                  <th>
                    <button type="button" className="sort-button" onClick={() => handleSort('amount')}>
                      Total
                    </button>
                  </th>
                </tr>
              </thead>
              <tbody>
                {visibleInvoices.length === 0 ? (
                  <tr>
                    <td colSpan={5} className="empty-state">
                      Nenhuma fatura encontrada com estes critérios.
                    </td>
                  </tr>
                ) : (
                  visibleInvoices.map((invoice) => (
                    <tr
                      key={invoice.id}
                      className={selectedInvoice?.id === invoice.id ? 'selected-row' : ''}
                      onClick={() => setSelectedInvoiceId(invoice.id)}
                    >
                      <td>{invoice.ref}</td>
                      <td>{invoice.supplier}</td>
                      <td>{formatDate(invoice.date)}</td>
                      <td>
                        <select
                          className="status-select"
                          value={invoice.status}
                          onChange={(event) => handleStatusChange(invoice.id, event.target.value as InvoiceStatus)}
                          aria-label={`Alterar status da fatura ${invoice.ref}`}
                        >
                          {statusOptions.map((status) => (
                            <option key={status} value={status}>
                              {status}
                            </option>
                          ))}
                        </select>
                        <span className={`status-badge ${getStatusClassName(invoice.status)}`}>
                          {invoice.status}
                        </span>
                      </td>
                      <td>
                        <div className="amount-actions">
                          <span>{formatCurrency(invoice.amount)}</span>
                          <button
                            type="button"
                            className="delete-button"
                            onClick={() => handleDeleteInvoice(invoice.id)}
                            aria-label={`Remover fatura ${invoice.ref}`}
                          >
                            ×
                          </button>
                        </div>
                      </td>
                    </tr>
                  ))
                )}
              </tbody>
            </table>
          </article>

          <article className="panel panel-side">
            <div className="panel-header compact">
              <div>
                <p className="eyebrow">Ações rápidas</p>
                <h3>Nova fatura</h3>
              </div>
            </div>

            <form ref={formRef} className="invoice-form" onSubmit={handleSubmit}>
              <div className="field-grid">
                <label className="field">
                  <span>Referência</span>
                  <input
                    name="ref"
                    type="text"
                    value={formState.ref}
                    onChange={handleFieldChange}
                    placeholder="FT-2026-0001"
                  />
                </label>

                <label className="field">
                  <span>Fornecedor</span>
                  <input
                    name="supplier"
                    type="text"
                    value={formState.supplier}
                    onChange={handleFieldChange}
                    placeholder="Nome do fornecedor"
                  />
                  {supplierSuggestions.length > 0 && (
                    <div className="supplier-suggestions" aria-label="Fornecedores recentes">
                      {supplierSuggestions.map((supplier) => (
                        <button
                          key={supplier}
                          type="button"
                          className="suggestion-chip"
                          onClick={() => setFormState((current) => ({ ...current, supplier }))}
                        >
                          {supplier}
                        </button>
                      ))}
                    </div>
                  )}
                </label>

                <label className="field">
                  <span>Data</span>
                  <input name="date" type="date" value={formState.date} onChange={handleFieldChange} />
                </label>

                <label className="field">
                  <span>Status</span>
                  <select name="status" value={formState.status} onChange={handleFieldChange}>
                    {statusOptions.map((status) => (
                      <option key={status} value={status}>
                        {status}
                      </option>
                    ))}
                  </select>
                </label>

                <label className="field">
                  <span>Valor</span>
                  <input
                    name="amount"
                    type="number"
                    min="0.01"
                    step="0.01"
                    value={formState.amount}
                    onChange={handleFieldChange}
                    placeholder="0.00"
                  />
                </label>
              </div>

              {duplicateWarning && <div className="warning-banner">{duplicateWarning}</div>}

              <div className="form-actions">
                <button type="submit" className="primary-button full-width">
                  Guardar fatura
                </button>
              </div>
            </form>

            <div className="detail-panel">
              <div className="panel-header compact">
                <div>
                  <p className="eyebrow">Detalhe</p>
                  <h3>Fatura selecionada</h3>
                </div>
              </div>

              {selectedInvoice ? (
                <>
                  <div className="detail-summary">
                    <strong>{selectedInvoice.ref}</strong>
                    <span>{selectedInvoice.supplier}</span>
                  </div>

                  <dl className="detail-list">
                    <div>
                      <dt>Data</dt>
                      <dd>{formatDate(selectedInvoice.date)}</dd>
                    </div>
                    <div>
                      <dt>Status</dt>
                      <dd>{selectedInvoice.status}</dd>
                    </div>
                    <div>
                      <dt>Valor</dt>
                      <dd>{formatCurrency(selectedInvoice.amount)}</dd>
                    </div>
                  </dl>

                  <div className="detail-actions">
                    <button
                      type="button"
                      className="secondary-button small-button"
                      onClick={() => handleStatusChange(selectedInvoice.id, 'Paga')}
                    >
                      Marcar paga
                    </button>
                    <button
                      type="button"
                      className="secondary-button small-button"
                      onClick={() => handleStatusChange(selectedInvoice.id, 'Pendente')}
                    >
                      Marcar pendente
                    </button>
                  </div>
                </>
              ) : (
                <p className="empty-payment-list">Sem fatura selecionada.</p>
              )}
            </div>

            <div className="payment-panel">
              <div className="payment-summary">
                <div>
                  <span>Pagamentos</span>
                  <strong>{formatCurrency(paidValue)}</strong>
                </div>
                <div>
                  <span>Pendentes</span>
                  <strong>{formatCurrency(pendingValue)}</strong>
                </div>
              </div>

              <div className="payment-list">
                <p className="card-label">Próximas ações</p>
                {paymentQueue.length === 0 ? (
                  <p className="empty-payment-list">Sem pendências neste momento.</p>
                ) : (
                  paymentQueue.map((invoice) => (
                    <div key={invoice.id} className="payment-item">
                      <div>
                        <strong>{invoice.supplier}</strong>
                        <small>{invoice.ref}</small>
                      </div>
                      <span>{formatCurrency(invoice.amount)}</span>
                    </div>
                  ))
                )}
              </div>
            </div>

            <div className="activity-panel">
              <div className="panel-header compact">
                <div>
                  <p className="eyebrow">Histórico</p>
                  <h3>Atividade recente</h3>
                </div>
              </div>

              <ul className="activity-list">
                {activities.map((activity) => (
                  <li key={activity.id}>
                    <span className="activity-dot" />
                    <div>
                      <strong>{activity.message}</strong>
                      <small>{activity.timestamp}</small>
                    </div>
                  </li>
                ))}
              </ul>
            </div>

            <ul className="task-list">
              <li>
                <span className="task-dot green" />
                Validar faturas pendentes
              </li>
              <li>
                <span className="task-dot amber" />
                Confirmar pagamentos programados
              </li>
              <li>
                <span className="task-dot red" />
                Revisar duplicados encontrados
              </li>
            </ul>
          </article>
        </section>
      </main>
    </div>
  )
}

export default App
