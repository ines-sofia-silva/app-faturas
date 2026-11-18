import { type ChangeEvent, type FormEvent, useEffect, useMemo, useRef, useState } from 'react'
import { BrowserQRCodeReader } from '@zxing/browser'
import * as pdfjsLib from 'pdfjs-dist'

import { findDuplicateInvoice } from './lib/invoiceDuplicates'
import { parseInvoiceQr } from './lib/invoiceQr'
import { useGoogleAuth } from './lib/googleAuth'
import './App.css'

pdfjsLib.GlobalWorkerOptions.workerSrc = new URL('pdfjs-dist/build/pdf.worker.min.mjs', import.meta.url).toString()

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
  nif: string
  documentType: string
  documentNumber: string
  atcud: string
  base: string
  iva: string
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
  nif: '',
  documentType: '',
  documentNumber: '',
  atcud: '',
  base: '',
  iva: '',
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
  const { user, error: authError, signIn, signOut } = useGoogleAuth()

  const [invoices, setInvoices] = useState<Invoice[]>(initialInvoices)
  const [formState, setFormState] = useState<InvoiceFormState>(defaultFormState)
  const [duplicateWarning, setDuplicateWarning] = useState('')
  const [qrValidation, setQrValidation] = useState<{ errors: string[]; warnings: string[] }>({ errors: [], warnings: [] })
  const [isScannerOpen, setIsScannerOpen] = useState(false)
  const [showManualEntry, setShowManualEntry] = useState(false)
  const [cameraError, setCameraError] = useState('')
  const [searchTerm, setSearchTerm] = useState('')
  const [statusFilter, setStatusFilter] = useState<StatusFilter>('Todas')
  const [sortKey, setSortKey] = useState<SortKey>('date')
  const [sortDirection, setSortDirection] = useState<SortDirection>('desc')
  const [selectedInvoiceId, setSelectedInvoiceId] = useState<string>(initialInvoices[0]?.id ?? '')
  const [activities, setActivities] = useState<Activity[]>(initialActivities)
  const formRef = useRef<HTMLFormElement | null>(null)
  const videoRef = useRef<HTMLVideoElement | null>(null)
  const fileInputRef = useRef<HTMLInputElement | null>(null)
  const cameraControlsRef = useRef<{ stop: () => void } | null>(null)
  const googleButtonRef = useRef<HTMLDivElement | null>(null)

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

  const applyQrText = (nextQrText: string) => {
    const result = parseInvoiceQr(nextQrText)

    setQrValidation({ errors: result.errors, warnings: result.warnings })

    const hasAnyParsedValue = Boolean(
      result.fields.date ||
      result.fields.amount !== undefined ||
      result.fields.nif ||
      result.fields.documentType ||
      result.fields.documentNumber,
    )

    if (!hasAnyParsedValue) {
      return
    }

    const amount = result.fields.amount ?? (Number(formState.amount) || 0)
    const date = result.fields.date || formState.date
    const ref = result.fields.documentNumber || formState.documentNumber || formState.ref || 'Sem referência'
    const supplier = formState.supplier.trim() || 'Fornecedor a confirmar'

    setInvoices((current) => {
      const duplicateMatch = findDuplicateInvoice(current, { ref, supplier, date, amount })
      const nextStatus: InvoiceStatus = duplicateMatch ? 'Duplicada' : 'Pendente'

      const newInvoice: Invoice = {
        id: globalThis.crypto?.randomUUID?.() ?? `INV-${Date.now()}`,
        ref,
        supplier,
        date,
        status: nextStatus,
        amount,
      }

      if (duplicateMatch) {
        setDuplicateWarning(
          `Fatura duplicada: já existe uma referência ou registo com o mesmo fornecedor, data e valor.`,
        )
      }

      setSelectedInvoiceId(newInvoice.id)
      setActivities((activitiesCurrent) => [
        {
          id: `act-${Date.now()}`,
          message: `Nova fatura lida por QR: ${ref}`,
          timestamp: 'Agora',
        },
        ...activitiesCurrent,
      ])

      return [newInvoice, ...current]
    })

    setFormState((current) => ({
      ...current,
      date: result.fields.date || current.date,
      amount: result.fields.amount !== undefined ? String(result.fields.amount) : current.amount,
      nif: result.fields.nif || current.nif,
      documentType: result.fields.documentType || current.documentType,
      documentNumber: result.fields.documentNumber || current.documentNumber,
      atcud: result.fields.atcud || current.atcud,
      base: result.fields.base !== undefined ? String(result.fields.base) : current.base,
      iva: result.fields.iva !== undefined ? String(result.fields.iva) : current.iva,
      ref: result.fields.documentNumber || current.ref,
    }))
  }

  const stopCameraScanner = () => {
    cameraControlsRef.current?.stop()
    cameraControlsRef.current = null
    setIsScannerOpen(false)
  }

  const decodeQrFromPdf = async (file: File) => {
    const reader = new BrowserQRCodeReader()
    const pdf = await pdfjsLib.getDocument({ data: await file.arrayBuffer() }).promise

    for (let pageIndex = 1; pageIndex <= pdf.numPages; pageIndex += 1) {
      const page = await pdf.getPage(pageIndex)
      const viewport = page.getViewport({ scale: 1.8 })
      const canvas = document.createElement('canvas')
      const context = canvas.getContext('2d')

      if (!context) {
        continue
      }

      canvas.width = viewport.width
      canvas.height = viewport.height

      await page.render({ canvas, canvasContext: context, viewport }).promise

      try {
        const result = await reader.decodeFromCanvas(canvas)
        if (result) {
          applyQrText(result.getText())
          return
        }
      } catch {
        // continue scanning remaining PDF pages
      }
    }

    throw new Error('Nenhum QR válido encontrado no PDF.')
  }

  const handleCameraScan = async () => {
    if (!navigator.mediaDevices?.getUserMedia) {
      setCameraError('Este navegador não suporta a câmara. Usa uma imagem ou PDF em vez disso.')
      return
    }

    setCameraError('')

    try {
      const reader = new BrowserQRCodeReader()
      const videoElement = videoRef.current

      if (!videoElement) {
        return
      }

      let deviceId: string | undefined

      try {
        const devices = await (reader as any).listVideoInputDevices?.() ?? (reader as any).getVideoInputDevices?.()
        deviceId = devices?.[0]?.deviceId ?? undefined
      } catch {
        deviceId = undefined
      }

      setIsScannerOpen(true)

      const controls = await reader.decodeFromVideoDevice(deviceId, videoElement, (result) => {
        if (!result) {
          return
        }

        const text = result.getText()
        stopCameraScanner()
        applyQrText(text)
      })

      cameraControlsRef.current = controls
    } catch (error) {
      console.error(error)
      stopCameraScanner()
      setCameraError('Não foi possível abrir a câmara no momento. Verifica as permissões do browser ou usa uma imagem/PDF.')
    }
  }

  const handleImageUpload = async (event: ChangeEvent<HTMLInputElement>) => {
    const files = Array.from(event.target.files ?? [])

    if (!files.length) {
      return
    }

    try {
      const reader = new BrowserQRCodeReader()

      for (const file of files) {
        const isPdf = file.type === 'application/pdf' || file.name.toLowerCase().endsWith('.pdf')

        if (isPdf) {
          await decodeQrFromPdf(file)
        } else {
          const result = await reader.decodeFromImageUrl(URL.createObjectURL(file))
          applyQrText(result.getText())
        }
      }

      setCameraError('')
    } catch (error) {
      console.error(error)
      setCameraError('Não foi possível ler o QR de um ou mais ficheiros. Tenta outra imagem ou PDF.')
    }

    event.target.value = ''
  }

  useEffect(() => {
    if (user) return

    let intervalId: number | undefined

    const renderButton = () => {
      if (window.google?.accounts?.id && googleButtonRef.current) {
        signIn(googleButtonRef.current, true)
        if (intervalId !== undefined) window.clearInterval(intervalId)
      }
    }

    let script = document.querySelector<HTMLScriptElement>('script[data-google-identity]')

    if (!script) {
      script = document.createElement('script')
      script.src = 'https://accounts.google.com/gsi/client'
      script.async = true
      script.defer = true
      script.dataset.googleIdentity = 'true'
      document.head.appendChild(script)
    }

    script.addEventListener('load', renderButton, { once: true })
    intervalId = window.setInterval(renderButton, 250)
    renderButton()

    return () => {
      script?.removeEventListener('load', renderButton)
      if (intervalId !== undefined) window.clearInterval(intervalId)
    }
  }, [signIn, user])

  useEffect(() => {
    if (googleButtonRef.current && !user) {
      signIn(googleButtonRef.current)
    }
  }, [signIn, user])

  if (!user) {
    return (
      <main className="auth-page">
        <section className="auth-card" aria-labelledby="auth-title">
          <div className="brand-mark auth-logo">F</div>
          <p className="eyebrow">Gestão de faturação</p>
          <h1 id="auth-title">Faturas+</h1>
          <p>Inicia sessão para aceder às faturas da tua conta Google.</p>
          <div ref={googleButtonRef} className="google-button" />
          {authError && <p className="auth-error" role="alert">{authError}</p>}
        </section>
      </main>
    )
  }

  const handleSubmit = (event: FormEvent<HTMLFormElement>) => {
    event.preventDefault()

    const trimmedRef = formState.ref.trim()
    const trimmedSupplier = formState.supplier.trim()
    const amount = Number(formState.amount)

    if (!trimmedRef || !trimmedSupplier || !formState.date || Number.isNaN(amount) || amount <= 0) {
      return
    }

    const duplicateMatch = findDuplicateInvoice(invoices, {
      ref: trimmedRef,
      supplier: trimmedSupplier,
      date: formState.date,
      amount,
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

  const updateInvoiceField = (
    id: string,
    field: 'ref' | 'supplier' | 'date' | 'status' | 'amount',
    value: string | InvoiceStatus | number,
  ) => {
    setInvoices((current) =>
      current.map((invoice) => {
        if (invoice.id !== id) {
          return invoice
        }

        if (field === 'amount') {
          return {
            ...invoice,
            amount: Number(value) || 0,
          }
        }

        return {
          ...invoice,
          [field]: value,
        }
      }),
    )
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
          <p className="card-label">Conta Google</p>
          <strong>{user.name}</strong>
          <span>{user.email}</span>
          <button type="button" className="account-button" onClick={signOut}>Terminar sessão</button>
        </div>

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
                      className={[
                        selectedInvoice?.id === invoice.id ? 'selected-row' : '',
                        `status-row-${getStatusClassName(invoice.status)}`,
                      ]
                        .filter(Boolean)
                        .join(' ')}
                      onClick={() => setSelectedInvoiceId(invoice.id)}
                    >
                      <td>
                        <input
                          className="inline-edit-input"
                          type="text"
                          value={invoice.ref}
                          onClick={(event) => event.stopPropagation()}
                          onChange={(event) => updateInvoiceField(invoice.id, 'ref', event.target.value)}
                        />
                      </td>
                      <td>
                        <input
                          className="inline-edit-input"
                          type="text"
                          value={invoice.supplier}
                          onClick={(event) => event.stopPropagation()}
                          onChange={(event) => updateInvoiceField(invoice.id, 'supplier', event.target.value)}
                        />
                      </td>
                      <td>
                        <input
                          className="inline-edit-input"
                          type="date"
                          value={invoice.date}
                          onClick={(event) => event.stopPropagation()}
                          onChange={(event) => updateInvoiceField(invoice.id, 'date', event.target.value)}
                        />
                      </td>
                      <td>
                        <select
                          className="status-select"
                          value={invoice.status}
                          onClick={(event) => event.stopPropagation()}
                          onChange={(event) => {
                            const nextStatus = event.target.value as InvoiceStatus
                            updateInvoiceField(invoice.id, 'status', nextStatus)
                            handleStatusChange(invoice.id, nextStatus)
                          }}
                          aria-label={`Alterar status da fatura ${invoice.ref}`}
                        >
                          {statusOptions.map((status) => (
                            <option key={status} value={status}>
                              {status}
                            </option>
                          ))}
                        </select>
                      </td>
                      <td>
                        <div className="amount-actions">
                          <input
                            className="inline-edit-input amount-input"
                            type="number"
                            min="0.01"
                            step="0.01"
                            value={invoice.amount}
                            onClick={(event) => event.stopPropagation()}
                            onChange={(event) => updateInvoiceField(invoice.id, 'amount', Number(event.target.value))}
                          />
                          <button
                            type="button"
                            className="delete-button"
                            onClick={(event) => {
                              event.stopPropagation()
                              handleDeleteInvoice(invoice.id)
                            }}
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
                <div className="compact-actions">
                  <button type="button" className="secondary-button" onClick={handleCameraScan}>
                    Câmara
                  </button>
                  <button type="button" className="secondary-button" onClick={() => fileInputRef.current?.click()}>
                    Ficheiro
                  </button>
                  <button type="button" className="secondary-button" onClick={() => setShowManualEntry((current) => !current)}>
                    {showManualEntry ? 'Ocultar campos' : 'Inserir campos'}
                  </button>
                </div>

                <input
                  ref={fileInputRef}
                  type="file"
                  accept="image/*,.pdf"
                  multiple
                  className="sr-only"
                  onChange={handleImageUpload}
                />

                {isScannerOpen && (
                  <div className="scanner-panel">
                    <video ref={videoRef} className="camera-preview" autoPlay playsInline muted />
                    <button type="button" className="secondary-button" onClick={stopCameraScanner}>
                      Fechar câmara
                    </button>
                  </div>
                )}

                {cameraError && <div className="warning-banner">{cameraError}</div>}

                {qrValidation.errors.length > 0 && (
                  <div className="warning-banner">
                    {qrValidation.errors.map((message) => (
                      <div key={message}>{message}</div>
                    ))}
                  </div>
                )}

                {qrValidation.warnings.length > 0 && (
                  <div className="warning-banner warning-alert">
                    {qrValidation.warnings.map((message) => (
                      <div key={message}>{message}</div>
                    ))}
                  </div>
                )}

                {showManualEntry && (
                  <>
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
                      <span>NIF emitente</span>
                      <input name="nif" type="text" value={formState.nif} onChange={handleFieldChange} />
                    </label>

                    <label className="field">
                      <span>Tipo de documento</span>
                      <input
                        name="documentType"
                        type="text"
                        value={formState.documentType}
                        onChange={handleFieldChange}
                      />
                    </label>

                    <label className="field">
                      <span>N.º do documento</span>
                      <input
                        name="documentNumber"
                        type="text"
                        value={formState.documentNumber}
                        onChange={handleFieldChange}
                      />
                    </label>

                    <label className="field">
                      <span>ATCUD</span>
                      <input name="atcud" type="text" value={formState.atcud} onChange={handleFieldChange} />
                    </label>

                    <label className="field">
                      <span>Data</span>
                      <input name="date" type="date" value={formState.date} onChange={handleFieldChange} />
                    </label>

                    <label className="field">
                      <span>Base</span>
                      <input name="base" type="number" step="0.01" value={formState.base} onChange={handleFieldChange} />
                    </label>

                    <label className="field">
                      <span>IVA</span>
                      <input name="iva" type="number" step="0.01" value={formState.iva} onChange={handleFieldChange} />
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
                  </>
                )}
              </div>

              {duplicateWarning && <div className="warning-banner">{duplicateWarning}</div>}

              {showManualEntry && (
                <div className="form-actions">
                  <button type="submit" className="primary-button full-width">
                    Guardar fatura
                  </button>
                </div>
              )}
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
