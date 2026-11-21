import { type ChangeEvent, type FormEvent, useEffect, useMemo, useRef, useState } from 'react'
import { BrowserQRCodeReader } from '@zxing/browser'
import { DecodeHintType } from '@zxing/library'
import * as pdfjsLib from 'pdfjs-dist'
import * as XLSX from 'xlsx'

import { findDuplicateInvoice } from './lib/invoiceDuplicates'
import { decodeQrCodesFromCanvas } from './lib/decodeQrCodesFromCanvas'
import { groupInvoicesByMonth } from './lib/monthlyInvoiceSheets'
import {
  hasRequiredInvoiceDetails,
  parseInvoiceQr,
  selectInvoiceQrCandidates,
  type InvoiceQrFields,
} from './lib/invoiceQr'
import { useGoogleAuth } from './lib/googleAuth'
import {
  appendInvoiceRow,
  appendSupplierRows,
  clearGoogleAccessToken,
  downloadDriveFile,
  ensureInvoiceFolder,
  listGoogleWorkspaceConfigs,
  listExcelFilesInDrive,
  loadInvoiceRows,
  loadSupplierRows,
  loadWorkspaceConfig,
  loadWorkspaceConfigs,
  readDriveSpreadsheet,
  saveInvoiceRows,
  selectWorkspaceConfig,
  setupGoogleWorkspace,
  updateDriveFile,
  updateDriveSpreadsheet,
  uploadFileToDrive,
  uploadWorkbookToDrive,
  type DriveExcelFile,
  type GoogleWorkspaceConfig,
} from './lib/googleWorkspace'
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
  fileName?: string
  fileLink?: string
  proofLink?: string
  nif?: string
  documentType?: string
  atcud?: string
  base?: string
  iva?: string
  paidDate?: string
  sheetValues?: unknown[]
}

type DriveWorkbookState = {
  fileId: string
  fileName: string
  sourceType: 'xlsx' | 'google-sheet'
  workbook?: XLSX.WorkBook
  sheetName: string
  headers: unknown[]
  prefixRows: unknown[][]
  columnIndexes: Record<string, number>
}

type Activity = {
  id: string
  message: string
  timestamp: string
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

const googleSheetHyperlink = (url: string) => {
  const escapedUrl = url.replace(/"/g, '""')
  return `=HYPERLINK("${escapedUrl}","${escapedUrl}")`
}

const setXlsxHyperlink = (worksheet: XLSX.WorkSheet, address: string, url: string) => {
  const cell = worksheet[address]
  if (cell) cell.l = { Target: url, Tooltip: 'Abrir comprovativo' }
}

const getStatusClassName = (status: InvoiceStatus) =>
  status.toLowerCase().replace(/\s+/g, '-')

const normalizeNif = (value: string) => value.replace(/\D/g, '')
const sanitizeFileNamePart = (value: string) =>
  value.trim().replace(/[<>:"\/\\|?*\u0000-\u001F]/g, '-').replace(/\s+/g, ' ')

const normalizeColumnName = (value: unknown) =>
  String(value ?? '')
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .replace(/[ºª]/g, '')
    .toLowerCase()
    .replace(/[^a-z0-9]/g, '')

const findExcelColumnIndexes = (headers: unknown[]) => {
  const aliases: Record<string, string[]> = {
    fileName: ['nome', 'nomedoficheiro', 'nomeficheiro', 'arquivo'],
    fileLink: ['ficheiro', 'linkdafatura', 'link'],
    date: ['data'],
    amount: ['valore', 'valor', 'total'],
    paid: ['pagosimnao', 'pago', 'status', 'estado'],
    paidDate: ['datadepagamento'],
    proofLink: ['comprovativo'],
    nif: ['nifemitente', 'nif'],
    supplier: ['fornecedor'],
    documentType: ['tipodedocumento', 'tipodocumento'],
    ref: ['ndodocumento', 'ndocumento', 'numerododocumento', 'numerodocumento', 'referencia', 'nome'],
    atcud: ['atcud'],
    base: ['base'],
    iva: ['iva'],
    createdBy: ['criadopor'],
    paidBy: ['pagopor'],
    qr: ['qroriginal'],
    origin: ['origem'],
    createdAt: ['datadecriacao'],
    hidden: ['oculto'],
  }
  const normalizedHeaders = headers.map(normalizeColumnName)
  const indexes: Record<string, number> = {}

  for (const [field, names] of Object.entries(aliases)) {
    const index = normalizedHeaders.findIndex((header) => names.includes(header))
    if (index >= 0) indexes[field] = index
  }

  if (indexes.ref === undefined && indexes.fileName !== undefined) indexes.ref = indexes.fileName
  return indexes
}

const excelDateToInput = (value: unknown) => {
  if (typeof value === 'number') {
    const parsed = XLSX.SSF.parse_date_code(value)
    if (parsed) return `${parsed.y}-${String(parsed.m).padStart(2, '0')}-${String(parsed.d).padStart(2, '0')}`
  }

  const text = String(value ?? '').trim()
  const localDate = text.match(/^(\d{1,2})[/-](\d{1,2})[/-](\d{4})$/)
  if (localDate) return `${localDate[3]}-${localDate[2].padStart(2, '0')}-${localDate[1].padStart(2, '0')}`
  return text.slice(0, 10)
}

const buildDriveWorkbookRows = (
  invoices: Invoice[],
  target: DriveWorkbookState,
  userName: string,
) => invoices.map((invoice) => {
  const row = [...(invoice.sheetValues ?? Array(target.headers.length).fill(''))]
  const setValue = (column: string, value: unknown) => {
    const columnIndex = target.columnIndexes[column]
    if (columnIndex !== undefined) row[columnIndex] = value
  }

  setValue('fileName', invoice.fileName || invoice.ref)
  setValue('fileLink', invoice.fileLink ?? '')
  setValue('date', invoice.date)
  setValue('amount', invoice.amount)
  const paidHeader = normalizeColumnName(target.headers[target.columnIndexes.paid])
  setValue(
    'paid',
    paidHeader === 'status' || paidHeader === 'estado'
      ? invoice.status
      : invoice.status === 'Paga' ? 'Sim' : 'Não',
  )
  setValue('paidDate', invoice.status === 'Paga' ? invoice.paidDate || new Date().toISOString().slice(0, 10) : '')
  setValue('proofLink', invoice.proofLink ?? '')
  setValue('nif', invoice.nif ?? '')
  setValue('supplier', invoice.supplier)
  setValue('documentType', invoice.documentType ?? '')
  setValue('ref', invoice.ref)
  setValue('atcud', invoice.atcud ?? '')
  setValue('base', invoice.base ?? '')
  setValue('iva', invoice.iva ?? '')
  setValue('createdBy', userName)
  setValue('paidBy', invoice.status === 'Paga' ? userName : '')
  setValue('origin', invoice.fileLink ? 'upload' : 'manual')
  return row
})

const buildWorkspaceSheetRows = (invoices: Invoice[], userName: string) => invoices.map((invoice) => {
  const row = [...(invoice.sheetValues ?? Array(20).fill(''))]
  row[0] = invoice.fileName ?? invoice.ref
  row[1] = invoice.fileLink ?? ''
  row[2] = invoice.date
  row[3] = invoice.amount
  row[4] = invoice.status === 'Paga' ? 'Sim' : 'Não'
  row[5] = invoice.status === 'Paga' ? invoice.paidDate ?? '' : ''
  row[6] = invoice.proofLink ? googleSheetHyperlink(invoice.proofLink) : ''
  row[7] = invoice.nif ?? ''
  row[8] = invoice.supplier
  row[9] = invoice.documentType ?? ''
  row[10] = invoice.ref
  row[11] = invoice.atcud ?? ''
  row[12] = invoice.base ?? ''
  row[13] = invoice.iva ?? ''
  row[14] = userName
  row[15] = invoice.status === 'Paga' ? userName : ''
  row[17] = invoice.fileLink ? 'upload' : 'manual'
  return row
})

const persistDriveWorkbookRows = async (
  target: DriveWorkbookState,
  invoices: Invoice[],
  userName: string,
) => {
  const rows = buildDriveWorkbookRows(invoices, target, userName)

  if (target.sourceType === 'google-sheet') {
    const proofLinkColumn = target.columnIndexes.proofLink
    const googleSheetRows = rows.map((row, index) => {
      const proofLink = invoices[index]?.proofLink
      if (proofLinkColumn !== undefined && proofLink) {
        row[proofLinkColumn] = googleSheetHyperlink(proofLink)
      }
      return row
    })
    const allRows = [...target.prefixRows, target.headers, ...googleSheetRows]
    await updateDriveSpreadsheet(target.fileId, target.sheetName, allRows)
    return
  }

  if (!target.workbook) throw new Error('O Excel importado não está disponível para atualização.')
  const allRows = [...target.prefixRows, target.headers, ...rows]
  const worksheet = XLSX.utils.aoa_to_sheet(allRows)
  const proofLinkColumn = target.columnIndexes.proofLink
  if (proofLinkColumn !== undefined) {
    invoices.forEach((invoice, index) => {
      if (!invoice.proofLink) return
      const address = XLSX.utils.encode_cell({
        r: target.prefixRows.length + index + 1,
        c: proofLinkColumn,
      })
      setXlsxHyperlink(worksheet, address, invoice.proofLink)
    })
  }
  target.workbook.Sheets[target.sheetName] = worksheet
  const workbookBytes = XLSX.write(target.workbook, { bookType: 'xlsx', type: 'array' }) as ArrayBuffer
  await updateDriveFile(
    target.fileId,
    new Blob([workbookBytes], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }),
  )
}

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

  const [invoices, setInvoices] = useState<Invoice[]>([])
  const [duplicateWarning, setDuplicateWarning] = useState('')
  const [qrValidation, setQrValidation] = useState<{ errors: string[]; warnings: string[] }>({ errors: [], warnings: [] })
  const [fileReadError, setFileReadError] = useState('')
  const [searchTerm, setSearchTerm] = useState('')
  const [statusFilter, setStatusFilter] = useState<StatusFilter>('Todas')
  const [sortKey, setSortKey] = useState<SortKey>('date')
  const [sortDirection, setSortDirection] = useState<SortDirection>('desc')
  const [selectedInvoiceId, setSelectedInvoiceId] = useState<string>('')
  const [activities, setActivities] = useState<Activity[]>([])
  const [workspaceError, setWorkspaceError] = useState('')
  const [workspaceSuccess, setWorkspaceSuccess] = useState('')
  const [lastUploadedDriveFile, setLastUploadedDriveFile] = useState<{ name: string; url: string } | null>(null)
  const [workspaceConfigs, setWorkspaceConfigs] = useState<GoogleWorkspaceConfig[]>(() => loadWorkspaceConfigs())
  const [selectedWorkspaceId, setSelectedWorkspaceId] = useState(() => loadWorkspaceConfig()?.id ?? '')
  const [newWorkspaceName, setNewWorkspaceName] = useState('')
  const [showCreateWorkspaceDialog, setShowCreateWorkspaceDialog] = useState(false)
  const [showManualInvoiceDialog, setShowManualInvoiceDialog] = useState(false)
  const [workspaceReady, setWorkspaceReady] = useState(() => Boolean(loadWorkspaceConfig()))
  const [workspaceLoading, setWorkspaceLoading] = useState(false)
  const [refreshingWorkspaces, setRefreshingWorkspaces] = useState(false)
  const [driveExcelFiles, setDriveExcelFiles] = useState<DriveExcelFile[]>([])
  const [selectedExcelFileId, setSelectedExcelFileId] = useState('')
  const [loadingExcelFiles, setLoadingExcelFiles] = useState(false)
  const [importingExcel, setImportingExcel] = useState(false)
  const [driveWorkbook, setDriveWorkbook] = useState<DriveWorkbookState | null>(null)
  const [invoiceFiles, setInvoiceFiles] = useState<File[]>([])
  const [invoiceQrFields, setInvoiceQrFields] = useState<InvoiceQrFields[][]>([])
  const [manualInvoiceIndexes, setManualInvoiceIndexes] = useState<number[]>([])
  const [supplierLookup, setSupplierLookup] = useState<Record<string, string>>({})
  const [newSuppliers, setNewSuppliers] = useState<Array<{ nif: string; supplier: string }>>([])
  const [supplierLookupError, setSupplierLookupError] = useState('')
  const [isParsingFiles, setIsParsingFiles] = useState(false)
  const [savingSuppliers, setSavingSuppliers] = useState(false)
  const [savingToGoogle, setSavingToGoogle] = useState(false)
  const [savingTable, setSavingTable] = useState(false)
  const formRef = useRef<HTMLFormElement | null>(null)
  const fileInputRef = useRef<HTMLInputElement | null>(null)
  const proofInputRef = useRef<HTMLInputElement | null>(null)
  const googleButtonRef = useRef<HTMLDivElement | null>(null)

  const handleSignOut = () => {
    clearGoogleAccessToken()
    signOut()
  }

  const summaryCards = useMemo(() => buildSummaryCards(invoices), [invoices])
  const selectedInvoice = useMemo(
    () => invoices.find((invoice) => invoice.id === selectedInvoiceId) ?? null,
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
  const decodeQrFromPdf = async (file: File): Promise<string[]> => {
    const reader = new BrowserQRCodeReader(new Map([[DecodeHintType.TRY_HARDER, true]]))
    const pdf = await pdfjsLib.getDocument({ data: await file.arrayBuffer() }).promise
    const qrCandidates: string[] = []

    for (let pageIndex = 1; pageIndex <= pdf.numPages; pageIndex += 1) {
      let canvas: HTMLCanvasElement | undefined
      let cleanupPage: (() => void) | undefined
      try {
        const page = await pdf.getPage(pageIndex)
        cleanupPage = () => { page.cleanup() }
        const originalViewport = page.getViewport({ scale: 1 })
        const scale = Math.min(3, 3000 / Math.max(originalViewport.width, originalViewport.height))
        const viewport = page.getViewport({ scale })
        canvas = document.createElement('canvas')
        const context = canvas.getContext('2d')

        if (!context) {
          console.warn(`Não foi possível criar o canvas para a página ${pageIndex} do PDF.`)
          continue
        }

        canvas.width = Math.ceil(viewport.width)
        canvas.height = Math.ceil(viewport.height)
        await page.render({ canvas, canvasContext: context, viewport }).promise

        qrCandidates.push(...decodeQrCodesFromCanvas(canvas, reader))
      } catch (error) {
        console.warn(`Não foi possível processar a página ${pageIndex} do PDF:`, error)
      } finally {
        if (canvas) {
          canvas.width = 0
          canvas.height = 0
        }
        cleanupPage?.()
      }
    }

    if (qrCandidates.length) return qrCandidates

    throw new Error('Nenhum QR válido encontrado no PDF.')
  }

  const decodeQrFromImage = async (file: File): Promise<string[]> => {
    const imageUrl = URL.createObjectURL(file)
    try {
      const image = new Image()
      image.src = imageUrl
      await image.decode()

      const scale = Math.min(3, 3000 / Math.max(image.naturalWidth, image.naturalHeight))
      const canvas = document.createElement('canvas')
      const context = canvas.getContext('2d')
      if (!context) throw new Error('Não foi possível criar o canvas para ler a imagem.')

      canvas.width = Math.ceil(image.naturalWidth * scale)
      canvas.height = Math.ceil(image.naturalHeight * scale)
      context.drawImage(image, 0, 0, canvas.width, canvas.height)

      const reader = new BrowserQRCodeReader(new Map([[DecodeHintType.TRY_HARDER, true]]))
      return decodeQrCodesFromCanvas(canvas, reader)
    } finally {
      URL.revokeObjectURL(imageUrl)
    }
  }

  const handleImageUpload = async (event: ChangeEvent<HTMLInputElement>) => {
    const files = Array.from(event.target.files ?? [])
    if (!files.length) return

    setInvoiceFiles(files)
    setInvoiceQrFields([])
    setManualInvoiceIndexes([])
    setShowManualInvoiceDialog(false)
    setSupplierLookup({})
    setNewSuppliers([])
    setSupplierLookupError('')
    setIsParsingFiles(true)
    setDuplicateWarning('')
    setQrValidation({ errors: [], warnings: [] })
    setFileReadError('')
    setWorkspaceError('')
    event.target.value = ''

    const parsedFields: InvoiceQrFields[][] = []
    const qrErrors: string[] = []
    const qrWarnings: string[] = []

    try {
      for (const file of files) {
        try {
          const isPdf = file.type === 'application/pdf' || file.name.toLowerCase().endsWith('.pdf')
          const qrTexts = isPdf ? await decodeQrFromPdf(file) : await decodeQrFromImage(file)
          const selectedQrTexts = selectInvoiceQrCandidates(qrTexts)
          const fileFields = selectedQrTexts.map((qrText) => {
            const result = parseInvoiceQr(qrText)
            qrErrors.push(...result.errors.map((message) => `${file.name}: ${message}`))
            qrWarnings.push(...result.warnings.map((message) => `${file.name}: ${message}`))
            return result.fields
          })
          parsedFields.push(fileFields.length ? fileFields : [{ raw: {} }])
        } catch (error) {
          console.error(`Não foi possível ler o QR de ${file.name}:`, error)
          parsedFields.push([{ raw: {} }])
        }
      }

      const manualIndexes = parsedFields.flatMap((fields, index) =>
        fields.length === 1 && !hasRequiredInvoiceDetails(fields[0]) ? [index] : [],
      )
      setInvoiceQrFields(parsedFields)
      setManualInvoiceIndexes(manualIndexes)
      setShowManualInvoiceDialog(manualIndexes.length > 0)
      setQrValidation({ errors: qrErrors, warnings: qrWarnings })
      setFileReadError(manualIndexes.length
        ? 'Não foi possível ler todos os dados necessários por QR. Completa-os na janela que abriu.'
        : '')

      const nifs = [...new Set(
        parsedFields.flat()
          .map((fields) => normalizeNif(fields.nif ?? ''))
          .filter((nif) => /^\d{9}$/.test(nif)),
      )]
      const knownSuppliers: Record<string, string> = {}
      const workspace = loadWorkspaceConfig()

      if (workspace) {
        const supplierRows = await loadSupplierRows(workspace.spreadsheetId)
        for (const supplier of supplierRows) {
          knownSuppliers[normalizeNif(supplier.nif)] = supplier.supplier
        }
      }

      for (const invoice of invoices) {
        const nifKey = invoice.nif ? normalizeNif(invoice.nif) : ''
        if (nifKey && invoice.supplier && !knownSuppliers[nifKey]) {
          knownSuppliers[nifKey] = invoice.supplier
        }
      }

      setSupplierLookup(knownSuppliers)
      const missingNifs = nifs.filter((nif) => !knownSuppliers[nif])
      if (missingNifs.length && !workspace) {
        setSupplierLookupError('Configura o Google Workspace para adicionar novos fornecedores à lista.')
      } else {
        setNewSuppliers(missingNifs.map((nif) => ({ nif, supplier: '' })))
      }
    } catch (error) {
      const message = error instanceof Error ? error.message : 'Não foi possível carregar a lista de fornecedores.'
      setSupplierLookupError(message)
      setWorkspaceError(message)
    } finally {
      setIsParsingFiles(false)
    }
  }

  const handleSaveNewSuppliers = async () => {
    const suppliers = newSuppliers.map(({ nif, supplier }) => ({ nif, supplier: supplier.trim() }))
    if (suppliers.some((supplier) => !supplier.supplier)) {
      setWorkspaceError('Preenche o nome de cada fornecedor antes de guardar.')
      return
    }

    const workspace = loadWorkspaceConfig()
    if (!workspace) {
      setSupplierLookupError('Configura o Google Workspace para guardar os fornecedores.')
      return
    }

    setSavingSuppliers(true)
    setWorkspaceError('')
    try {
      await appendSupplierRows(workspace.spreadsheetId, suppliers)
      setSupplierLookup((current) => ({
        ...current,
        ...Object.fromEntries(suppliers.map(({ nif, supplier }) => [normalizeNif(nif), supplier])),
      }))
      setNewSuppliers([])
      setSupplierLookupError('')
      setWorkspaceSuccess(`${suppliers.length} fornecedor(es) adicionado(s) à lista.`)
    } catch (error) {
      console.error('Erro ao guardar fornecedores:', error)
      setWorkspaceError(error instanceof Error ? error.message : 'Não foi possível guardar os fornecedores.')
    } finally {
      setSavingSuppliers(false)
    }
  }

  const handleCancelSupplierEntry = () => {
    setInvoiceFiles([])
    setInvoiceQrFields([])
    setManualInvoiceIndexes([])
    setShowManualInvoiceDialog(false)
    setSupplierLookup({})
    setNewSuppliers([])
    setSupplierLookupError('')
    setQrValidation({ errors: [], warnings: [] })
    setFileReadError('')
    setWorkspaceError('')
  }

  const updateManualInvoiceField = (
    index: number,
    field: 'nif' | 'documentNumber' | 'date',
    value: string,
  ) => {
    setInvoiceQrFields((current) =>
      current.map((fields, fieldsIndex) =>
        fieldsIndex === index
          ? fields.map((entry, entryIndex) => entryIndex === 0 ? { ...entry, [field]: value } : entry)
          : fields,
      ),
    )
    setWorkspaceError('')
  }

  const handleManualInvoiceDialogContinue = () => {
    if (manualInvoiceIndexes.some((index) =>
      !hasRequiredInvoiceDetails(invoiceQrFields[index]?.[0] ?? { raw: {} }),
    )) {
      setShowManualInvoiceDialog(true)
      setWorkspaceError('Preenche o NIF do fornecedor, o número da fatura e a data de emissão em cada ficheiro.')
      return
    }

    setShowManualInvoiceDialog(false)
    setWorkspaceError('')
  }

  useEffect(() => {
    let intervalId: number | undefined

    const renderButton = () => {
      if (window.google?.accounts?.id) {
        if (!user && googleButtonRef.current) signIn(googleButtonRef.current)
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
    if (!user) return
    const workspace = workspaceConfigs.find((config) => config.id === selectedWorkspaceId)
    if (!workspace) {
      setWorkspaceReady(false)
      setInvoices([])
      return
    }

    let active = true
    setWorkspaceReady(true)
    setInvoices([])
    setActivities([])
    setSelectedInvoiceId('')
    setDriveWorkbook(null)

    loadInvoiceRows(workspace.spreadsheetId)
      .then((rows) => {
        if (!active) return
        const loadedInvoices = rows.map((row, index) => {
          const statusValue = String(row[4] ?? '').trim()
          const status: InvoiceStatus = statusOptions.includes(statusValue as InvoiceStatus)
            ? statusValue as InvoiceStatus
            : statusValue.toLowerCase() === 'sim' ? 'Paga' : 'Pendente'

          return {
            id: `${workspace.id}-${index}-${String(row[10] ?? row[0] ?? index)}`,
            ref: String(row[10] ?? row[0] ?? '').trim(),
            supplier: String(row[8] ?? '').trim(),
            date: excelDateToInput(row[2]),
            status,
            amount: Number(row[3]) || 0,
            fileName: String(row[0] ?? ''),
            fileLink: String(row[1] ?? ''),
            paidDate: String(row[5] ?? ''),
            proofLink: String(row[6] ?? ''),
            nif: String(row[7] ?? ''),
            documentType: String(row[9] ?? ''),
            atcud: String(row[11] ?? ''),
            base: String(row[12] ?? ''),
            iva: String(row[13] ?? ''),
            sheetValues: [...row],
          }
        }).filter((invoice) => invoice.ref || invoice.supplier)
        setInvoices(loadedInvoices)
      })
      .catch((error) => {
        if (active) {
          setWorkspaceError(error instanceof Error ? error.message : 'Não foi possível carregar a folha Google.')
        }
      })

    return () => {
      active = false
    }
  }, [user, selectedWorkspaceId, workspaceConfigs])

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

  const handleSubmit = async (event: FormEvent<HTMLFormElement>) => {
    event.preventDefault()

    if (!invoiceFiles.length) {
      setWorkspaceError('Seleciona pelo menos um ficheiro de fatura antes de enviar.')
      return
    }
    if (isParsingFiles) return
    if (supplierLookupError) {
      setWorkspaceError(supplierLookupError)
      return
    }
    if (newSuppliers.length) {
      setWorkspaceError('Adiciona os novos fornecedores à lista antes de enviar as faturas.')
      return
    }
    if (invoiceQrFields.length !== invoiceFiles.length) {
      setWorkspaceError('A leitura dos ficheiros ainda não terminou. Tenta novamente.')
      return
    }
    if (manualInvoiceIndexes.some((index) =>
      !hasRequiredInvoiceDetails(invoiceQrFields[index]?.[0] ?? { raw: {} }),
    )) {
      setWorkspaceError('Preenche o NIF do fornecedor, o número da fatura e a data de emissão em cada ficheiro.')
      return
    }

    const unresolvedNifs = [...new Set(
      invoiceQrFields.flat()
        .map((fields) => normalizeNif(fields.nif ?? ''))
        .filter((nif) => /^\d{9}$/.test(nif) && !supplierLookup[nif]),
    )]
    if (unresolvedNifs.length) {
      const workspace = loadWorkspaceConfig()
      if (!workspace) {
        const message = 'Configura o Google Workspace para adicionar novos fornecedores à lista.'
        setSupplierLookupError(message)
        setWorkspaceError(message)
        return
      }
      setNewSuppliers(unresolvedNifs.map((nif) => ({ nif, supplier: '' })))
      return
    }

    setSavingToGoogle(true)
    setWorkspaceError('')
    setWorkspaceSuccess('')

    let nextInvoices = [...invoices]
    const savedInvoices: Invoice[] = []
    const uploadedDriveFiles: { name: string; url: string }[] = []
    const insertedDuplicateFiles: string[] = []
    const skippedDuplicateFiles: string[] = []
    let processedFileCount = 0

    try {
      const workspace = loadWorkspaceConfig()
      if (!workspace && !driveWorkbook) {
        throw new Error('Importa uma folha Excel do Drive ou configura o Google Workspace antes de guardar.')
      }

      const invoiceFolderId = await ensureInvoiceFolder(workspace)

      for (const [fileIndex, file] of invoiceFiles.entries()) {
        const fieldsForFile = invoiceQrFields[fileIndex]?.length
          ? invoiceQrFields[fileIndex]
          : [{ raw: {} }]
        const fileReference = file.name.replace(/\.[^.]+$/, '').trim()
        const invoicesForDuplicateCheck: Array<Pick<Invoice, 'ref' | 'supplier' | 'date' | 'amount'>> =
          nextInvoices.map(({ ref, supplier, date, amount }) => ({ ref, supplier, date, amount }))
        const acceptedCandidates: Array<{
          fields: InvoiceQrFields
          ref: string
          supplier: string
          date: string
          amount: number
          duplicateMatch: ReturnType<typeof findDuplicateInvoice>
        }> = []

        for (const fields of fieldsForFile) {
          const ref = fields.documentNumber?.trim() || fileReference || 'Fatura sem referência'
          const supplier = supplierLookup[normalizeNif(fields.nif ?? '')] || 'Por identificar'
          const date = fields.date || new Date().toISOString().slice(0, 10)
          const amount = fields.amount ?? 0
          const duplicateMatch = findDuplicateInvoice(invoicesForDuplicateCheck, { ref, supplier, date, amount })

          if (duplicateMatch) {
            const duplicateReference = duplicateMatch.ref || duplicateMatch.supplier || 'sem referência'
            const shouldInsert = window.confirm(
              `Já existe uma fatura semelhante (${duplicateReference}). Queres inseri-la mesmo assim?`,
            )
            if (!shouldInsert) {
              skippedDuplicateFiles.push(`${file.name} (${ref})`)
              continue
            }
          }

          acceptedCandidates.push({ fields, ref, supplier, date, amount, duplicateMatch })
          invoicesForDuplicateCheck.push({ ref, supplier, date, amount })
        }

        if (!acceptedCandidates.length) {
          processedFileCount += 1
          continue
        }

        const extensionStart = file.name.lastIndexOf('.')
        const extension = extensionStart > 0 ? file.name.slice(extensionStart) : ''
        const firstCandidate = acceptedCandidates[0]
        const fileName = `${sanitizeFileNamePart(firstCandidate.supplier)} - ${sanitizeFileNamePart(firstCandidate.ref)} - ${firstCandidate.date}${extension}`
        const uploaded = await uploadFileToDrive(
          file,
          fileName,
          invoiceFolderId,
          file.type || 'application/octet-stream',
        )
        uploadedDriveFiles.push({
          name: uploaded.name,
          url: uploaded.webViewLink || `https://drive.google.com/open?id=${uploaded.id}`,
        })

        const fileInvoices = acceptedCandidates.map(({ fields, ref, supplier, date, amount, duplicateMatch }, index) => ({
          id: globalThis.crypto?.randomUUID?.() ?? `INV-${Date.now()}-${fileIndex}-${index}`,
          ref,
          supplier,
          date,
          status: duplicateMatch ? 'Duplicada' as const : 'Pendente' as const,
          amount,
          fileName,
          fileLink: uploaded.webViewLink,
          nif: fields.nif,
          documentType: fields.documentType,
          atcud: fields.atcud,
          base: fields.base === undefined ? '' : String(fields.base),
          iva: fields.iva === undefined ? '' : String(fields.iva),
        }))

        if (driveWorkbook) {
          const candidateInvoices = [...fileInvoices, ...nextInvoices]
          await persistDriveWorkbookRows(driveWorkbook, candidateInvoices, user.name)
          nextInvoices = candidateInvoices
          savedInvoices.push(...fileInvoices)
          acceptedCandidates.forEach(({ duplicateMatch }) => {
            if (duplicateMatch) insertedDuplicateFiles.push(file.name)
          })
        } else if (workspace) {
          for (const [candidateIndex, invoice] of fileInvoices.entries()) {
            const fields = acceptedCandidates[candidateIndex].fields
            await appendInvoiceRow(workspace.spreadsheetId, [
              fileName,
              uploaded.webViewLink,
              invoice.date,
              invoice.amount,
              'Não',
              '',
              '',
              fields.nif ?? '',
              invoice.supplier,
              fields.documentType ?? '',
              invoice.ref,
              fields.atcud ?? '',
              fields.base ?? '',
              fields.iva ?? '',
              user.name,
              '',
              '',
              'upload',
              new Date().toISOString(),
              'Não',
            ])
            nextInvoices = [invoice, ...nextInvoices]
            savedInvoices.push(invoice)
            if (acceptedCandidates[candidateIndex].duplicateMatch) insertedDuplicateFiles.push(file.name)
          }
        }

        processedFileCount += 1
      }

      setInvoices(nextInvoices)
      setInvoiceFiles([])
      setInvoiceQrFields([])
      setManualInvoiceIndexes([])
      setShowManualInvoiceDialog(false)
      setSupplierLookup({})
      setLastUploadedDriveFile(uploadedDriveFiles.at(-1) ?? null)
      setActivities((current) => [
        ...savedInvoices.map((invoice, index) => ({
          id: `act-${Date.now()}-${index}`,
          message: `Fatura ${invoice.ref} guardada no Drive e na tabela`,
          timestamp: 'Agora',
        })),
        ...current,
      ])
      setWorkspaceSuccess(savedInvoices.length
        ? `${savedInvoices.length} fatura(s) guardada(s) em Faturas/Faturas.`
        : 'Nenhuma fatura foi inserida.')
    } catch (error) {
      console.error('Erro ao guardar no Google:', error)
      setInvoices(nextInvoices)
      setInvoiceFiles(invoiceFiles.slice(processedFileCount))
      setInvoiceQrFields(invoiceQrFields.slice(processedFileCount))
      setManualInvoiceIndexes((current) =>
        current.filter((index) => index >= processedFileCount).map((index) => index - processedFileCount),
      )
      if (savedInvoices.length) {
        setLastUploadedDriveFile(uploadedDriveFiles.at(-1) ?? null)
        setActivities((current) => [
          ...savedInvoices.map((invoice, index) => ({
            id: `act-${Date.now()}-${index}`,
            message: `Fatura ${invoice.ref} guardada no Drive e na tabela`,
            timestamp: 'Agora',
          })),
          ...current,
        ])
      }
      const errorMessage = error instanceof Error ? error.message : 'Não foi possível guardar os ficheiros no Google.'
      setWorkspaceError(savedInvoices.length
        ? `${savedInvoices.length} fatura(s) foram guardadas antes do erro. ${errorMessage}`
        : errorMessage)
    } finally {
      const duplicateMessages = [
        insertedDuplicateFiles.length && `Inseridas como duplicadas: ${insertedDuplicateFiles.join(', ')}`,
        skippedDuplicateFiles.length && `Ignoradas: ${skippedDuplicateFiles.join(', ')}`,
      ].filter(Boolean)
      setDuplicateWarning(duplicateMessages.join('. '))
      setSavingToGoogle(false)
    }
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
    field: 'nif' | 'ref' | 'supplier' | 'date' | 'status' | 'amount',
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

  const handleExport = async () => {
    const headers = [
      'Nome',
      'Ficheiro',
      'Data',
      'Valor (€)',
      'Pago (Sim/Não)',
      'Data de pagamento',
      'Comprovativo',
      'NIF emitente',
      'Fornecedor',
      'Tipo de documento',
      'N.º do documento',
      'ATCUD',
      'Base',
      'IVA',
      'Criado por',
      'Pago por',
      'QR original',
      'Origem',
      'Data de criação',
    ]
    const workbook = XLSX.utils.book_new()
    const exportDate = new Date().toISOString()
    const monthlySheets = groupInvoicesByMonth(visibleInvoices)

    for (const sheet of monthlySheets) {
      const rows = sheet.invoices.map((invoice) => [
        invoice.ref,
        '',
        invoice.date,
        invoice.amount,
        invoice.status === 'Paga' ? 'Sim' : 'Não',
        '',
        invoice.proofLink ?? '',
        '',
        invoice.supplier,
        '',
        invoice.ref,
        '',
        '',
        '',
        user.name,
        '',
        '',
        invoice.fileLink ? 'upload' : 'manual',
        exportDate,
      ])
      const worksheet = XLSX.utils.aoa_to_sheet([headers, ...rows])

      sheet.invoices.forEach((invoice, index) => {
        if (!invoice.proofLink) return
        const address = XLSX.utils.encode_cell({ r: index + 1, c: 6 })
        setXlsxHyperlink(worksheet, address, invoice.proofLink)
      })
      worksheet['!cols'] = headers.map((header) => ({ wch: Math.max(header.length + 2, 16) }))
      worksheet['!autofilter'] = { ref: `A1:S${Math.max(rows.length + 1, 1)}` }
      XLSX.utils.book_append_sheet(workbook, worksheet, sheet.name)
    }

    const workbookBytes = XLSX.write(workbook, { bookType: 'xlsx', type: 'array' }) as ArrayBuffer
    const fileName = `Faturas-${new Date().toISOString().slice(0, 10)}.xlsx`

    const workbookBlob = new Blob([workbookBytes], {
      type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    })
    const downloadUrl = URL.createObjectURL(workbookBlob)
    const link = document.createElement('a')
    link.href = downloadUrl
    link.download = fileName
    document.body.appendChild(link)
    link.click()
    link.remove()
    URL.revokeObjectURL(downloadUrl)

    try {
      const workspace = loadWorkspaceConfig()
      if (workspace) {
        await uploadWorkbookToDrive(workbookBytes, fileName, workspace.exportFolderId)
      }
    } catch (error) {
      console.error('Erro ao guardar Excel no Drive:', error)
      setWorkspaceError('O Excel foi descarregado, mas não foi enviado para Exportações no Drive.')
    }
  }

  const handleWorkspaceChange = (event: ChangeEvent<HTMLSelectElement>) => {
    const workspaceId = event.target.value
    selectWorkspaceConfig(workspaceId)
    setSelectedWorkspaceId(workspaceId)
    setWorkspaceReady(true)
    setWorkspaceError('')
    setWorkspaceSuccess('')
    setLastUploadedDriveFile(null)
    setDriveWorkbook(null)
    setDriveExcelFiles([])
    setSelectedExcelFileId('')
    setInvoices([])
    setSelectedInvoiceId('')
    setActivities([])
    setSearchTerm('')
    setStatusFilter('Todas')
    setInvoiceFiles([])
    setInvoiceQrFields([])
    setManualInvoiceIndexes([])
    setShowManualInvoiceDialog(false)
    setSupplierLookup({})
    setNewSuppliers([])
    setSupplierLookupError('')
    setQrValidation({ errors: [], warnings: [] })
    setFileReadError('')
  }

  const handleRefreshWorkspaces = async () => {
    setRefreshingWorkspaces(true)
    setWorkspaceError('')
    setWorkspaceSuccess('')

    try {
      const configs = await listGoogleWorkspaceConfigs()
      setWorkspaceConfigs(configs)
      const selected = loadWorkspaceConfig()
      setSelectedWorkspaceId(selected?.id ?? '')
      setWorkspaceReady(Boolean(selected))
      setWorkspaceSuccess('Lista de estruturas atualizada.')
    } catch (error) {
      setWorkspaceError(error instanceof Error ? error.message : 'Não foi possível carregar as estruturas do Google Drive.')
    } finally {
      setRefreshingWorkspaces(false)
    }
  }

  const handleCreateWorkspace = async () => {
    const structureName = newWorkspaceName.trim()
    if (!structureName) {
      setWorkspaceError('Indica o nome da nova estrutura.')
      return
    }

    setWorkspaceLoading(true)
    setWorkspaceError('')

    try {
      const workspace = await setupGoogleWorkspace(structureName)
      setWorkspaceConfigs(loadWorkspaceConfigs())
      setSelectedWorkspaceId(workspace.id)
      setWorkspaceReady(true)
      setShowCreateWorkspaceDialog(false)
      setNewWorkspaceName('')
      setWorkspaceSuccess(`Estrutura "${workspace.name}" criada com folhas mensais e selecionada.`)
      setDriveWorkbook(null)
      setDriveExcelFiles([])
      setSelectedExcelFileId('')
      setInvoices([])
      setSelectedInvoiceId('')
      setActivities([])
      setSearchTerm('')
      setStatusFilter('Todas')
      setInvoiceFiles([])
      setInvoiceQrFields([])
      setManualInvoiceIndexes([])
      setShowManualInvoiceDialog(false)
      setSupplierLookup({})
      setNewSuppliers([])
      setSupplierLookupError('')
      setQrValidation({ errors: [], warnings: [] })
      setFileReadError('')
      setLastUploadedDriveFile(null)
      setLastUploadedDriveFile(null)
    } catch (error) {
      setWorkspaceError(error instanceof Error ? error.message : 'Não foi possível configurar o Google Drive e Sheets.')
    } finally {
      setWorkspaceLoading(false)
    }
  }

  const handleProofUpload = async (event: ChangeEvent<HTMLInputElement>) => {
    const file = event.target.files?.[0]
    if (!file || !selectedInvoice) return

    let proofUploaded = false
    try {
      const workspace = loadWorkspaceConfig()
      if (!workspace) throw new Error('Configura primeiro a estrutura Google.')

      const safeInvoiceName = selectedInvoice.ref.replace(/[^a-zA-Z0-9_-]/g, '-')
      const extension = file.name.includes('.') ? `.${file.name.split('.').pop()}` : ''
      const fileName = `Comprovativo-${safeInvoiceName}-${Date.now()}${extension}`

      const uploaded = await uploadFileToDrive(
        file,
        fileName,
        workspace.proofFolderId,
        file.type || 'application/octet-stream',
      )

      proofUploaded = true
      const proofLink = uploaded.webViewLink || `https://drive.google.com/open?id=${uploaded.id}`
      const updatedInvoices = invoices.map((invoice) =>
        invoice.id === selectedInvoice.id ? { ...invoice, proofLink } : invoice,
      )
      setInvoices(updatedInvoices)

      if (driveWorkbook) {
        await persistDriveWorkbookRows(driveWorkbook, updatedInvoices, user.name)
      } else {
        await saveInvoiceRows(workspace.spreadsheetId, buildWorkspaceSheetRows(updatedInvoices, user.name))
      }

      setActivities((current) => [
        {
          id: `act-${Date.now()}`,
          message: `Comprovativo enviado para a fatura ${selectedInvoice.ref}`,
          timestamp: 'Agora',
        },
        ...current,
      ])
      setWorkspaceError('')
      setWorkspaceSuccess(`Comprovativo da fatura ${selectedInvoice.ref} guardado no Drive e no Excel.`)
    } catch (error) {
      console.error('Erro ao guardar o comprovativo:', error)
      const errorMessage = error instanceof Error ? error.message : 'Não foi possível guardar o comprovativo.'
      setWorkspaceError(proofUploaded
        ? `O comprovativo foi carregado para o Drive, mas não foi possível atualizar o Excel. ${errorMessage}`
        : errorMessage)
    } finally {
      event.target.value = ''
    }
  }

  const handleBrowseExcelFiles = async () => {
    setLoadingExcelFiles(true)
    setWorkspaceError('')
    setWorkspaceSuccess('')

    try {
      const files = await listExcelFilesInDrive()
      setDriveExcelFiles(files)
      setSelectedExcelFileId(files[0]?.id ?? '')
      if (files.length === 0) {
        setWorkspaceError('Não encontrei ficheiros Excel ou folhas Google acessíveis nesta conta Google.')
      }
    } catch (error) {
      setWorkspaceError(error instanceof Error ? error.message : 'Não foi possível procurar ficheiros Excel no Drive.')
    } finally {
      setLoadingExcelFiles(false)
    }
  }

  const handleImportExcel = async () => {
    const selectedFile = driveExcelFiles.find((file) => file.id === selectedExcelFileId)
    if (!selectedFile) return

    setImportingExcel(true)
    setWorkspaceError('')
    setWorkspaceSuccess('')

    try {
      const sourceType = selectedFile.mimeType === 'application/vnd.google-apps.spreadsheet' ? 'google-sheet' : 'xlsx'
      let workbook: XLSX.WorkBook | undefined
      let sheetName: string
      let rows: unknown[][]

      if (sourceType === 'google-sheet') {
        const sheetData = await readDriveSpreadsheet(selectedFile.id)
        sheetName = sheetData.sheetName
        rows = sheetData.values
      } else {
        const bytes = await downloadDriveFile(selectedFile.id)
        workbook = XLSX.read(bytes, { type: 'array' })
        sheetName = workbook.SheetNames[0]
        if (!sheetName) throw new Error('O ficheiro Excel não contém folhas de cálculo.')
        rows = XLSX.utils.sheet_to_json<unknown[]>(workbook.Sheets[sheetName], { header: 1, defval: '', raw: true })
      }

      const headerRowIndex = rows.findIndex((row) => {
        const headers = row.map(normalizeColumnName)
        return headers.includes('fornecedor') && headers.some((header) => ['valor', 'valore', 'total'].includes(header))
      })
      if (headerRowIndex < 0) throw new Error('Não encontrei a linha de cabeçalhos no Excel.')

      const headers = [...rows[headerRowIndex]]
      const columnIndexes = findExcelColumnIndexes(headers)
      if (columnIndexes.supplier === undefined || columnIndexes.date === undefined || columnIndexes.amount === undefined) {
        throw new Error('O Excel precisa de ter as colunas Fornecedor, Data e Valor.')
      }
      if (columnIndexes.fileLink === undefined) {
        columnIndexes.fileLink = headers.length
        headers.push('Ficheiro Drive')
      }
      if (columnIndexes.proofLink === undefined) {
        columnIndexes.proofLink = headers.length
        headers.push('Comprovativo')
      }

      const importedInvoices = rows.slice(headerRowIndex + 1).map((row, index): Invoice => {
        const value = (column: string) => row[columnIndexes[column]]
        const paidValue = String(value('paid') ?? '').trim().toLowerCase()
        const importedStatus = statusOptions.find((status) => status.toLowerCase() === paidValue)
        const status = importedStatus ?? (['sim', 'paga', 'pago', 'true', '1'].includes(paidValue) ? 'Paga' : 'Pendente')
        const ref = String(value('ref') ?? value('fileName') ?? '').trim()

        return {
          id: `excel-${index}-${globalThis.crypto?.randomUUID?.() ?? Date.now()}`,
          ref,
          supplier: String(value('supplier') ?? '').trim(),
          date: excelDateToInput(value('date')),
          status,
          amount: Number(value('amount')) || 0,
          fileName: String(value('fileName') ?? ''),
          fileLink: String(value('fileLink') ?? ''),
          paidDate: String(value('paidDate') ?? ''),
          proofLink: String(value('proofLink') ?? ''),
          nif: String(value('nif') ?? ''),
          documentType: String(value('documentType') ?? ''),
          atcud: String(value('atcud') ?? ''),
          base: String(value('base') ?? ''),
          iva: String(value('iva') ?? ''),
          sheetValues: [...row],
        }
      }).filter((invoice) => invoice.ref || invoice.supplier)

      setInvoices(importedInvoices)
      setSelectedInvoiceId('')
      setDriveWorkbook({
        fileId: selectedFile.id,
        fileName: selectedFile.name,
        sourceType,
        workbook,
        sheetName,
        headers: [...headers],
        prefixRows: rows.slice(0, headerRowIndex),
        columnIndexes,
      })
      setWorkspaceSuccess(`${importedInvoices.length} entrada(s) importada(s) de ${selectedFile.name}.`)
    } catch (error) {
      setWorkspaceError(error instanceof Error ? error.message : 'Não foi possível importar o Excel do Drive.')
    } finally {
      setImportingExcel(false)
    }
  }

  const handleSaveTable = async () => {
    const workspace = loadWorkspaceConfig()
    if (!driveWorkbook && !workspace) {
      setWorkspaceError('Importa um Excel do Drive ou configura primeiro o Google Workspace.')
      return
    }

    setSavingTable(true)
    setWorkspaceError('')
    setWorkspaceSuccess('')

    try {
      if (driveWorkbook) {
        const rows = buildDriveWorkbookRows(invoices, driveWorkbook, user.name)
        await persistDriveWorkbookRows(driveWorkbook, invoices, user.name)
        setWorkspaceSuccess(`${rows.length} entrada(s) guardada(s) em ${driveWorkbook.fileName}.`)
      } else if (workspace) {
        const rows = buildWorkspaceSheetRows(invoices, user.name)
        await saveInvoiceRows(workspace.spreadsheetId, rows)
        setWorkspaceSuccess(`${rows.length} fatura(s) guardada(s) nas folhas mensais do Google.`)
      }

      setActivities((current) => [{
        id: `act-${Date.now()}`,
        message: `Tabela sincronizada: ${invoices.length} fatura(s)`,
        timestamp: 'Agora',
      }, ...current])
    } catch (error) {
      setWorkspaceError(error instanceof Error ? error.message : 'Não foi possível guardar toda a tabela.')
    } finally {
      setSavingTable(false)
    }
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

        <div className="sidebar-card">
          <p className="card-label">Conta Google</p>
          <strong>{user.name}</strong>
          <span>{user.email}</span>
          <button type="button" className="account-button" onClick={handleSignOut} disabled={savingToGoogle}>
            Terminar sessão
          </button>
        </div>

        <div className="sidebar-card">
          <p className="card-label">Status Google</p>
          <strong>
            {workspaceReady
              ? `Estrutura ativa: ${workspaceConfigs.find((workspace) => workspace.id === selectedWorkspaceId)?.name ?? ''}`
              : 'Seleciona ou cria uma estrutura'}
          </strong>
          {workspaceConfigs.length > 0 ? (
            <label className="workspace-selector">
              <span>Estruturas disponíveis</span>
              <select
                value={selectedWorkspaceId}
                onChange={handleWorkspaceChange}
                disabled={workspaceLoading || refreshingWorkspaces || savingToGoogle || isParsingFiles || savingSuppliers}
              >
                {workspaceConfigs.map((workspace) => (
                  <option key={workspace.id} value={workspace.id}>{workspace.name}</option>
                ))}
              </select>
            </label>
          ) : (
            <span>Sem estruturas configuradas.</span>
          )}
          <button
            type="button"
            className="account-button"
            onClick={handleRefreshWorkspaces}
            disabled={workspaceLoading || refreshingWorkspaces || savingToGoogle || isParsingFiles || savingSuppliers}
          >
            {refreshingWorkspaces ? 'A atualizar…' : 'Atualizar estruturas'}
          </button>
          {user.role === 'admin' && (
            <button
              type="button"
              className="account-button"
              onClick={() => {
                setWorkspaceError('')
                setShowCreateWorkspaceDialog(true)
              }}
              disabled={workspaceLoading || refreshingWorkspaces || savingToGoogle || isParsingFiles || savingSuppliers}
            >
              Criar nova estrutura
            </button>
          )}
          {workspaceError && <span className="workspace-error">{workspaceError}</span>}
          {workspaceSuccess && <span className="workspace-success">{workspaceSuccess}</span>}
          {lastUploadedDriveFile && (
            <a className="drive-file-link" href={lastUploadedDriveFile.url} target="_blank" rel="noreferrer">
              Abrir {lastUploadedDriveFile.name} no Drive
            </a>
          )}
        </div>
      </aside>

      <main className="main-panel">
        <header className="topbar">
          <div>
            <p className="eyebrow">
              {workspaceConfigs.find((workspace) => workspace.id === selectedWorkspaceId)?.name ?? 'Visão geral'}
            </p>
            <h2>Controlo de faturação</h2>
          </div>

          <div className="topbar-actions">
            <button type="button" className="secondary-button" onClick={handleBrowseExcelFiles} disabled={loadingExcelFiles}>
              {loadingExcelFiles ? 'A procurar…' : 'Procurar Excel'}
            </button>
            <button type="button" className="secondary-button" onClick={handleSaveTable} disabled={savingTable}>
              {savingTable ? 'A guardar tabela…' : 'Guardar tudo'}
            </button>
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
            </div>

            {driveExcelFiles.length > 0 && (
              <div className="excel-import-controls">
                <select
                  aria-label="Ficheiro Excel do Drive"
                  value={selectedExcelFileId}
                  onChange={(event) => setSelectedExcelFileId(event.target.value)}
                >
                  {driveExcelFiles.map((file) => (
                    <option key={file.id} value={file.id}>{file.name}</option>
                  ))}
                </select>
                <button type="button" className="secondary-button small-button" onClick={handleImportExcel} disabled={importingExcel || !selectedExcelFileId}>
                  {importingExcel ? 'A importar…' : 'Importar Excel'}
                </button>
                {driveWorkbook && <span>Em edição: {driveWorkbook.fileName}</span>}
              </div>
            )}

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

            <div className="invoice-table-scroll">
              <table className="invoice-table">
                <thead>
                  <tr>
                    <th>NIF</th>
                    <th>
                      <button type="button" className="sort-button" onClick={() => handleSort('supplier')}>
                        Nome
                      </button>
                    </th>
                    <th>
                      <button type="button" className="sort-button" onClick={() => handleSort('ref')}>
                        N.º da fatura
                      </button>
                    </th>
                    <th>
                      <button type="button" className="sort-button" onClick={() => handleSort('date')}>
                        Data
                      </button>
                    </th>
                    <th>
                      <button type="button" className="sort-button" onClick={() => handleSort('amount')}>
                        Valor
                      </button>
                    </th>
                    <th>Estado</th>
                  </tr>
                </thead>
                <tbody>
                  {visibleInvoices.length === 0 ? (
                    <tr>
                      <td colSpan={6} className="empty-state">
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
                            value={invoice.nif ?? ''}
                            onClick={(event) => event.stopPropagation()}
                            onChange={(event) => updateInvoiceField(invoice.id, 'nif', event.target.value)}
                            aria-label={`NIF do fornecedor ${invoice.supplier}`}
                          />
                        </td>
                        <td>
                          <input
                            className="inline-edit-input"
                            type="text"
                            value={invoice.supplier}
                            onClick={(event) => event.stopPropagation()}
                            onChange={(event) => updateInvoiceField(invoice.id, 'supplier', event.target.value)}
                            aria-label={`Nome do fornecedor da fatura ${invoice.ref}`}
                          />
                        </td>
                        <td>
                          <input
                            className="inline-edit-input"
                            type="text"
                            value={invoice.ref}
                            onClick={(event) => event.stopPropagation()}
                            onChange={(event) => updateInvoiceField(invoice.id, 'ref', event.target.value)}
                            aria-label="Número da fatura"
                          />
                        </td>
                        <td>
                          <input
                            className="inline-edit-input"
                            type="date"
                            value={invoice.date}
                            onClick={(event) => event.stopPropagation()}
                            onChange={(event) => updateInvoiceField(invoice.id, 'date', event.target.value)}
                            aria-label={`Data de emissão da fatura ${invoice.ref}`}
                          />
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
                              aria-label={`Valor da fatura ${invoice.ref}`}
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
                            aria-label={`Alterar estado da fatura ${invoice.ref}`}
                          >
                            {statusOptions.map((status) => (
                              <option key={status} value={status}>
                                {status}
                              </option>
                            ))}
                          </select>
                        </td>
                      </tr>
                    ))
                  )}
                </tbody>
              </table>
            </div>
          </article>

          <article className="panel panel-side">
            <div className="panel-header compact">
              <div>
                <p className="eyebrow">Ações rápidas</p>
                <h3>Enviar fatura</h3>
              </div>
            </div>

            <form ref={formRef} className="invoice-form" onSubmit={handleSubmit}>
              <div className="field-grid">
                <div className="compact-actions">
                  <button
                    type="button"
                    className="secondary-button"
                    onClick={() => fileInputRef.current?.click()}
                    disabled={savingToGoogle || isParsingFiles || savingSuppliers || newSuppliers.length > 0}
                  >
                    Escolher ficheiros
                  </button>
                </div>

                <input
                  ref={fileInputRef}
                  type="file"
                  accept="image/*,.pdf"
                  multiple
                  disabled={savingToGoogle || isParsingFiles || savingSuppliers || newSuppliers.length > 0}
                  className="sr-only"
                  onChange={handleImageUpload}
                />

                {invoiceFiles.length > 0 && (
                  <div className="selected-file-name">
                    <p>
                      {invoiceFiles.length === 1
                        ? '1 ficheiro selecionado:'
                        : `${invoiceFiles.length} ficheiros selecionados:`}
                    </p>
                    <ul>
                      {invoiceFiles.map((file, index) => (
                        <li key={`${file.name}-${index}`}>{file.name}</li>
                      ))}
                    </ul>
                  </div>
                )}

                {isParsingFiles && <p>A ler os QR e a verificar os fornecedores…</p>}
                {supplierLookupError && <div className="warning-banner">{supplierLookupError}</div>}
                {fileReadError && <div className="warning-banner warning-alert">{fileReadError}</div>}

                {duplicateWarning && <div className="warning-banner warning-alert">{duplicateWarning}</div>}

                {qrValidation.errors.length > 0 && (
                  <div className="warning-banner">
                    {qrValidation.errors.map((message, index) => (
                      <div key={`${message}-${index}`}>{message}</div>
                    ))}
                  </div>
                )}

                {qrValidation.warnings.length > 0 && (
                  <div className="warning-banner warning-alert">
                    {qrValidation.warnings.map((message, index) => (
                      <div key={`${message}-${index}`}>{message}</div>
                    ))}
                  </div>
                )}

                <p>
                  {isParsingFiles
                    ? 'A preparar os ficheiros selecionados…'
                    : 'Seleciona uma imagem ou PDF. Os dados detetados por QR são preenchidos automaticamente.'}
                </p>
              </div>

              <div className="form-actions">
                <button
                  type="submit"
                  className="primary-button full-width"
                  disabled={
                    savingToGoogle ||
                    isParsingFiles ||
                    savingSuppliers ||
                    Boolean(supplierLookupError) ||
                    newSuppliers.length > 0 ||
                    !invoiceFiles.length
                  }
                >
                  {savingToGoogle ? 'A enviar ficheiros…' : 'Enviar faturas'}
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
                  {selectedInvoice.fileLink && (
                    <a className="invoice-drive-link" href={selectedInvoice.fileLink} target="_blank" rel="noreferrer">
                      Abrir ficheiro da fatura no Drive
                    </a>
                  )}
                  {selectedInvoice.proofLink && (
                    <a className="invoice-drive-link" href={selectedInvoice.proofLink} target="_blank" rel="noreferrer">
                      Abrir comprovativo no Drive
                    </a>
                  )}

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
                    <label className="secondary-button small-button proof-upload-button">
                      {selectedInvoice.proofLink ? 'Substituir comprovativo' : 'Adicionar comprovativo'}
                      <input
                        ref={proofInputRef}
                        type="file"
                        accept="image/*,.pdf"
                        className="sr-only"
                        onChange={handleProofUpload}
                      />
                    </label>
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
      {showManualInvoiceDialog && (
        <div className="supplier-modal-backdrop">
          <section className="supplier-modal" role="dialog" aria-modal="true" aria-labelledby="manual-invoice-modal-title">
            <p className="eyebrow">Leitura do QR</p>
            <h2 id="manual-invoice-modal-title">Completar dados da fatura</h2>
            <p>Preenche o NIF do fornecedor, o número da fatura e a data de emissão para cada ficheiro indicado.</p>
            <div className="supplier-modal-fields">
              {manualInvoiceIndexes.map((index) => {
                const file = invoiceFiles[index]
                const fields = invoiceQrFields[index]?.[0]
                if (!file || !fields) return null

                return (
                  <div key={`${file.name}-${index}`} className="manual-invoice-entry">
                    <strong>{file.name}</strong>
                    <label className="field">
                      <span>NIF do fornecedor</span>
                      <input
                        type="text"
                        inputMode="numeric"
                        maxLength={9}
                        required
                        value={normalizeNif(fields.nif ?? '')}
                        onChange={(event) =>
                          updateManualInvoiceField(index, 'nif', event.target.value.replace(/\D/g, '').slice(0, 9))}
                      />
                    </label>
                    <label className="field">
                      <span>N.º da fatura</span>
                      <input
                        type="text"
                        required
                        value={fields.documentNumber ?? ''}
                        onChange={(event) =>
                          updateManualInvoiceField(index, 'documentNumber', event.target.value)}
                      />
                    </label>
                    <label className="field">
                      <span>Data de emissão</span>
                      <input
                        type="date"
                        required
                        value={fields.date ?? ''}
                        onChange={(event) =>
                          updateManualInvoiceField(index, 'date', event.target.value)}
                      />
                    </label>
                  </div>
                )
              })}
            </div>
            {workspaceError && <div className="warning-banner">{workspaceError}</div>}
            <div className="supplier-modal-actions">
              <button
                type="button"
                className="secondary-button"
                onClick={handleCancelSupplierEntry}
                disabled={isParsingFiles}
              >
                Cancelar envio
              </button>
              <button
                type="button"
                className="primary-button"
                onClick={handleManualInvoiceDialogContinue}
                disabled={
                  isParsingFiles ||
                  manualInvoiceIndexes.some((index) =>
                    !hasRequiredInvoiceDetails(invoiceQrFields[index]?.[0] ?? { raw: {} }))
                }
              >
                Continuar
              </button>
            </div>
          </section>
        </div>
      )}
      {newSuppliers.length > 0 && !showManualInvoiceDialog && (
        <div className="supplier-modal-backdrop">
          <section className="supplier-modal" role="dialog" aria-modal="true" aria-labelledby="supplier-modal-title">
            <p className="eyebrow">Novo fornecedor</p>
            <h2 id="supplier-modal-title">Associar NIF a fornecedor</h2>
            <p>Indica o nome de cada fornecedor para o adicionar à lista.</p>
            <div className="supplier-modal-fields">
              {newSuppliers.map((entry, index) => (
                <label key={entry.nif} className="field">
                  <span>NIF {entry.nif}</span>
                  <input
                    type="text"
                    value={entry.supplier}
                    autoFocus={index === 0}
                    onChange={(event) => {
                      setNewSuppliers((current) => current.map((supplier) =>
                        supplier.nif === entry.nif ? { ...supplier, supplier: event.target.value } : supplier,
                      ))
                      setWorkspaceError('')
                    }}
                    placeholder="Nome do fornecedor"
                  />
                </label>
              ))}
            </div>
            {workspaceError && <div className="warning-banner">{workspaceError}</div>}
            <div className="supplier-modal-actions">
              <button
                type="button"
                className="secondary-button"
                onClick={handleCancelSupplierEntry}
                disabled={savingSuppliers}
              >
                Cancelar envio
              </button>
              <button
                type="button"
                className="primary-button"
                onClick={handleSaveNewSuppliers}
                disabled={savingSuppliers || newSuppliers.some((entry) => !entry.supplier.trim())}
              >
                {savingSuppliers ? 'A guardar…' : 'Adicionar fornecedores'}
              </button>
            </div>
          </section>
        </div>
      )}
      {showCreateWorkspaceDialog && user.role === 'admin' && (
        <div className="supplier-modal-backdrop">
          <section className="supplier-modal" role="dialog" aria-modal="true" aria-labelledby="workspace-modal-title">
            <p className="eyebrow">Google Drive</p>
            <h2 id="workspace-modal-title">Criar nova estrutura</h2>
            <p>
              Será criada em <strong>Faturas/{newWorkspaceName.trim() || 'nome da estrutura'}</strong> com pastas
              para faturas e comprovativos, e uma folha “Faturas excel”.
            </p>
            <label className="field">
              <span>Nome da estrutura</span>
              <input
                type="text"
                value={newWorkspaceName}
                onChange={(event) => {
                  setNewWorkspaceName(event.target.value)
                  setWorkspaceError('')
                }}
                placeholder="Ex.: Empresa A"
                autoFocus
              />
            </label>
            {workspaceError && <div className="warning-banner">{workspaceError}</div>}
            <div className="supplier-modal-actions">
              <button
                type="button"
                className="secondary-button"
                onClick={() => {
                  setShowCreateWorkspaceDialog(false)
                  setWorkspaceError('')
                }}
                disabled={workspaceLoading || refreshingWorkspaces}
              >
                Cancelar
              </button>
              <button
                type="button"
                className="primary-button"
                onClick={handleCreateWorkspace}
                disabled={workspaceLoading || refreshingWorkspaces || !newWorkspaceName.trim()}
              >
                {workspaceLoading ? 'A criar…' : 'Criar estrutura'}
              </button>
            </div>
          </section>
        </div>
      )}
    </div>
  )
}

export default App
