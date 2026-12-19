import { type ChangeEvent, useEffect, useMemo, useRef, useState } from 'react'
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
  appendSharedSuppliers,
  clearGoogleAccessToken,
  downloadDriveFile,
  ensureInvoiceFolder,
  listGoogleWorkspaceConfigs,
  listExcelFilesInDrive,
  loadInvoiceRows,
  loadSharedSuppliers,
  loadSupplierRows,
  loadWorkspaceConfig,
  loadWorkspaceConfigs,
  readDriveSpreadsheet,
  saveInvoiceRows,
  selectWorkspaceConfig,
  setupGoogleWorkspace,
  updateDriveFile,
  updateSharedSupplier,
  updateDriveSpreadsheet,
  uploadFileToDrive,
  uploadWorkbookToDrive,
  type DriveExcelFile,
  type GoogleWorkspaceConfig,
  type SupplierRecord,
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

type InvoiceQueueResult = {
  fileName: string
  status: 'saved' | 'skipped' | 'failed'
  invoiceCount: number
  message: string
}

type SupplierPromptResult = {
  suppliers: Array<{ nif: string; supplier: string }>
  error?: string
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

const statusOptions: InvoiceStatus[] = ['Pendente', 'Paga', 'Em revisão', 'Duplicada']
const allStatusFilters = ['Todas', ...statusOptions] as const

type StatusFilter = typeof allStatusFilters[number]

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

const createQrReaders = () => ({
  standard: new BrowserQRCodeReader(new Map([[DecodeHintType.TRY_HARDER, true]])),
  pureBarcode: new BrowserQRCodeReader(new Map([
    [DecodeHintType.TRY_HARDER, true],
    [DecodeHintType.PURE_BARCODE, true],
  ])),
})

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
  const [monthFilter, setMonthFilter] = useState('')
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
  const [invoiceQrFields, setInvoiceQrFields] = useState<InvoiceQrFields[]>([])
  const [manualInvoiceIndexes, setManualInvoiceIndexes] = useState<number[]>([])
  const [isProcessingQueue, setIsProcessingQueue] = useState(false)
  const [queueProgress, setQueueProgress] = useState<{ current: number; total: number; fileName: string } | null>(null)
  const [queueResults, setQueueResults] = useState<InvoiceQueueResult[]>([])
  const [currentQueueFileName, setCurrentQueueFileName] = useState('')
  const [newSuppliers, setNewSuppliers] = useState<Array<{ nif: string; supplier: string }>>([])
  const [supplierLookupError, setSupplierLookupError] = useState('')
  const [supplierRecords, setSupplierRecords] = useState<SupplierRecord[]>([])
  const [showSupplierManager, setShowSupplierManager] = useState(false)
  const [supplierSearch, setSupplierSearch] = useState('')
  const [supplierDraft, setSupplierDraft] = useState({ nif: '', supplier: '' })
  const [editingSupplierId, setEditingSupplierId] = useState('')
  const [supplierDirectoryError, setSupplierDirectoryError] = useState('')
  const [loadingSupplierDirectory, setLoadingSupplierDirectory] = useState(false)
  const [savingSupplierDirectory, setSavingSupplierDirectory] = useState(false)
  const [importingLegacySuppliers, setImportingLegacySuppliers] = useState(false)
  const [isParsingFiles, setIsParsingFiles] = useState(false)
  const [savingSuppliers, setSavingSuppliers] = useState(false)
  const [savingToGoogle, setSavingToGoogle] = useState(false)
  const [savingTable, setSavingTable] = useState(false)
  const [editingInvoice, setEditingInvoice] = useState<Invoice | null>(null)
  const formRef = useRef<HTMLFormElement | null>(null)
  const fileInputRef = useRef<HTMLInputElement | null>(null)
  const googleButtonRef = useRef<HTMLDivElement | null>(null)
  const queueActiveRef = useRef(false)
  const manualInvoiceResolverRef = useRef<((fields: InvoiceQrFields[] | null) => void) | null>(null)
  const supplierResolverRef = useRef<((result: SupplierPromptResult | null) => void) | null>(null)

  const handleSignOut = () => {
    if (queueActiveRef.current) return
    clearGoogleAccessToken()
    signOut()
  }

  const monthFilterOptions = useMemo(() => {
    const months = new Set(
      invoices
        .map((invoice) => invoice.date.slice(0, 7))
        .filter((month) => /^\d{4}-(0[1-9]|1[0-2])$/.test(month)),
    )
    if (monthFilter) months.add(monthFilter)

    const formatter = new Intl.DateTimeFormat('pt-PT', { month: 'long', year: 'numeric' })
    return [...months].sort((left, right) => right.localeCompare(left)).map((month) => {
      const label = formatter.format(new Date(`${month}-01T00:00:00`))
      return { value: month, label: label[0].toLocaleUpperCase('pt-PT') + label.slice(1) }
    })
  }, [invoices, monthFilter])
  const monthFilteredInvoices = useMemo(
    () => monthFilter
      ? invoices.filter((invoice) => invoice.date.startsWith(monthFilter))
      : invoices,
    [invoices, monthFilter],
  )
  const summaryCards = useMemo(() => buildSummaryCards(monthFilteredInvoices), [monthFilteredInvoices])
  const visibleInvoices = useMemo(() => {
    const normalizedSearch = searchTerm.trim().toLowerCase()

    const filtered = monthFilteredInvoices.filter((invoice) => {
      const matchesSearch =
        normalizedSearch.length === 0 ||
        invoice.ref.toLowerCase().includes(normalizedSearch) ||
        invoice.supplier.toLowerCase().includes(normalizedSearch)

      const matchesStatus = statusFilter === 'Todas' || invoice.status === statusFilter

      return matchesSearch && matchesStatus
    })

    return [...filtered].sort((left, right) => {
      const statusOrder = statusOptions.indexOf(left.status) - statusOptions.indexOf(right.status)
      if (statusOrder !== 0) return statusOrder

      const nifOrder = (left.nif ?? '').localeCompare(right.nif ?? '', 'pt-PT', { numeric: true })
      if (nifOrder !== 0) return nifOrder

      return (new Date(right.date).getTime() || 0) - (new Date(left.date).getTime() || 0)
    })
  }, [monthFilteredInvoices, searchTerm, statusFilter])
  const visibleSupplierRecords = useMemo(() => {
    const query = supplierSearch.trim().toLocaleLowerCase()
    return supplierRecords.filter((supplier) =>
      supplier.nif.includes(query) || supplier.supplier.toLocaleLowerCase().includes(query),
    )
  }, [supplierRecords, supplierSearch])
  const decodeQrFromPdf = async (file: File): Promise<string[]> => {
    const readers = createQrReaders()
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

        qrCandidates.push(...decodeQrCodesFromCanvas(canvas, readers.standard, [readers.pureBarcode]))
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

      const readers = createQrReaders()
      return decodeQrCodesFromCanvas(canvas, readers.standard, [readers.pureBarcode])
    } finally {
      URL.revokeObjectURL(imageUrl)
    }
  }

  const requestManualInvoiceDetails = (
    fileName: string,
    fields: InvoiceQrFields[],
    indexes: number[],
  ) => new Promise<InvoiceQrFields[] | null>((resolve) => {
    manualInvoiceResolverRef.current = resolve
    setCurrentQueueFileName(fileName)
    setInvoiceQrFields(fields)
    setManualInvoiceIndexes(indexes)
    setShowManualInvoiceDialog(true)
  })

  const requestSupplierDetails = (suppliers: Array<{ nif: string; supplier: string }>) =>
    new Promise<SupplierPromptResult | null>((resolve) => {
      supplierResolverRef.current = resolve
      setNewSuppliers(suppliers)
    })

  const processInvoiceQueue = async (files: File[]) => {
    const results: InvoiceQueueResult[] = []
    let nextInvoices = [...invoices]
    let knownSuppliers: Record<string, string> = {}
    let invoiceFolderId = ''
    const workspace = loadWorkspaceConfig()

    const sharedSuppliers = await loadSharedSuppliers(false, user?.role === 'admin')
    for (const supplier of sharedSuppliers) {
      knownSuppliers[normalizeNif(supplier.nif)] = supplier.supplier
    }
    for (const [fileIndex, file] of files.entries()) {
      setQueueProgress({ current: fileIndex + 1, total: files.length, fileName: file.name })
      setCurrentQueueFileName(file.name)
      setIsParsingFiles(true)
      setFileReadError('')
      setWorkspaceError('')
      let uploadedFileUrl = ''
      let savedInvoiceCount = 0

      try {
        if (!user) throw new Error('Inicia sessão antes de processar faturas.')
        if (!workspace && !driveWorkbook) {
          throw new Error('Importa uma folha Excel do Drive ou configura o Google Workspace antes de guardar.')
        }

        let fieldsForFile: InvoiceQrFields[]
        const qrErrors: string[] = []
        const qrWarnings: string[] = []
        try {
          const isPdf = file.type === 'application/pdf' || file.name.toLowerCase().endsWith('.pdf')
          const qrTexts = isPdf ? await decodeQrFromPdf(file) : await decodeQrFromImage(file)
          fieldsForFile = selectInvoiceQrCandidates(qrTexts).map((qrText) => {
            const result = parseInvoiceQr(qrText)
            qrErrors.push(...result.errors)
            qrWarnings.push(...result.warnings)
            return result.fields
          })
          if (!fieldsForFile.length) fieldsForFile = [{ raw: {} }]
        } catch (error) {
          console.error(`Não foi possível ler o QR de ${file.name}:`, error)
          fieldsForFile = [{ raw: {} }]
          setFileReadError(`Não foi possível ler um QR neste ficheiro. Preenche os dados manualmente.`)
        } finally {
          setIsParsingFiles(false)
        }

        setQrValidation({ errors: qrErrors, warnings: qrWarnings })
        setInvoiceQrFields(fieldsForFile)
        const missingIndexes = fieldsForFile.flatMap((fields, index) =>
          hasRequiredInvoiceDetails(fields) ? [] : [index],
        )

        if (missingIndexes.length) {
          setFileReadError('Completa os dados obrigatórios deste ficheiro para continuar.')
          const completedFields = await requestManualInvoiceDetails(file.name, fieldsForFile, missingIndexes)
          if (!completedFields) {
            results.push({
              fileName: file.name,
              status: 'skipped',
              invoiceCount: 0,
              message: 'Ficheiro ignorado; os dados não foram completados.',
            })
            setQueueResults([...results])
            continue
          }
          fieldsForFile = completedFields
          setInvoiceQrFields(completedFields)
          setManualInvoiceIndexes([])
          setFileReadError('')
        }

        const missingNifs = [...new Set(
          fieldsForFile
            .map((fields) => normalizeNif(fields.nif ?? ''))
            .filter((nif) => /^\d{9}$/.test(nif) && !knownSuppliers[nif]),
        )]
        if (missingNifs.length) {
          const supplierResult = await requestSupplierDetails(
            missingNifs.map((nif) => ({ nif, supplier: '' })),
          )
          if (!supplierResult) {
            results.push({
              fileName: file.name,
              status: 'skipped',
              invoiceCount: 0,
              message: 'Ficheiro ignorado; a associação do fornecedor foi cancelada.',
            })
            setQueueResults([...results])
            continue
          }
          if (supplierResult.error) throw new Error(supplierResult.error)

          for (const supplier of supplierResult.suppliers) {
            knownSuppliers[normalizeNif(supplier.nif)] = supplier.supplier
          }
        }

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
        let skippedDuplicates = 0

        for (const fields of fieldsForFile) {
          const ref = fields.documentNumber?.trim() || fileReference || 'Fatura sem referência'
          const supplier = knownSuppliers[normalizeNif(fields.nif ?? '')] || 'Por identificar'
          const date = fields.date || new Date().toISOString().slice(0, 10)
          const amount = fields.amount ?? 0
          const duplicateMatch = findDuplicateInvoice(invoicesForDuplicateCheck, { ref, supplier, date, amount })

          if (duplicateMatch) {
            const duplicateReference = duplicateMatch.ref || duplicateMatch.supplier || 'sem referência'
            const shouldInsert = window.confirm(
              `Já existe uma fatura semelhante (${duplicateReference}). Queres inseri-la mesmo assim?`,
            )
            if (!shouldInsert) {
              skippedDuplicates += 1
              continue
            }
          }

          acceptedCandidates.push({ fields, ref, supplier, date, amount, duplicateMatch })
          invoicesForDuplicateCheck.push({ ref, supplier, date, amount })
        }

        if (!acceptedCandidates.length) {
          results.push({
            fileName: file.name,
            status: 'skipped',
            invoiceCount: 0,
            message: 'Ficheiro ignorado por duplicado.',
          })
          setQueueResults([...results])
          continue
        }

        setSavingToGoogle(true)
        if (!invoiceFolderId) invoiceFolderId = await ensureInvoiceFolder(workspace)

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
        uploadedFileUrl = uploaded.webViewLink || `https://drive.google.com/open?id=${uploaded.id}`
        setLastUploadedDriveFile({ name: uploaded.name, url: uploadedFileUrl })

        const fileInvoices: Invoice[] = acceptedCandidates.map(
          ({ fields, ref, supplier, date, amount, duplicateMatch }, index) => ({
            id: globalThis.crypto?.randomUUID?.() ?? `INV-${Date.now()}-${fileIndex}-${index}`,
            ref,
            supplier,
            date,
            status: duplicateMatch ? 'Duplicada' : 'Pendente',
            amount,
            fileName,
            fileLink: uploadedFileUrl,
            nif: fields.nif,
            documentType: fields.documentType,
            atcud: fields.atcud,
            base: fields.base === undefined ? '' : String(fields.base),
            iva: fields.iva === undefined ? '' : String(fields.iva),
          }),
        )

        if (driveWorkbook) {
          const candidateInvoices = [...fileInvoices, ...nextInvoices]
          await persistDriveWorkbookRows(driveWorkbook, candidateInvoices, user.name)
          nextInvoices = candidateInvoices
          savedInvoiceCount = fileInvoices.length
        } else if (workspace) {
          for (const [candidateIndex, invoice] of fileInvoices.entries()) {
            const fields = acceptedCandidates[candidateIndex].fields
            await appendInvoiceRow(workspace.spreadsheetId, [
              fileName,
              uploadedFileUrl,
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
            savedInvoiceCount += 1
            setInvoices(nextInvoices)
          }
        }

        setInvoices(nextInvoices)
        results.push({
          fileName: file.name,
          status: 'saved',
          invoiceCount: savedInvoiceCount,
          message: skippedDuplicates
            ? `${savedInvoiceCount} fatura(s) gravada(s); ${skippedDuplicates} duplicada(s) ignorada(s).`
            : `${savedInvoiceCount} fatura(s) gravada(s).`,
        })
      } catch (error) {
        console.error(`Erro ao processar ${file.name}:`, error)
        const errorMessage = error instanceof Error ? error.message : 'Não foi possível processar este ficheiro.'
        results.push({
          fileName: file.name,
          status: 'failed',
          invoiceCount: savedInvoiceCount,
          message: uploadedFileUrl
            ? `${errorMessage} O ficheiro foi carregado para o Drive: ${uploadedFileUrl}`
            : errorMessage,
        })
        setInvoices(nextInvoices)
      } finally {
        setIsParsingFiles(false)
        setSavingToGoogle(false)
        setInvoiceQrFields([])
        setManualInvoiceIndexes([])
        setShowManualInvoiceDialog(false)
        setNewSuppliers([])
        setQueueResults([...results])
      }
    }

    const savedCount = results.reduce((total, result) => total + result.invoiceCount, 0)
    const skippedCount = results.filter((result) => result.status === 'skipped').length
    const failedCount = results.filter((result) => result.status === 'failed').length
    setInvoiceQrFields([])
    setManualInvoiceIndexes([])
    setSupplierLookupError('')
    setQueueProgress(null)
    setCurrentQueueFileName('')
    setQueueResults(results)
    setWorkspaceError(failedCount ? `${failedCount} ficheiro(s) não foram processados; consulta o resumo.` : '')
    setWorkspaceSuccess(
      `${savedCount} fatura(s) gravada(s), ${skippedCount} ficheiro(s) ignorado(s), ${failedCount} com erro.`,
    )
    setIsProcessingQueue(false)
    queueActiveRef.current = false
  }

  const handleImageUpload = (event: ChangeEvent<HTMLInputElement>) => {
    const files = Array.from(event.target.files ?? [])
    event.target.value = ''
    if (!files.length || queueActiveRef.current) return

    queueActiveRef.current = true
    setInvoiceQrFields([])
    setManualInvoiceIndexes([])
    setShowManualInvoiceDialog(false)
    setNewSuppliers([])
    setSupplierLookupError('')
    setIsProcessingQueue(true)
    setQueueProgress({ current: 1, total: files.length, fileName: files[0].name })
    setQueueResults([])
    setDuplicateWarning('')
    setQrValidation({ errors: [], warnings: [] })
    setFileReadError('')
    setWorkspaceError('')
    setWorkspaceSuccess('')
    void processInvoiceQueue(files)
      .catch((error: unknown) => {
        console.error('Erro inesperado ao processar a fila de faturas:', error)
        setWorkspaceError(
          error instanceof Error ? `A fila foi interrompida: ${error.message}` : 'A fila de faturas foi interrompida.',
        )
        setWorkspaceSuccess('')
      })
      .finally(() => {
        setIsParsingFiles(false)
        setSavingToGoogle(false)
        setInvoiceQrFields([])
        setManualInvoiceIndexes([])
        setShowManualInvoiceDialog(false)
        setNewSuppliers([])
        setSupplierLookupError('')
        setQueueProgress(null)
        setCurrentQueueFileName('')
        setIsProcessingQueue(false)
        queueActiveRef.current = false
      })
  }

  const handleSaveNewSuppliers = async () => {
    const suppliers = newSuppliers.map(({ nif, supplier }) => ({ nif, supplier: supplier.trim() }))
    if (suppliers.some(({ nif, supplier }) => !/^\d{9}$/.test(nif) || !supplier)) {
      setWorkspaceError('Cada fornecedor deve ter um NIF de 9 dígitos e um nome.')
      return
    }

    setSavingSuppliers(true)
    setWorkspaceError('')
    try {
      await appendSharedSuppliers(suppliers, user?.role === 'admin')
      setNewSuppliers([])
      setSupplierLookupError('')
      setWorkspaceSuccess(`${suppliers.length} fornecedor(es) adicionado(s) ao diretório partilhado.`)
      const resolve = supplierResolverRef.current
      supplierResolverRef.current = null
      resolve?.({ suppliers })
    } catch (error) {
      console.error('Erro ao guardar fornecedores:', error)
      const message = error instanceof Error ? error.message : 'Não foi possível guardar os fornecedores.'
      setWorkspaceError(message)
      setSupplierLookupError(message)
      const resolve = supplierResolverRef.current
      supplierResolverRef.current = null
      setNewSuppliers([])
      resolve?.({ suppliers: [], error: message })
    } finally {
      setSavingSuppliers(false)
    }
  }

  const refreshSupplierDirectory = async () => {
    setLoadingSupplierDirectory(true)
    setSupplierDirectoryError('')
    try {
      const records = await loadSharedSuppliers(true, user?.role === 'admin')
      setSupplierRecords(records)
      return records
    } catch (error) {
      const message = error instanceof Error ? error.message : 'Não foi possível carregar os fornecedores.'
      setSupplierDirectoryError(message)
      throw error
    } finally {
      setLoadingSupplierDirectory(false)
    }
  }

  const handleOpenSupplierManager = () => {
    setShowSupplierManager(true)
    setSupplierDraft({ nif: '', supplier: '' })
    setEditingSupplierId('')
    void refreshSupplierDirectory()
  }

  const handleSaveSupplierRecord = async () => {
    const nif = normalizeNif(supplierDraft.nif)
    const supplier = supplierDraft.supplier.trim()
    if (!/^\d{9}$/.test(nif) || !supplier) {
      setSupplierDirectoryError('Indica um NIF com 9 dígitos e o nome do fornecedor.')
      return
    }

    setSavingSupplierDirectory(true)
    setSupplierDirectoryError('')
    try {
      if (editingSupplierId) {
        const currentSupplier = supplierRecords.find((record) => record.id === editingSupplierId)
        if (!currentSupplier) throw new Error('O fornecedor selecionado já não existe.')
        await updateSharedSupplier(
          editingSupplierId,
          { nif, supplier, is_active: currentSupplier.is_active },
          user?.role === 'admin',
        )
      } else {
        await appendSharedSuppliers([{ nif, supplier }], user?.role === 'admin')
      }

      await refreshSupplierDirectory()
      setSupplierDraft({ nif: '', supplier: '' })
      setEditingSupplierId('')
      setWorkspaceSuccess(editingSupplierId ? 'Fornecedor atualizado.' : 'Fornecedor adicionado ao diretório partilhado.')
    } catch (error) {
      setSupplierDirectoryError(error instanceof Error ? error.message : 'Não foi possível guardar o fornecedor.')
    } finally {
      setSavingSupplierDirectory(false)
    }
  }

  const handleToggleSupplierActive = async (record: SupplierRecord) => {
    if (record.is_active && !window.confirm(
      `Remover ${record.supplier} do diretório ativo? As faturas existentes não serão alteradas.`,
    )) {
      return
    }

    setSavingSupplierDirectory(true)
    setSupplierDirectoryError('')
    try {
      await updateSharedSupplier(
        record.id,
        { nif: record.nif, supplier: record.supplier, is_active: !record.is_active },
        user?.role === 'admin',
      )
      await refreshSupplierDirectory()
      setWorkspaceSuccess(record.is_active ? 'Fornecedor removido do diretório ativo.' : 'Fornecedor reativado.')
    } catch (error) {
      setSupplierDirectoryError(error instanceof Error ? error.message : 'Não foi possível atualizar o fornecedor.')
    } finally {
      setSavingSupplierDirectory(false)
    }
  }

  const handleImportLegacySuppliers = async () => {
    if (!workspaceConfigs.length) {
      setSupplierDirectoryError('Não há estruturas configuradas para importar.')
      return
    }

    setImportingLegacySuppliers(true)
    setSupplierDirectoryError('')
    try {
      const existingRecords = await loadSharedSuppliers(true, user?.role === 'admin')
      const existingByNif = new Map(existingRecords.map((record) => [record.nif, record]))
      const legacyNames = new Map<string, Map<string, string>>()
      let invalidRows = 0

      for (const workspace of workspaceConfigs) {
        const rows = await loadSupplierRows(workspace.spreadsheetId)
        for (const row of rows) {
          const nif = normalizeNif(row.nif)
          const supplier = row.supplier.trim()
          if (!/^\d{9}$/.test(nif) || !supplier) {
            invalidRows += 1
            continue
          }
          const names = legacyNames.get(nif) ?? new Map<string, string>()
          names.set(supplier.toLocaleLowerCase(), supplier)
          legacyNames.set(nif, names)
        }
      }

      const toInsert: Array<{ nif: string; supplier: string }> = []
      const toReactivate: SupplierRecord[] = []
      const conflicts: string[] = []

      for (const [nif, names] of legacyNames) {
        const matchingNames = [...names.values()]
        const existing = existingByNif.get(nif)
        if (matchingNames.length > 1) {
          conflicts.push(`${nif}: ${matchingNames.join(' / ')}`)
          continue
        }

        const legacyName = matchingNames[0]
        if (existing) {
          if (existing.supplier.trim().toLocaleLowerCase() !== legacyName.toLocaleLowerCase()) {
            conflicts.push(`${nif}: base "${existing.supplier}" / Excel "${legacyName}"`)
          } else if (!existing.is_active) {
            toReactivate.push(existing)
          }
          continue
        }

        toInsert.push({ nif, supplier: legacyName })
      }

      await appendSharedSuppliers(toInsert, user?.role === 'admin')
      for (const record of toReactivate) {
        await updateSharedSupplier(
          record.id,
          { nif: record.nif, supplier: record.supplier, is_active: true },
          user?.role === 'admin',
        )
      }
      await refreshSupplierDirectory()
      setWorkspaceSuccess(
        `${toInsert.length} fornecedor(es) importado(s), ${toReactivate.length} reativado(s) de ${workspaceConfigs.length} estrutura(s).`,
      )
      setSupplierDirectoryError([
        conflicts.length ? `Conflitos por rever: ${conflicts.join('; ')}.` : '',
        invalidRows ? `${invalidRows} linha(s) ignorada(s) por NIF ou nome inválido.` : '',
      ].filter(Boolean).join(' '))
    } catch (error) {
      setSupplierDirectoryError(error instanceof Error
        ? `A importação não foi concluída: ${error.message}`
        : 'A importação não foi concluída.')
    } finally {
      setImportingLegacySuppliers(false)
    }
  }

  const handleCancelSupplierEntry = () => {
    const resolveManual = manualInvoiceResolverRef.current
    const resolveSupplier = supplierResolverRef.current
    manualInvoiceResolverRef.current = null
    supplierResolverRef.current = null
    setShowManualInvoiceDialog(false)
    setNewSuppliers([])
    setSupplierLookupError('')
    setWorkspaceError('')
    resolveManual?.(null)
    resolveSupplier?.(null)
  }

  const updateManualInvoiceField = (
    index: number,
    field: 'nif' | 'documentNumber' | 'date',
    value: string,
  ) => {
    setInvoiceQrFields((current) =>
      current.map((fields, fieldsIndex) => fieldsIndex === index ? { ...fields, [field]: value } : fields),
    )
    setWorkspaceError('')
  }

  const handleManualInvoiceDialogContinue = () => {
    if (manualInvoiceIndexes.some((index) =>
      !hasRequiredInvoiceDetails(invoiceQrFields[index] ?? { raw: {} }),
    )) {
      setShowManualInvoiceDialog(true)
      setWorkspaceError('Preenche o NIF do fornecedor, o número da fatura e a data de emissão em cada ficheiro.')
      return
    }

    setShowManualInvoiceDialog(false)
    setWorkspaceError('')
    const resolve = manualInvoiceResolverRef.current
    manualInvoiceResolverRef.current = null
    resolve?.(invoiceQrFields)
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
            paidDate: excelDateToInput(row[5]),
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

  const handleStatusChange = (id: string, nextStatus: InvoiceStatus) => {
    setInvoices((current) =>
      current.map((invoice) =>
        invoice.id === id
          ? {
              ...invoice,
              status: nextStatus,
              paidDate: nextStatus === 'Paga'
                ? invoice.paidDate || new Date().toISOString().slice(0, 10)
                : '',
            }
          : invoice,
      ),
    )

  }

  const persistInvoiceList = async (updatedInvoices: Invoice[]) => {
    const workspace = loadWorkspaceConfig()
    if (!driveWorkbook && !workspace) {
      throw new Error('Importa um Excel do Drive ou configura primeiro o Google Workspace.')
    }

    if (driveWorkbook) {
      await persistDriveWorkbookRows(driveWorkbook, updatedInvoices, user.name)
    } else if (workspace) {
      await saveInvoiceRows(workspace.spreadsheetId, buildWorkspaceSheetRows(updatedInvoices, user.name))
    }
  }

  const handleEditInvoice = (invoice: Invoice) => {
    setEditingInvoice({ ...invoice })
  }

  const updateEditingInvoice = (field: keyof Invoice, value: string) => {
    setEditingInvoice((current) => {
      if (!current) return current
      if (field === 'amount') return { ...current, amount: Number(value) || 0 }
      if (field === 'status') return { ...current, status: value as InvoiceStatus }
      return { ...current, [field]: value }
    })
  }

  const handleSaveEditedInvoice = async () => {
    if (!editingInvoice) return
    if (!editingInvoice.ref.trim() || !editingInvoice.supplier.trim() || !editingInvoice.date) {
      setWorkspaceError('Preenche o fornecedor, o número da fatura e a data de emissão.')
      return
    }

    const amount = Number(editingInvoice.amount)
    if (!Number.isFinite(amount)) {
      setWorkspaceError('O valor da fatura não é válido.')
      return
    }

    const updatedInvoice = {
      ...editingInvoice,
      ref: editingInvoice.ref.trim(),
      supplier: editingInvoice.supplier.trim(),
      nif: editingInvoice.nif?.trim() ?? '',
      documentType: editingInvoice.documentType?.trim() ?? '',
      atcud: editingInvoice.atcud?.trim() ?? '',
      base: editingInvoice.base?.trim() ?? '',
      iva: editingInvoice.iva?.trim() ?? '',
      amount,
      paidDate: editingInvoice.status === 'Paga'
        ? editingInvoice.paidDate || new Date().toISOString().slice(0, 10)
        : '',
    }
    const updatedInvoices = invoices.map((invoice) =>
      invoice.id === updatedInvoice.id ? updatedInvoice : invoice,
    )

    setSavingTable(true)
    setWorkspaceError('')
    try {
      await persistInvoiceList(updatedInvoices)
      setInvoices(updatedInvoices)
      setEditingInvoice(null)
      setWorkspaceSuccess(`Fatura ${updatedInvoice.ref} atualizada.`)
    } catch (error) {
      setWorkspaceError(error instanceof Error ? error.message : 'Não foi possível atualizar a fatura.')
    } finally {
      setSavingTable(false)
    }
  }

  const handleDeleteInvoice = async (invoice: Invoice) => {
    if (!window.confirm(`Eliminar a fatura ${invoice.ref || invoice.supplier}? Esta ação não pode ser anulada.`)) {
      return
    }

    const updatedInvoices = invoices.filter((current) => current.id !== invoice.id)
    setSavingTable(true)
    setWorkspaceError('')
    try {
      await persistInvoiceList(updatedInvoices)
      setInvoices(updatedInvoices)
      setWorkspaceSuccess(`Fatura ${invoice.ref} eliminada.`)
    } catch (error) {
      setWorkspaceError(error instanceof Error ? error.message : 'Não foi possível eliminar a fatura.')
    } finally {
      setSavingTable(false)
    }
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
    if (queueActiveRef.current) return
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
    setSearchTerm('')
    setStatusFilter('Todas')
    setMonthFilter('')
    setInvoiceQrFields([])
    setManualInvoiceIndexes([])
    setShowManualInvoiceDialog(false)
    setNewSuppliers([])
    setSupplierLookupError('')
    setQrValidation({ errors: [], warnings: [] })
    setFileReadError('')
  }

  const handleRefreshWorkspaces = async () => {
    if (queueActiveRef.current) return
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
    if (queueActiveRef.current) return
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
      setSearchTerm('')
      setStatusFilter('Todas')
      setMonthFilter('')
      setInvoiceQrFields([])
      setManualInvoiceIndexes([])
      setShowManualInvoiceDialog(false)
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

  const handleProofUpload = async (invoiceId: string, event: ChangeEvent<HTMLInputElement>) => {
    const file = event.target.files?.[0]
    const invoiceToUpdate = invoices.find((invoice) => invoice.id === invoiceId)
    if (!file || !invoiceToUpdate) return

    let proofUploaded = false
    try {
      const workspace = loadWorkspaceConfig()
      if (!workspace) throw new Error('Configura primeiro a estrutura Google.')

      const safeInvoiceName = invoiceToUpdate.ref.replace(/[^a-zA-Z0-9_-]/g, '-')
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
        invoice.id === invoiceToUpdate.id ? { ...invoice, proofLink } : invoice,
      )
      setInvoices(updatedInvoices)

      if (driveWorkbook) {
        await persistDriveWorkbookRows(driveWorkbook, updatedInvoices, user.name)
      } else {
        await saveInvoiceRows(workspace.spreadsheetId, buildWorkspaceSheetRows(updatedInvoices, user.name))
      }

      setWorkspaceError('')
      setWorkspaceSuccess(`Comprovativo da fatura ${invoiceToUpdate.ref} guardado no Drive e no Excel.`)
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
          paidDate: excelDateToInput(value('paidDate')),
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
          <button type="button" className="account-button" onClick={handleSignOut} disabled={savingToGoogle || isProcessingQueue}>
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
                disabled={workspaceLoading || refreshingWorkspaces || savingToGoogle || isParsingFiles || savingSuppliers || isProcessingQueue}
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
            disabled={workspaceLoading || refreshingWorkspaces || savingToGoogle || isParsingFiles || savingSuppliers || isProcessingQueue}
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
              disabled={workspaceLoading || refreshingWorkspaces || savingToGoogle || isParsingFiles || savingSuppliers || isProcessingQueue}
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
            <button type="button" className="secondary-button" onClick={handleOpenSupplierManager}>
              Fornecedores
            </button>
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

              <label className="month-filter">
                <span>Mês e ano</span>
                <select
                  aria-label="Filtrar por mês e ano"
                  value={monthFilter}
                  onChange={(event) => setMonthFilter(event.target.value)}
                >
                  <option value="">Todos os meses</option>
                  {monthFilterOptions.map((month) => (
                    <option key={month.value} value={month.value}>{month.label}</option>
                  ))}
                </select>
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
                    <th>Fornecedor</th>
                    <th>Emissão</th>
                    <th>Valor (€)</th>
                    <th>Estado</th>
                    <th>Fatura</th>
                    <th>Comprovativo</th>
                    <th>NIF</th>
                    <th>N.º da fatura</th>
                    <th>Tipo doc.</th>
                    <th>Base (€)</th>
                    <th>IVA (€)</th>
                    <th>ATCUD</th>
                    <th>Pago em</th>
                    <th>Ações</th>
                  </tr>
                </thead>
                <tbody>
                  {visibleInvoices.length === 0 ? (
                    <tr>
                      <td colSpan={14} className="empty-state">
                        Nenhuma fatura encontrada com estes critérios.
                      </td>
                    </tr>
                  ) : (
                    visibleInvoices.map((invoice) => (
                      <tr
                        key={invoice.id}
                        className={`status-row-${getStatusClassName(invoice.status)}`}
                      >
                        <td data-label="Fornecedor">{invoice.supplier || '—'}</td>
                        <td data-label="Emissão">{invoice.date ? formatDate(invoice.date) : '—'}</td>
                        <td data-label="Valor (€)">{formatCurrency(invoice.amount)}</td>
                        <td data-label="Estado">
                          <select
                            className="status-select"
                            value={invoice.status}
                            onChange={(event) => {
                              const nextStatus = event.target.value as InvoiceStatus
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
                        <td data-label="Fatura">
                          <div className="invoice-row-actions">
                            {invoice.fileLink ? (
                              <a
                                className="invoice-row-link"
                                href={invoice.fileLink}
                                target="_blank"
                                rel="noreferrer"
                              >
                                Ver fatura ↗
                              </a>
                            ) : (
                              <span className="invoice-row-missing">Sem fatura</span>
                            )}
                          </div>
                        </td>
                        <td data-label="Comprovativo">
                          <div className="invoice-row-actions">
                            {invoice.proofLink ? (
                              <a
                                className="invoice-row-link"
                                href={invoice.proofLink}
                                target="_blank"
                                rel="noreferrer"
                              >
                                Ver comprovativo ↗
                              </a>
                            ) : (
                              <label className="invoice-row-upload">
                                Adicionar comprovativo
                                <input
                                  type="file"
                                  accept="image/*,.pdf"
                                  className="sr-only"
                                  onChange={(event) => handleProofUpload(invoice.id, event)}
                                  aria-label={`Adicionar comprovativo da fatura ${invoice.ref}`}
                                />
                              </label>
                            )}
                          </div>
                        </td>
                        <td data-label="NIF">{invoice.nif || '—'}</td>
                        <td data-label="N.º da fatura">{invoice.ref || '—'}</td>
                        <td data-label="Tipo doc.">{invoice.documentType || '—'}</td>
                        <td data-label="Base (€)">{invoice.base || '—'}</td>
                        <td data-label="IVA (€)">{invoice.iva || '—'}</td>
                        <td data-label="ATCUD">{invoice.atcud || '—'}</td>
                        <td data-label="Pago em">{invoice.paidDate ? formatDate(invoice.paidDate) : '—'}</td>
                        <td data-label="Ações">
                          <div className="invoice-row-actions invoice-row-icon-actions">
                            <button
                              type="button"
                              className="invoice-icon-button invoice-edit-button"
                              onClick={() => handleEditInvoice(invoice)}
                              title={`Editar fatura ${invoice.ref}`}
                              aria-label={`Editar fatura ${invoice.ref}`}
                              disabled={savingTable}
                            >
                              <span aria-hidden="true">✎</span>
                            </button>
                            <button
                              type="button"
                              className="invoice-icon-button invoice-delete-button"
                              onClick={() => void handleDeleteInvoice(invoice)}
                              title={`Eliminar fatura ${invoice.ref}`}
                              aria-label={`Eliminar fatura ${invoice.ref}`}
                              disabled={savingTable}
                            >
                              <span aria-hidden="true">×</span>
                            </button>
                          </div>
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

            <form ref={formRef} className="invoice-form">
              <div className="field-grid">
                <div className="compact-actions">
                  <button
                    type="button"
                    className="secondary-button"
                    onClick={() => fileInputRef.current?.click()}
                    disabled={isProcessingQueue || savingToGoogle || isParsingFiles || savingSuppliers || workspaceLoading || refreshingWorkspaces}
                  >
                    {isProcessingQueue
                      ? isParsingFiles
                        ? 'A ler QR…'
                        : savingSuppliers
                          ? 'A guardar fornecedor…'
                          : savingToGoogle
                            ? 'A guardar fatura…'
                            : 'A processar ficheiros…'
                      : 'Escolher ficheiros'}
                  </button>
                </div>

                <input
                  ref={fileInputRef}
                  type="file"
                  accept="image/*,.pdf"
                  multiple
                  disabled={isProcessingQueue || savingToGoogle || isParsingFiles || savingSuppliers || workspaceLoading || refreshingWorkspaces}
                  className="sr-only"
                  onChange={handleImageUpload}
                />

                {queueProgress && (
                  <div className="upload-queue-progress" role="status">
                    <strong>Ficheiro {queueProgress.current} de {queueProgress.total}</strong>
                    <span>{queueProgress.fileName}</span>
                    <progress
                      value={queueProgress.current}
                      max={queueProgress.total}
                      aria-label={`Ficheiro ${queueProgress.current} de ${queueProgress.total}`}
                    />
                  </div>
                )}

                {queueResults.length > 0 && (
                  <div className="upload-queue-results" role="status">
                    <strong>Resultado do processamento</strong>
                    <ul>
                      {queueResults.map((result, index) => (
                        <li key={`${result.fileName}-${index}`} className={`queue-result-${result.status}`}>
                          <span>{result.fileName}</span>
                          <small>
                            <strong>
                              {result.status === 'saved' ? 'Gravado.' : result.status === 'skipped' ? 'Ignorado.' : 'Erro.'}
                            </strong>
                            {' '}{result.message}
                          </small>
                        </li>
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
                    ? `A preparar ${currentQueueFileName}…`
                    : 'Seleciona uma ou várias imagens ou PDFs. Cada ficheiro será processado e gravado antes do seguinte.'}
                </p>
              </div>
            </form>

          </article>
        </section>
      </main>
      {showSupplierManager && (
        <div className="supplier-modal-backdrop">
          <section className="supplier-modal supplier-directory-modal" role="dialog" aria-modal="true" aria-labelledby="supplier-directory-title">
            <p className="eyebrow">Diretório partilhado</p>
            <h2 id="supplier-directory-title">Fornecedores</h2>
            <p>Esta lista é comum a todas as estruturas. Fornecedores removidos ficam inativos para preservar o histórico.</p>
            <div className="supplier-directory-form">
              <label className="field">
                <span>NIF</span>
                <input
                  type="text"
                  inputMode="numeric"
                  maxLength={9}
                  value={supplierDraft.nif}
                  onChange={(event) => {
                    setSupplierDraft((current) => ({ ...current, nif: event.target.value.replace(/\D/g, '').slice(0, 9) }))
                    setSupplierDirectoryError('')
                  }}
                  placeholder="9 dígitos"
                />
              </label>
              <label className="field">
                <span>Fornecedor</span>
                <input
                  type="text"
                  value={supplierDraft.supplier}
                  onChange={(event) => {
                    setSupplierDraft((current) => ({ ...current, supplier: event.target.value }))
                    setSupplierDirectoryError('')
                  }}
                  placeholder="Nome do fornecedor"
                />
              </label>
              <div className="supplier-directory-form-actions">
                <button
                  type="button"
                  className="primary-button"
                  onClick={() => void handleSaveSupplierRecord()}
                  disabled={savingSupplierDirectory || loadingSupplierDirectory}
                >
                  {savingSupplierDirectory ? 'A guardar…' : editingSupplierId ? 'Guardar edição' : 'Adicionar'}
                </button>
                {editingSupplierId && (
                  <button
                    type="button"
                    className="secondary-button"
                    onClick={() => {
                      setEditingSupplierId('')
                      setSupplierDraft({ nif: '', supplier: '' })
                      setSupplierDirectoryError('')
                    }}
                    disabled={savingSupplierDirectory}
                  >
                    Cancelar edição
                  </button>
                )}
              </div>
            </div>
            <div className="supplier-directory-toolbar">
              <label className="field">
                <span>Pesquisar por nome ou NIF</span>
                <input
                  type="search"
                  value={supplierSearch}
                  onChange={(event) => setSupplierSearch(event.target.value)}
                  placeholder="Pesquisar fornecedores"
                />
              </label>
              <button
                type="button"
                className="secondary-button"
                onClick={() => void handleImportLegacySuppliers()}
                disabled={importingLegacySuppliers || loadingSupplierDirectory || savingSupplierDirectory}
              >
                {importingLegacySuppliers ? 'A importar…' : 'Importar listas antigas'}
              </button>
            </div>
            {supplierDirectoryError && <div className="warning-banner" role="alert">{supplierDirectoryError}</div>}
            {loadingSupplierDirectory ? (
              <p role="status">A carregar fornecedores…</p>
            ) : (
              <div className="supplier-directory-list">
                {visibleSupplierRecords.length ? visibleSupplierRecords.map((record) => (
                  <div key={record.id} className={record.is_active ? 'supplier-directory-row' : 'supplier-directory-row inactive'}>
                    <div>
                      <strong>{record.supplier}</strong>
                      <span>{record.nif} · {record.is_active ? 'Ativo' : 'Inativo'}</span>
                    </div>
                    <div className="supplier-directory-row-actions">
                      <button
                        type="button"
                        className="secondary-button"
                        onClick={() => {
                          setEditingSupplierId(record.id)
                          setSupplierDraft({ nif: record.nif, supplier: record.supplier })
                          setSupplierDirectoryError('')
                        }}
                        disabled={savingSupplierDirectory}
                      >
                        Editar
                      </button>
                      <button
                        type="button"
                        className="secondary-button"
                        onClick={() => void handleToggleSupplierActive(record)}
                        disabled={savingSupplierDirectory}
                      >
                        {record.is_active ? 'Eliminar' : 'Reativar'}
                      </button>
                    </div>
                  </div>
                )) : (
                  <p>{supplierSearch ? 'Nenhum fornecedor corresponde à pesquisa.' : 'Ainda não há fornecedores no diretório.'}</p>
                )}
              </div>
            )}
            <div className="supplier-modal-actions">
              <button
                type="button"
                className="secondary-button"
                onClick={() => setShowSupplierManager(false)}
              >
                Fechar
              </button>
            </div>
          </section>
        </div>
      )}
      {editingInvoice && (
        <div className="supplier-modal-backdrop">
          <section className="supplier-modal" role="dialog" aria-modal="true" aria-labelledby="edit-invoice-modal-title">
            <p className="eyebrow">Editar fatura</p>
            <h2 id="edit-invoice-modal-title">{editingInvoice.ref || 'Dados da fatura'}</h2>
            <div className="supplier-modal-fields edit-invoice-grid">
              <label className="field">
                <span>Fornecedor</span>
                <input
                  type="text"
                  value={editingInvoice.supplier}
                  onChange={(event) => updateEditingInvoice('supplier', event.target.value)}
                />
              </label>
              <label className="field">
                <span>N.º da fatura</span>
                <input
                  type="text"
                  value={editingInvoice.ref}
                  onChange={(event) => updateEditingInvoice('ref', event.target.value)}
                />
              </label>
              <label className="field">
                <span>Data de emissão</span>
                <input
                  type="date"
                  value={editingInvoice.date}
                  onChange={(event) => updateEditingInvoice('date', event.target.value)}
                />
              </label>
              <label className="field">
                <span>Valor (€)</span>
                <input
                  type="number"
                  step="0.01"
                  value={editingInvoice.amount}
                  onChange={(event) => updateEditingInvoice('amount', event.target.value)}
                />
              </label>
              <label className="field">
                <span>Estado</span>
                <select
                  value={editingInvoice.status}
                  onChange={(event) => updateEditingInvoice('status', event.target.value)}
                >
                  {statusOptions.map((status) => (
                    <option key={status} value={status}>{status}</option>
                  ))}
                </select>
              </label>
              <label className="field">
                <span>NIF</span>
                <input
                  type="text"
                  inputMode="numeric"
                  value={editingInvoice.nif ?? ''}
                  onChange={(event) => updateEditingInvoice('nif', event.target.value.replace(/\D/g, '').slice(0, 9))}
                />
              </label>
              <label className="field">
                <span>Tipo de documento</span>
                <input
                  type="text"
                  value={editingInvoice.documentType ?? ''}
                  onChange={(event) => updateEditingInvoice('documentType', event.target.value)}
                />
              </label>
              <label className="field">
                <span>ATCUD</span>
                <input
                  type="text"
                  value={editingInvoice.atcud ?? ''}
                  onChange={(event) => updateEditingInvoice('atcud', event.target.value)}
                />
              </label>
              <label className="field">
                <span>Base (€)</span>
                <input
                  type="text"
                  value={editingInvoice.base ?? ''}
                  onChange={(event) => updateEditingInvoice('base', event.target.value)}
                />
              </label>
              <label className="field">
                <span>IVA (€)</span>
                <input
                  type="text"
                  value={editingInvoice.iva ?? ''}
                  onChange={(event) => updateEditingInvoice('iva', event.target.value)}
                />
              </label>
            </div>
            {workspaceError && <div className="warning-banner">{workspaceError}</div>}
            <div className="supplier-modal-actions">
              <button
                type="button"
                className="secondary-button"
                onClick={() => setEditingInvoice(null)}
                disabled={savingTable}
              >
                Cancelar
              </button>
              <button
                type="button"
                className="primary-button"
                onClick={() => void handleSaveEditedInvoice()}
                disabled={savingTable}
              >
                {savingTable ? 'A guardar…' : 'Guardar alterações'}
              </button>
            </div>
          </section>
        </div>
      )}
      {showManualInvoiceDialog && (
        <div className="supplier-modal-backdrop">
          <section className="supplier-modal" role="dialog" aria-modal="true" aria-labelledby="manual-invoice-modal-title">
            <p className="eyebrow">Leitura do QR</p>
            <h2 id="manual-invoice-modal-title">Completar dados da fatura</h2>
            <p>Ficheiro: {currentQueueFileName}. Preenche o NIF, o número da fatura e a data de emissão.</p>
            <div className="supplier-modal-fields">
              {manualInvoiceIndexes.map((index) => {
                const fields = invoiceQrFields[index]
                if (!fields) return null

                return (
                  <div key={`${currentQueueFileName}-${index}`} className="manual-invoice-entry">
                    <strong>
                      {manualInvoiceIndexes.length > 1
                        ? `QR ${index + 1} — ${currentQueueFileName}`
                        : currentQueueFileName}
                    </strong>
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
                Ignorar ficheiro
              </button>
              <button
                type="button"
                className="primary-button"
                onClick={handleManualInvoiceDialogContinue}
                disabled={
                  isParsingFiles ||
                  manualInvoiceIndexes.some((index) =>
                    !hasRequiredInvoiceDetails(invoiceQrFields[index] ?? { raw: {} }))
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
            <p>Ficheiro: {currentQueueFileName}. Indica o nome de cada fornecedor para continuar.</p>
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
                Ignorar ficheiro
              </button>
              <button
                type="button"
                className="primary-button"
                onClick={handleSaveNewSuppliers}
                disabled={savingSuppliers || newSuppliers.some((entry) =>
                  !/^\d{9}$/.test(entry.nif) || !entry.supplier.trim())}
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
