import { getInvoiceMonthSheetName, invoiceMonthSheetNames } from './monthlyInvoiceSheets'

export type GoogleWorkspaceConfig = {
  id: string
  name: string
  rootFolderId: string
  invoiceFolderId: string
  proofFolderId: string
  exportFolderId: string
  backupFolderId: string
  spreadsheetId: string
}

export type SupplierRecord = {
  id: string
  nif: string
  supplier: string
  is_active: boolean
  rowNumber: number
}

const CONFIGS_KEY = 'app-faturas-google-workspaces'
const ACTIVE_CONFIG_KEY = 'app-faturas-active-workspace'
const LEGACY_CONFIG_KEY = 'app-faturas-google-workspace'
const TOKEN_REFRESH_MARGIN_MS = 60_000

let cachedGoogleAccessToken: { value: string; expiresAt: number } | null = null
let pendingGoogleAccessToken: Promise<string> | null = null
let tokenCacheGeneration = 0

const folderNames = [
  'Exportações',
  'Cópias de segurança',
] as const

const invoiceHeaders = [
  'Nome', 'Ficheiro', 'Data', 'Valor (€)', 'Pago (Sim/Não)', 'Data de pagamento',
  'Comprovativo', 'NIF emitente', 'Fornecedor', 'Tipo de documento', 'N.º do documento',
  'ATCUD', 'Base', 'IVA', 'Criado por', 'Pago por', 'QR original', 'Origem',
  'Data de criação', 'Oculto',
]

const supplierHeaders = ['NIF', 'Fornecedor']

const encodeSheetRange = (sheetName: string, range: string) =>
  encodeURIComponent(`'${sheetName.replace(/'/g, "''")}'!${range}`)

type SpreadsheetSheet = { properties?: { sheetId?: number; title?: string } }

const getSpreadsheetSheets = async (accessToken: string, spreadsheetId: string) => {
  const metadata = await googleFetch(
    accessToken,
    `https://sheets.googleapis.com/v4/spreadsheets/${encodeURIComponent(spreadsheetId)}?fields=sheets.properties(sheetId,title)`,
  ) as { sheets?: SpreadsheetSheet[] }
  return metadata.sheets ?? []
}

const getSpreadsheetSheetName = async (
  accessToken: string,
  spreadsheetId: string,
  preferredName: string,
  fallbackIndex: number,
) => {
  const sheets = await getSpreadsheetSheets(accessToken, spreadsheetId)
  const sheetName = sheets.find((sheet) => sheet.properties?.title === preferredName)?.properties?.title
    ?? sheets[fallbackIndex]?.properties?.title

  if (!sheetName) throw new Error(`Não encontrei a folha "${preferredName}" na estrutura Google.`)
  return sheetName
}

const isWorkspaceConfig = (value: unknown): value is GoogleWorkspaceConfig => {
  if (!value || typeof value !== 'object') return false
  const config = value as Record<string, unknown>
  return ['id', 'name', 'rootFolderId', 'invoiceFolderId', 'proofFolderId', 'exportFolderId', 'backupFolderId', 'spreadsheetId']
    .every((key) => typeof config[key] === 'string')
}

const writeWorkspaceConfigs = (configs: GoogleWorkspaceConfig[]) => {
  localStorage.setItem(CONFIGS_KEY, JSON.stringify(configs))
}

export const loadWorkspaceConfigs = (): GoogleWorkspaceConfig[] => {
  try {
    const storedConfigs = localStorage.getItem(CONFIGS_KEY)
    if (storedConfigs) {
      const parsed = JSON.parse(storedConfigs) as unknown
      return Array.isArray(parsed) ? parsed.filter(isWorkspaceConfig) : []
    }

    const legacyValue = localStorage.getItem(LEGACY_CONFIG_KEY)
    if (!legacyValue) return []

    const legacy = JSON.parse(legacyValue) as Omit<GoogleWorkspaceConfig, 'id' | 'name'>
    if (!legacy.spreadsheetId) return []
    const migratedConfig: GoogleWorkspaceConfig = {
      ...legacy,
      id: legacy.spreadsheetId,
      name: 'Estrutura atual',
    }
    writeWorkspaceConfigs([migratedConfig])
    localStorage.setItem(ACTIVE_CONFIG_KEY, migratedConfig.id)
    return [migratedConfig]
  } catch {
    return []
  }
}

export const loadWorkspaceConfig = (): GoogleWorkspaceConfig | null => {
  const configs = loadWorkspaceConfigs()
  const activeId = localStorage.getItem(ACTIVE_CONFIG_KEY)
  const activeConfig = configs.find((config) => config.id === activeId) ?? configs[0] ?? null
  if (activeConfig && activeId !== activeConfig.id) {
    localStorage.setItem(ACTIVE_CONFIG_KEY, activeConfig.id)
  }
  return activeConfig
}

export const selectWorkspaceConfig = (id: string) => {
  const config = loadWorkspaceConfigs().find((workspace) => workspace.id === id)
  if (!config) throw new Error('A estrutura selecionada não está disponível.')
  localStorage.setItem(ACTIVE_CONFIG_KEY, id)
}

export const saveWorkspaceConfig = (config: GoogleWorkspaceConfig) => {
  const configs = loadWorkspaceConfigs()
  writeWorkspaceConfigs([config, ...configs.filter((workspace) => workspace.id !== config.id)])
  localStorage.setItem(ACTIVE_CONFIG_KEY, config.id)
}

const waitForGoogle = () => new Promise<void>((resolve, reject) => {
  if (window.google?.accounts?.oauth2) {
    resolve()
    return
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

  let attempts = 0
  const interval = window.setInterval(() => {
    attempts += 1
    if (window.google?.accounts?.oauth2) {
      window.clearInterval(interval)
      resolve()
    } else if (attempts > 40) {
      window.clearInterval(interval)
      reject(new Error('Não foi possível carregar o serviço OAuth da Google.'))
    }
  }, 250)
})

export const requestGoogleAccessToken = async (prompt = ''): Promise<string> => {
  if (!prompt && cachedGoogleAccessToken && cachedGoogleAccessToken.expiresAt - Date.now() > TOKEN_REFRESH_MARGIN_MS) {
    return cachedGoogleAccessToken.value
  }
  if (!prompt && pendingGoogleAccessToken) return pendingGoogleAccessToken

  const generation = tokenCacheGeneration
  const startTokenRequest = () => new Promise<string>((resolve, reject) => {
    const clientId = import.meta.env.VITE_GOOGLE_CLIENT_ID?.trim()
    if (!clientId) throw new Error('VITE_GOOGLE_CLIENT_ID não está configurado.')

    let timeoutId: number | undefined
    const tokenClient = window.google?.accounts?.oauth2?.initTokenClient({
      client_id: clientId,
      scope: 'https://www.googleapis.com/auth/drive https://www.googleapis.com/auth/spreadsheets',
      callback: (response) => {
        if (timeoutId === undefined) return
        window.clearTimeout(timeoutId)
        timeoutId = undefined

        if (response.error || !response.access_token) {
          reject(new Error(response.error || 'Não foi concedida autorização para Drive e Sheets.'))
          return
        }

        const expiresInSeconds = Number(response.expires_in) || 3600
        if (generation === tokenCacheGeneration) {
          cachedGoogleAccessToken = {
            value: response.access_token,
            expiresAt: Date.now() + expiresInSeconds * 1000 - TOKEN_REFRESH_MARGIN_MS,
          }
        }
        resolve(response.access_token)
      },
    })

    if (!tokenClient) {
      reject(new Error('Não foi possível iniciar a autorização Drive/Sheets.'))
      return
    }

    timeoutId = window.setTimeout(() => {
      timeoutId = undefined
      reject(new Error('A autorização Google não respondeu. Verifica se o pop-up foi bloqueado e tenta novamente.'))
    }, 30_000)

    try {
      tokenClient.requestAccessToken(prompt ? { prompt } : undefined)
    } catch (error) {
      window.clearTimeout(timeoutId)
      timeoutId = undefined
      reject(error)
    }
  })
  const tokenRequest = window.google?.accounts?.oauth2
    ? startTokenRequest()
    : waitForGoogle().then(startTokenRequest)

  if (!prompt) pendingGoogleAccessToken = tokenRequest

  try {
    return await tokenRequest
  } finally {
    if (pendingGoogleAccessToken === tokenRequest) pendingGoogleAccessToken = null
  }
}

export const clearGoogleAccessToken = () => {
  tokenCacheGeneration += 1
  cachedGoogleAccessToken = null
  pendingGoogleAccessToken = null
}

const googleFetch = async (accessToken: string, url: string, options: RequestInit = {}) => {
  const controller = new AbortController()
  const timeoutId = window.setTimeout(() => controller.abort(), 60_000)

  try {
    const response = await fetch(url, {
      ...options,
      signal: controller.signal,
      headers: {
        Authorization: `Bearer ${accessToken}`,
        'Content-Type': 'application/json',
        ...(options.headers ?? {}),
      },
    })

    if (!response.ok) {
      let detail = ''
      try {
        const body = await response.json() as { error?: { message?: string } }
        detail = body.error?.message ?? ''
      } catch {
        detail = await response.text()
      }
      throw new Error(detail || `Erro Google (${response.status}).`)
    }

    if (response.status === 204) return null
    return await response.json()
  } catch (error) {
    if (controller.signal.aborted) {
      throw new Error('A ligação ao Google Drive/Sheets demorou demasiado tempo. Tenta novamente.')
    }
    throw error
  } finally {
    window.clearTimeout(timeoutId)
  }
}

const escapeQuery = (value: string) => value.replace(/\\/g, '\\\\').replace(/'/g, "\\'")

const findFolder = async (accessToken: string, name: string, parentId?: string) => {
  const parentClause = parentId
    ? ` and '${escapeQuery(parentId)}' in parents`
    : ` and 'root' in parents`
  const query = encodeURIComponent(
    `name='${escapeQuery(name)}' and mimeType='application/vnd.google-apps.folder' and trashed=false${parentClause}`,
  )
  const data = await googleFetch(
    accessToken,
    `https://www.googleapis.com/drive/v3/files?q=${query}&fields=files(id,name)&pageSize=10`,
  ) as { files: Array<{ id: string; name: string }> }
  return data.files[0] ?? null
}

const createFolder = async (accessToken: string, name: string, parentId?: string) => {
  const existing = await findFolder(accessToken, name, parentId)
  if (existing) return existing

  return googleFetch(accessToken, 'https://www.googleapis.com/drive/v3/files', {
    method: 'POST',
    body: JSON.stringify({
      name,
      mimeType: 'application/vnd.google-apps.folder',
      ...(parentId ? { parents: [parentId] } : {}),
    }),
  }) as Promise<{ id: string; name: string }>
}

const createSpreadsheet = async (accessToken: string, title: string): Promise<{ spreadsheetId: string; spreadsheetUrl: string }> => {
  const data = await googleFetch(accessToken, 'https://sheets.googleapis.com/v4/spreadsheets', {
    method: 'POST',
    body: JSON.stringify({
      properties: { title },
      sheets: [
        ...invoiceMonthSheetNames.map((monthName, index) => ({
          properties: { sheetId: index, title: monthName, gridProperties: { frozenRowCount: 1 } },
        })),
        {
          properties: {
            sheetId: invoiceMonthSheetNames.length,
            title: 'Fornecedores',
            gridProperties: { frozenRowCount: 1 },
          },
        },
      ],
    }),
  }) as unknown as { spreadsheetId: string; spreadsheetUrl: string }

  await googleFetch(accessToken, `https://www.googleapis.com/drive/v3/files/${data.spreadsheetId}`, {
    method: 'PATCH',
    body: JSON.stringify({ name: title }),
  })

  return data
}

const findSpreadsheet = async (accessToken: string, title: string, parentId: string) => {
  const query = encodeURIComponent(
    `name='${escapeQuery(title)}' and mimeType='application/vnd.google-apps.spreadsheet' and trashed=false and '${escapeQuery(parentId)}' in parents`,
  )
  const data = await googleFetch(
    accessToken,
    `https://www.googleapis.com/drive/v3/files?q=${query}&fields=files(id,name)&pageSize=10`,
  ) as { files: Array<{ id: string; name: string }> }
  return data.files[0] ?? null
}

const getHeaderRequests = (sheetId: number, headers: string[]) => [
  {
    updateCells: {
      range: { sheetId, startRowIndex: 0, endRowIndex: 1, startColumnIndex: 0, endColumnIndex: headers.length },
      rows: [{ values: headers.map((header) => ({ userEnteredValue: { stringValue: header } })) }],
      fields: 'userEnteredValue',
    },
  },
  { repeatCell: { range: { sheetId, startRowIndex: 0, endRowIndex: 1 }, cell: { userEnteredFormat: { textFormat: { bold: true } } }, fields: 'userEnteredFormat.textFormat.bold' } },
  { addProtectedRange: { protectedRange: { range: { sheetId, startRowIndex: 0, endRowIndex: 1 }, description: 'Cabeçalho protegido', warningOnly: false } } },
]

const writeHeadersAndProtect = async (accessToken: string, spreadsheetId: string) => {
  const sheets = await getSpreadsheetSheets(accessToken, spreadsheetId)
  const monthSheetIds = invoiceMonthSheetNames.map((name) => {
    const sheetId = sheets.find((sheet) => sheet.properties?.title === name)?.properties?.sheetId
    if (sheetId === undefined) throw new Error(`Não encontrei a folha mensal "${name}".`)
    return sheetId
  })
  const supplierSheetId = sheets.find((sheet) => sheet.properties?.title === 'Fornecedores')?.properties?.sheetId
  if (supplierSheetId === undefined) {
    throw new Error('Não encontrei a folha de fornecedores.')
  }

  await googleFetch(accessToken, `https://sheets.googleapis.com/v4/spreadsheets/${spreadsheetId}:batchUpdate`, {
    method: 'POST',
    body: JSON.stringify({
      requests: [
        ...monthSheetIds.flatMap((sheetId) => getHeaderRequests(sheetId, invoiceHeaders)),
        ...getHeaderRequests(supplierSheetId, supplierHeaders),
      ],
    }),
  })
}

const ensureMonthlyInvoiceSheets = async (accessToken: string, spreadsheetId: string) => {
  const existingSheets = await getSpreadsheetSheets(accessToken, spreadsheetId)
  const existingNames = new Set(existingSheets.map((sheet) => sheet.properties?.title))
  const missingMonthNames = invoiceMonthSheetNames.filter((name) => !existingNames.has(name))
  if (!missingMonthNames.length) return existingSheets

  await googleFetch(accessToken, `https://sheets.googleapis.com/v4/spreadsheets/${spreadsheetId}:batchUpdate`, {
    method: 'POST',
    body: JSON.stringify({
      requests: missingMonthNames.map((title) => ({
        addSheet: { properties: { title, gridProperties: { frozenRowCount: 1 } } },
      })),
    }),
  })

  const updatedSheets = await getSpreadsheetSheets(accessToken, spreadsheetId)
  const requests = missingMonthNames.flatMap((name) => {
    const sheetId = updatedSheets.find((sheet) => sheet.properties?.title === name)?.properties?.sheetId
    if (sheetId === undefined) throw new Error(`Não foi possível criar a folha "${name}".`)

    return getHeaderRequests(sheetId, invoiceHeaders)
  })
  await googleFetch(accessToken, `https://sheets.googleapis.com/v4/spreadsheets/${spreadsheetId}:batchUpdate`, {
    method: 'POST',
    body: JSON.stringify({ requests }),
  })
  return updatedSheets
}

const moveSpreadsheetToFolder = async (accessToken: string, spreadsheetId: string, folderId: string) => {
  const file = await googleFetch(
    accessToken,
    `https://www.googleapis.com/drive/v3/files/${spreadsheetId}?fields=parents`,
  ) as { parents?: string[] }
  const removeParents = file.parents?.map(encodeURIComponent).join(',') ?? ''
  const moveParameters = new URLSearchParams({
    addParents: folderId,
    fields: 'id,parents',
  })
  if (removeParents) moveParameters.set('removeParents', removeParents)
  await googleFetch(
    accessToken,
    `https://www.googleapis.com/drive/v3/files/${spreadsheetId}?${moveParameters.toString()}`,
    { method: 'PATCH', body: JSON.stringify({}) },
  )
}

const shareWithUsers = async (accessToken: string, fileId: string, emails: string[]) => {
  for (const email of emails) {
    await googleFetch(accessToken, `https://www.googleapis.com/drive/v3/files/${fileId}/permissions?sendNotificationEmail=true`, {
      method: 'POST',
      body: JSON.stringify({ type: 'user', role: 'writer', emailAddress: email }),
    }).catch((error) => {
      if (!String(error.message).includes('alreadyExists')) throw error
    })
  }
}

const getSharedSupplierSpreadsheet = async (admin: boolean) => {
  const accessToken = await requestGoogleAccessToken()
  const title = 'Faturas - Fornecedores'
  const query = encodeURIComponent(
    `name='${escapeQuery(title)}' and mimeType='application/vnd.google-apps.spreadsheet' and trashed=false`,
  )
  const data = await googleFetch(
    accessToken,
    `https://www.googleapis.com/drive/v3/files?q=${query}&fields=files(id,name)&pageSize=100&corpora=allDrives&includeItemsFromAllDrives=true&supportsAllDrives=true`,
  ) as { files?: Array<{ id: string; name: string }> }
  const matches = data.files ?? []

  if (matches.length > 1) {
    throw new Error(`Encontrei mais de um ficheiro "${title}" no Drive. Deixa apenas um com este nome.`)
  }
  if (matches[0]) return { accessToken, spreadsheetId: matches[0].id }
  if (!admin) {
    throw new Error('O diretório partilhado ainda não foi criado. Pede ao administrador para abrir Fornecedores.')
  }

  const driveRoot = await createFolder(accessToken, 'Faturas')
  const created = await googleFetch(accessToken, 'https://sheets.googleapis.com/v4/spreadsheets', {
    method: 'POST',
    body: JSON.stringify({
      properties: { title },
      sheets: [{ properties: { sheetId: 0, title: 'Fornecedores', gridProperties: { frozenRowCount: 1 } } }],
    }),
  }) as { spreadsheetId: string }

  await moveSpreadsheetToFolder(accessToken, created.spreadsheetId, driveRoot.id)
  await googleFetch(
    accessToken,
    `https://sheets.googleapis.com/v4/spreadsheets/${created.spreadsheetId}/values/'Fornecedores'!A1:D1?valueInputOption=RAW`,
    {
      method: 'PUT',
      body: JSON.stringify({ values: [['ID', 'NIF', 'Fornecedor', 'Ativo']] }),
    },
  )
  const authorizedEmails = (import.meta.env.VITE_AUTHORIZED_USERS ?? '')
    .split(',')
    .map((email) => email.trim())
    .filter(Boolean)
  await shareWithUsers(accessToken, created.spreadsheetId, authorizedEmails)
  return { accessToken, spreadsheetId: created.spreadsheetId }
}

export const loadSharedSuppliers = async (
  includeInactive = false,
  admin = false,
): Promise<SupplierRecord[]> => {
  const { accessToken, spreadsheetId } = await getSharedSupplierSpreadsheet(admin)
  const range = encodeURIComponent("'Fornecedores'!A2:D10000")
  const data = await googleFetch(
    accessToken,
    `https://sheets.googleapis.com/v4/spreadsheets/${spreadsheetId}/values/${range}`,
  ) as { values?: unknown[][] }

  return (data.values ?? [])
    .map((row, index) => ({
      id: String(row[0] ?? '').trim(),
      nif: String(row[1] ?? '').trim(),
      supplier: String(row[2] ?? '').trim(),
      is_active: String(row[3] ?? '').trim().toLowerCase() !== 'não',
      rowNumber: index + 2,
    }))
    .filter((supplier) => supplier.id && supplier.nif && supplier.supplier)
    .filter((supplier) => includeInactive || supplier.is_active)
}

export const appendSharedSuppliers = async (
  suppliers: Array<{ nif: string; supplier: string }>,
  admin = false,
): Promise<void> => {
  if (!suppliers.length) return
  const existing = await loadSharedSuppliers(true, admin)
  const existingNifs = new Set(existing.map((record) => record.nif.replace(/\D/g, '')))
  const batchNifs = new Set<string>()
  for (const record of suppliers) {
    const nif = record.nif.replace(/\D/g, '')
    if (!/^\d{9}$/.test(nif) || !record.supplier.trim()) {
      throw new Error('Cada fornecedor deve ter um NIF de 9 dígitos e um nome.')
    }
    if (existingNifs.has(nif) || batchNifs.has(nif)) {
      throw new Error(`Já existe um fornecedor com o NIF ${nif}.`)
    }
    batchNifs.add(nif)
  }

  const { accessToken, spreadsheetId } = await getSharedSupplierSpreadsheet(admin)
  const range = encodeURIComponent("'Fornecedores'!A:D")
  await googleFetch(
    accessToken,
    `https://sheets.googleapis.com/v4/spreadsheets/${spreadsheetId}/values/${range}:append?valueInputOption=RAW&insertDataOption=INSERT_ROWS`,
    {
      method: 'POST',
      body: JSON.stringify({
        majorDimension: 'ROWS',
        values: suppliers.map(({ nif, supplier }) => [
          globalThis.crypto?.randomUUID?.() ?? `SUP-${Date.now()}-${Math.random().toString(16).slice(2)}`,
          nif,
          supplier,
          'Sim',
        ]),
      }),
    },
  )
}

export const updateSharedSupplier = async (
  id: string,
  supplier: { nif: string; supplier: string; is_active: boolean },
  admin = false,
): Promise<void> => {
  const records = await loadSharedSuppliers(true, admin)
  const record = records.find((current) => current.id === id)
  if (!record) throw new Error('O fornecedor selecionado já não existe no diretório partilhado.')
  const nif = supplier.nif.replace(/\D/g, '')
  if (!/^\d{9}$/.test(nif) || !supplier.supplier.trim()) {
    throw new Error('O fornecedor deve ter um NIF de 9 dígitos e um nome.')
  }
  if (records.some((current) => current.id !== id && current.nif.replace(/\D/g, '') === nif)) {
    throw new Error(`Já existe um fornecedor com o NIF ${nif}.`)
  }

  const { accessToken, spreadsheetId } = await getSharedSupplierSpreadsheet(admin)
  const range = encodeURIComponent(`'Fornecedores'!A${record.rowNumber}:D${record.rowNumber}`)
  await googleFetch(
    accessToken,
    `https://sheets.googleapis.com/v4/spreadsheets/${spreadsheetId}/values/${range}?valueInputOption=RAW`,
    {
      method: 'PUT',
      body: JSON.stringify({
        values: [[record.id, nif, supplier.supplier.trim(), supplier.is_active ? 'Sim' : 'Não']],
      }),
    },
  )
}

export const setupGoogleWorkspace = async (name: string): Promise<GoogleWorkspaceConfig> => {
  const structureName = name.trim()
  if (!structureName) throw new Error('Indica o nome da estrutura.')
  if (loadWorkspaceConfigs().some((workspace) => workspace.name.toLocaleLowerCase() === structureName.toLocaleLowerCase())) {
    throw new Error(`Já existe uma estrutura com o nome "${structureName}".`)
  }

  const accessToken = await requestGoogleAccessToken()
  const driveRoot = await createFolder(accessToken, 'Faturas')
  const structureFolder = await createFolder(accessToken, structureName, driveRoot.id)
  const invoiceFolder = await createFolder(accessToken, 'Faturas', structureFolder.id)
  const proofFolder = await createFolder(accessToken, 'Comprovativos', structureFolder.id)
  const createdFolders: Record<(typeof folderNames)[number], { id: string; name: string }> = {} as never

  for (const name of folderNames) {
    createdFolders[name] = await createFolder(accessToken, name, structureFolder.id)
  }

  const spreadsheetTitle = 'Faturas excel'
  let spreadsheet = await findSpreadsheet(accessToken, spreadsheetTitle, structureFolder.id)
  if (!spreadsheet) {
    const created = await createSpreadsheet(accessToken, spreadsheetTitle)
    spreadsheet = { id: created.spreadsheetId, name: spreadsheetTitle }
    await moveSpreadsheetToFolder(accessToken, spreadsheet.id, structureFolder.id)
    await writeHeadersAndProtect(accessToken, spreadsheet.id)
  } else {
    await ensureMonthlyInvoiceSheets(accessToken, spreadsheet.id)
  }

  const emails = (import.meta.env.VITE_AUTHORIZED_USERS ?? '')
    .split(',')
    .map((email) => email.trim())
    .filter(Boolean)

  await shareWithUsers(accessToken, driveRoot.id, emails)
  await shareWithUsers(accessToken, structureFolder.id, emails)
  await shareWithUsers(accessToken, spreadsheet.id, emails)

  const config: GoogleWorkspaceConfig = {
    id: spreadsheet.id,
    name: structureName,
    rootFolderId: structureFolder.id,
    invoiceFolderId: invoiceFolder.id,
    proofFolderId: proofFolder.id,
    exportFolderId: createdFolders['Exportações'].id,
    backupFolderId: createdFolders['Cópias de segurança'].id,
    spreadsheetId: spreadsheet.id,
  }

  saveWorkspaceConfig(config)
  return config
}

export const listGoogleWorkspaceConfigs = async (): Promise<GoogleWorkspaceConfig[]> => {
  const accessToken = await requestGoogleAccessToken()
  const driveRoot = await findFolder(accessToken, 'Faturas')
  if (!driveRoot) {
    writeWorkspaceConfigs([])
    localStorage.removeItem(ACTIVE_CONFIG_KEY)
    return []
  }

  const rootQuery = encodeURIComponent(
    `'${escapeQuery(driveRoot.id)}' in parents and trashed=false`,
  )
  const rootData = await googleFetch(
    accessToken,
    `https://www.googleapis.com/drive/v3/files?q=${rootQuery}&fields=files(id,name,mimeType)&pageSize=100`,
  ) as { files?: Array<{ id: string; name: string; mimeType?: string }> }

  const remoteConfigs = await Promise.all((rootData.files ?? [])
    .filter((item) => item.mimeType === 'application/vnd.google-apps.folder')
    .map(async (structureFolder) => {
      const childQuery = encodeURIComponent(`'${escapeQuery(structureFolder.id)}' in parents and trashed=false`)
      const childData = await googleFetch(
        accessToken,
        `https://www.googleapis.com/drive/v3/files?q=${childQuery}&fields=files(id,name,mimeType)&pageSize=100`,
      ) as { files?: Array<{ id: string; name: string; mimeType?: string }> }
      const children = childData.files ?? []
      const invoiceFolder = children.find((file) => file.name === 'Faturas' && file.mimeType === 'application/vnd.google-apps.folder')
      const proofFolder = children.find((file) => file.name === 'Comprovativos' && file.mimeType === 'application/vnd.google-apps.folder')
      const exportFolder = children.find((file) => file.name === 'Exportações' && file.mimeType === 'application/vnd.google-apps.folder')
      const backupFolder = children.find((file) => file.name === 'Cópias de segurança' && file.mimeType === 'application/vnd.google-apps.folder')
      const spreadsheet = children.find((file) =>
        file.name === 'Faturas excel' && file.mimeType === 'application/vnd.google-apps.spreadsheet',
      )

      if (!invoiceFolder || !proofFolder || !spreadsheet) return null

      return {
        id: spreadsheet.id,
        name: structureFolder.name,
        rootFolderId: structureFolder.id,
        invoiceFolderId: invoiceFolder.id,
        proofFolderId: proofFolder.id,
        exportFolderId: exportFolder?.id ?? structureFolder.id,
        backupFolderId: backupFolder?.id ?? structureFolder.id,
        spreadsheetId: spreadsheet.id,
      } satisfies GoogleWorkspaceConfig
    }))

  const rootItems = rootData.files ?? []
  const legacyInvoiceFolder = rootItems.find((item) =>
    item.name === 'Faturas' && item.mimeType === 'application/vnd.google-apps.folder',
  )
  const legacyProofFolder = rootItems.find((item) =>
    item.name === 'Comprovativos' && item.mimeType === 'application/vnd.google-apps.folder',
  )
  const legacyExportFolder = rootItems.find((item) =>
    item.name === 'Exportações' && item.mimeType === 'application/vnd.google-apps.folder',
  )
  const legacyBackupFolder = rootItems.find((item) =>
    item.name === 'Cópias de segurança' && item.mimeType === 'application/vnd.google-apps.folder',
  )
  const legacySpreadsheet = rootItems.find((item) =>
    item.name === 'Faturas - Registos' && item.mimeType === 'application/vnd.google-apps.spreadsheet',
  )
  if (legacyInvoiceFolder && legacyProofFolder && legacySpreadsheet) {
    remoteConfigs.push({
      id: legacySpreadsheet.id,
      name: 'Estrutura atual',
      rootFolderId: driveRoot.id,
      invoiceFolderId: legacyInvoiceFolder.id,
      proofFolderId: legacyProofFolder.id,
      exportFolderId: legacyExportFolder?.id ?? driveRoot.id,
      backupFolderId: legacyBackupFolder?.id ?? driveRoot.id,
      spreadsheetId: legacySpreadsheet.id,
    })
  }

  const configs = remoteConfigs.filter((config): config is GoogleWorkspaceConfig => config !== null)
  writeWorkspaceConfigs(configs)

  const activeId = localStorage.getItem(ACTIVE_CONFIG_KEY)
  if (!configs.some((config) => config.id === activeId)) {
    if (configs[0]) {
      localStorage.setItem(ACTIVE_CONFIG_KEY, configs[0].id)
    } else {
      localStorage.removeItem(ACTIVE_CONFIG_KEY)
    }
  }

  return configs
}

export const ensureInvoiceFolder = async (workspace: GoogleWorkspaceConfig | null): Promise<string> => {
  const accessToken = await requestGoogleAccessToken()
  const root = workspace
    ? { id: workspace.rootFolderId }
    : await createFolder(accessToken, 'Faturas')
  const invoiceFolder = await createFolder(accessToken, 'Faturas', root.id)

  if (workspace && workspace.invoiceFolderId !== invoiceFolder.id) {
    saveWorkspaceConfig({ ...workspace, invoiceFolderId: invoiceFolder.id })
  }

  return invoiceFolder.id
}

export type DriveUploadResult = {
  id: string
  name: string
  webViewLink: string
  webContentLink?: string
}

export type DriveExcelFile = {
  id: string
  name: string
  mimeType: string
}

export const listExcelFilesInDrive = async (): Promise<DriveExcelFile[]> => {
  const accessToken = await requestGoogleAccessToken()
  const query = encodeURIComponent(
    "(mimeType='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' or mimeType='application/vnd.google-apps.spreadsheet') and trashed=false",
  )
  const data = await googleFetch(
    accessToken,
    `https://www.googleapis.com/drive/v3/files?q=${query}&fields=files(id,name,mimeType)&pageSize=100&orderBy=modifiedTime%20desc&corpora=allDrives&includeItemsFromAllDrives=true&supportsAllDrives=true`,
  ) as { files?: DriveExcelFile[] }
  return data.files ?? []
}

export const readDriveSpreadsheet = async (spreadsheetId: string): Promise<{ sheetName: string; values: unknown[][] }> => {
  const accessToken = await requestGoogleAccessToken()
  const metadata = await googleFetch(
    accessToken,
    `https://sheets.googleapis.com/v4/spreadsheets/${encodeURIComponent(spreadsheetId)}?fields=sheets.properties.title`,
  ) as { sheets?: Array<{ properties?: { title?: string } }> }
  const sheetName = metadata.sheets?.[0]?.properties?.title
  if (!sheetName) throw new Error('A folha Google não contém uma página de dados.')

  const range = encodeURIComponent(`'${sheetName.replace(/'/g, "''")}'!A:ZZ`)
  const data = await googleFetch(
    accessToken,
    `https://sheets.googleapis.com/v4/spreadsheets/${encodeURIComponent(spreadsheetId)}/values/${range}`,
  ) as { values?: unknown[][] }
  return { sheetName, values: data.values ?? [] }
}

export const updateDriveSpreadsheet = async (
  spreadsheetId: string,
  sheetName: string,
  rows: unknown[][],
): Promise<void> => {
  const accessToken = await requestGoogleAccessToken()
  const quotedSheet = `'${sheetName.replace(/'/g, "''")}'`
  await googleFetch(
    accessToken,
    `https://sheets.googleapis.com/v4/spreadsheets/${encodeURIComponent(spreadsheetId)}/values:batchClear`,
    {
      method: 'POST',
      body: JSON.stringify({ ranges: [`${quotedSheet}!A:ZZ`] }),
    },
  )

  if (rows.length === 0) return

  const range = encodeURIComponent(`${quotedSheet}!A1`)
  await googleFetch(
    accessToken,
    `https://sheets.googleapis.com/v4/spreadsheets/${encodeURIComponent(spreadsheetId)}/values/${range}?valueInputOption=USER_ENTERED`,
    {
      method: 'PUT',
      body: JSON.stringify({ majorDimension: 'ROWS', values: rows }),
    },
  )
}

export const downloadDriveFile = async (fileId: string): Promise<ArrayBuffer> => {
  const accessToken = await requestGoogleAccessToken()
  const response = await fetch(`https://www.googleapis.com/drive/v3/files/${encodeURIComponent(fileId)}?alt=media`, {
    headers: { Authorization: `Bearer ${accessToken}` },
  })

  if (!response.ok) {
    throw new Error(`Erro ao transferir o Excel do Drive (${response.status}).`)
  }

  return response.arrayBuffer()
}

export const updateDriveFile = async (fileId: string, file: Blob): Promise<void> => {
  const accessToken = await requestGoogleAccessToken()
  const response = await fetch(
    `https://www.googleapis.com/upload/drive/v3/files/${encodeURIComponent(fileId)}?uploadType=media`,
    {
      method: 'PATCH',
      headers: {
        Authorization: `Bearer ${accessToken}`,
        'Content-Type': file.type || 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
      },
      body: file,
    },
  )

  if (!response.ok) {
    let detail = ''
    try {
      const body = await response.json() as { error?: { message?: string } }
      detail = body.error?.message ?? ''
    } catch {
      detail = await response.text()
    }
    throw new Error(detail || `Erro ao atualizar o Excel no Drive (${response.status}).`)
  }
}

export const uploadFileToDrive = async (
  file: Blob,
  fileName: string,
  folderId: string | undefined,
  mimeType: string,
): Promise<DriveUploadResult> => {
  const accessToken = await requestGoogleAccessToken()
  const metadata = JSON.stringify({ name: fileName, ...(folderId ? { parents: [folderId] } : {}) })
  const boundary = `app-faturas-${Date.now()}-${Math.random().toString(16).slice(2)}`
  const prefix = `--${boundary}\r\nContent-Type: application/json; charset=UTF-8\r\n\r\n${metadata}\r\n--${boundary}\r\nContent-Type: ${mimeType}\r\n\r\n`
  const suffix = `\r\n--${boundary}--`
  const body = new Blob([prefix, file, suffix], { type: `multipart/related; boundary=${boundary}` })

  const response = await fetch(
    'https://www.googleapis.com/upload/drive/v3/files?uploadType=multipart&fields=id,name,webViewLink,webContentLink',
    {
      method: 'POST',
      headers: { Authorization: `Bearer ${accessToken}` },
      body,
    },
  )

  if (!response.ok) {
    throw new Error(`Erro ao enviar o ficheiro para o Drive (${response.status}).`)
  }

  return response.json() as Promise<DriveUploadResult>
}

export const appendInvoiceRow = async (spreadsheetId: string, values: unknown[]): Promise<void> => {
  const accessToken = await requestGoogleAccessToken()
  const sheetName = getInvoiceMonthSheetName(String(values[2] ?? ''))
  if (!sheetName) throw new Error('A fatura não tem uma data de emissão válida para escolher a folha mensal.')
  const sheets = await ensureMonthlyInvoiceSheets(accessToken, spreadsheetId)
  if (!sheets.some((sheet) => sheet.properties?.title === sheetName)) {
    throw new Error(`Não encontrei a folha mensal "${sheetName}".`)
  }

  await googleFetch(
    accessToken,
    `https://sheets.googleapis.com/v4/spreadsheets/${encodeURIComponent(spreadsheetId)}/values/${encodeSheetRange(sheetName, 'A:A')}:append?valueInputOption=USER_ENTERED&insertDataOption=INSERT_ROWS`,
    {
      method: 'POST',
      body: JSON.stringify({ majorDimension: 'ROWS', values: [values] }),
    },
  )
}

export const loadInvoiceRows = async (spreadsheetId: string): Promise<unknown[][]> => {
  const accessToken = await requestGoogleAccessToken()
  const sheets = await ensureMonthlyInvoiceSheets(accessToken, spreadsheetId)
  const availableNames = new Set(sheets.map((sheet) => sheet.properties?.title))
  const invoiceSheetNames = [
    ...invoiceMonthSheetNames.filter((name) => availableNames.has(name)),
    ...(availableNames.has('Faturas') ? ['Faturas'] : []),
  ]
  const rowGroups = await Promise.all(invoiceSheetNames.map(async (sheetName) => {
    const data = await googleFetch(
      accessToken,
      `https://sheets.googleapis.com/v4/spreadsheets/${encodeURIComponent(spreadsheetId)}/values/${encodeSheetRange(sheetName, 'A2:T10000')}`,
    ) as { values?: unknown[][] }
    return data.values ?? []
  }))

  return rowGroups.flat()
}

export const loadSupplierRows = async (spreadsheetId: string): Promise<Array<{ nif: string; supplier: string }>> => {
  const accessToken = await requestGoogleAccessToken()
  const sheetName = await getSpreadsheetSheetName(accessToken, spreadsheetId, 'Fornecedores', -1)
  const data = await googleFetch(
    accessToken,
    `https://sheets.googleapis.com/v4/spreadsheets/${encodeURIComponent(spreadsheetId)}/values/${encodeSheetRange(sheetName, 'A2:B10000')}`,
  ) as { values?: unknown[][] }

  return (data.values ?? [])
    .map((row) => ({ nif: String(row[0] ?? '').trim(), supplier: String(row[1] ?? '').trim() }))
    .filter((entry) => entry.nif && entry.supplier)
}

export const saveInvoiceRows = async (spreadsheetId: string, rows: unknown[][]): Promise<void> => {
  const accessToken = await requestGoogleAccessToken()
  const sheets = await ensureMonthlyInvoiceSheets(accessToken, spreadsheetId)
  const availableNames = new Set(sheets.map((sheet) => sheet.properties?.title))
  const rowsByMonth = new Map(invoiceMonthSheetNames.map((name) => [name, [] as unknown[][]]))
  const rowsWithoutValidMonth: unknown[][] = []

  for (const row of rows) {
    const monthSheet = getInvoiceMonthSheetName(String(row[2] ?? ''))
    if (!monthSheet) {
      rowsWithoutValidMonth.push(row)
      continue
    }

    rowsByMonth.get(monthSheet)?.push(row)
  }

  if (rowsWithoutValidMonth.length && !availableNames.has('Faturas')) {
    throw new Error('Há faturas sem uma data de emissão válida para as organizar por mês.')
  }

  const rangesToClear = invoiceMonthSheetNames.map((name) => `'${name.replace(/'/g, "''")}'!A2:T10000`)
  if (availableNames.has('Faturas')) rangesToClear.push("'Faturas'!A2:T10000")
  await googleFetch(
    accessToken,
    `https://sheets.googleapis.com/v4/spreadsheets/${encodeURIComponent(spreadsheetId)}/values:batchClear`,
    {
      method: 'POST',
      body: JSON.stringify({ ranges: rangesToClear }),
    },
  )

  const data = invoiceMonthSheetNames
    .map((name) => ({ name, values: rowsByMonth.get(name) ?? [] }))
    .filter((entry) => entry.values.length > 0)
    .map(({ name, values }) => ({
      range: `'${name.replace(/'/g, "''")}'!A2`,
      majorDimension: 'ROWS',
      values,
    }))

  if (rowsWithoutValidMonth.length) {
    data.push({
      range: "'Faturas'!A2",
      majorDimension: 'ROWS',
      values: rowsWithoutValidMonth,
    })
  }

  if (!data.length) return

  await googleFetch(
    accessToken,
    `https://sheets.googleapis.com/v4/spreadsheets/${encodeURIComponent(spreadsheetId)}/values:batchUpdate`,
    {
      method: 'POST',
      body: JSON.stringify({ valueInputOption: 'USER_ENTERED', data }),
    },
  )
}

export const uploadWorkbookToDrive = async (
  workbookBytes: ArrayBuffer,
  fileName: string,
  folderId: string,
): Promise<DriveUploadResult> => uploadFileToDrive(
  new Blob([workbookBytes], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }),
  fileName,
  folderId,
  'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
)
