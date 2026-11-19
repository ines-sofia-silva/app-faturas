export type GoogleWorkspaceConfig = {
  rootFolderId: string
  invoiceFolderId: string
  proofFolderId: string
  exportFolderId: string
  backupFolderId: string
  spreadsheetId: string
}

const CONFIG_KEY = 'app-faturas-google-workspace'
const TOKEN_REFRESH_MARGIN_MS = 60_000

let cachedGoogleAccessToken: { value: string; expiresAt: number } | null = null
let pendingGoogleAccessToken: Promise<string> | null = null
let tokenCacheGeneration = 0

const folderNames = [
  'Comprovativos',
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

export const loadWorkspaceConfig = (): GoogleWorkspaceConfig | null => {
  try {
    const value = localStorage.getItem(CONFIG_KEY)
    return value ? JSON.parse(value) as GoogleWorkspaceConfig : null
  } catch {
    return null
  }
}

export const saveWorkspaceConfig = (config: GoogleWorkspaceConfig) => {
  localStorage.setItem(CONFIG_KEY, JSON.stringify(config))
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
  const tokenRequest = (async () => {
    await waitForGoogle()
    const clientId = import.meta.env.VITE_GOOGLE_CLIENT_ID?.trim()
    if (!clientId) throw new Error('VITE_GOOGLE_CLIENT_ID não está configurado.')

    return new Promise<string>((resolve, reject) => {
      const tokenClient = window.google?.accounts?.oauth2?.initTokenClient({
        client_id: clientId,
        scope: 'https://www.googleapis.com/auth/drive https://www.googleapis.com/auth/spreadsheets',
        callback: (response) => {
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

      tokenClient.requestAccessToken(prompt ? { prompt } : undefined)
    })
  })()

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
  const response = await fetch(url, {
    ...options,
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
  return response.json()
}

const escapeQuery = (value: string) => value.replace(/\\/g, '\\\\').replace(/'/g, "\\'")

const findFolder = async (accessToken: string, name: string, parentId?: string) => {
  const parentClause = parentId ? ` and '${escapeQuery(parentId)}' in parents` : ''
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
        { properties: { sheetId: 0, title: 'Faturas', gridProperties: { frozenRowCount: 1 } } },
        { properties: { sheetId: 1, title: 'Fornecedores', gridProperties: { frozenRowCount: 1 } } },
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

const writeHeadersAndProtect = async (accessToken: string, spreadsheetId: string) => {
  await googleFetch(accessToken, `https://sheets.googleapis.com/v4/spreadsheets/${spreadsheetId}:batchUpdate`, {
    method: 'POST',
    body: JSON.stringify({
      requests: [
        {
          updateCells: {
            range: { sheetId: 0, startRowIndex: 0, endRowIndex: 1, startColumnIndex: 0, endColumnIndex: invoiceHeaders.length },
            rows: [{ values: invoiceHeaders.map((header) => ({ userEnteredValue: { stringValue: header } })) }],
            fields: 'userEnteredValue',
          },
        },
        {
          updateCells: {
            range: { sheetId: 1, startRowIndex: 0, endRowIndex: 1, startColumnIndex: 0, endColumnIndex: supplierHeaders.length },
            rows: [{ values: supplierHeaders.map((header) => ({ userEnteredValue: { stringValue: header } })) }],
            fields: 'userEnteredValue',
          },
        },
        { repeatCell: { range: { sheetId: 0, startRowIndex: 0, endRowIndex: 1 }, cell: { userEnteredFormat: { textFormat: { bold: true } } }, fields: 'userEnteredFormat.textFormat.bold' } },
        { repeatCell: { range: { sheetId: 1, startRowIndex: 0, endRowIndex: 1 }, cell: { userEnteredFormat: { textFormat: { bold: true } } }, fields: 'userEnteredFormat.textFormat.bold' } },
        { addProtectedRange: { protectedRange: { range: { sheetId: 0, startRowIndex: 0, endRowIndex: 1 }, description: 'Cabeçalho protegido', warningOnly: false } } },
        { addProtectedRange: { protectedRange: { range: { sheetId: 1, startRowIndex: 0, endRowIndex: 1 }, description: 'Cabeçalho protegido', warningOnly: false } } },
      ],
    }),
  })
}

const moveSpreadsheetToFolder = async (accessToken: string, spreadsheetId: string, folderId: string) => {
  await googleFetch(
    accessToken,
    `https://www.googleapis.com/drive/v3/files/${spreadsheetId}?addParents=${encodeURIComponent(folderId)}&fields=id,parents`,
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

export const setupGoogleWorkspace = async (): Promise<GoogleWorkspaceConfig> => {
  const accessToken = await requestGoogleAccessToken('consent')

  const root = await createFolder(accessToken, 'Faturas')
  const invoiceFolder = await createFolder(accessToken, 'Faturas', root.id)
  const createdFolders: Record<(typeof folderNames)[number], { id: string; name: string }> = {} as never

  for (const name of folderNames) {
    createdFolders[name] = await createFolder(accessToken, name, root.id)
  }

  const spreadsheetTitle = 'Faturas - Registos'
  let spreadsheet = await findSpreadsheet(accessToken, spreadsheetTitle, root.id)
  if (!spreadsheet) {
    const created = await createSpreadsheet(accessToken, spreadsheetTitle)
    spreadsheet = { id: created.spreadsheetId, name: spreadsheetTitle }
    await moveSpreadsheetToFolder(accessToken, spreadsheet.id, root.id)
  }

  await writeHeadersAndProtect(accessToken, spreadsheet.id)

  const emails = (import.meta.env.VITE_AUTHORIZED_USERS ?? '')
    .split(',')
    .map((email) => email.trim())
    .filter(Boolean)

  await shareWithUsers(accessToken, root.id, emails)
  await shareWithUsers(accessToken, spreadsheet.id, emails)

  const config: GoogleWorkspaceConfig = {
    rootFolderId: root.id,
    invoiceFolderId: invoiceFolder.id,
    proofFolderId: createdFolders['Comprovativos'].id,
    exportFolderId: createdFolders['Exportações'].id,
    backupFolderId: createdFolders['Cópias de segurança'].id,
    spreadsheetId: spreadsheet.id,
  }

  saveWorkspaceConfig(config)
  return config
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
  await googleFetch(
    accessToken,
    `https://sheets.googleapis.com/v4/spreadsheets/${spreadsheetId}/values/Faturas!A:A:append?valueInputOption=USER_ENTERED&insertDataOption=INSERT_ROWS`,
    {
      method: 'POST',
      body: JSON.stringify({ majorDimension: 'ROWS', values: [values] }),
    },
  )
}

export const loadInvoiceRows = async (spreadsheetId: string): Promise<unknown[][]> => {
  const accessToken = await requestGoogleAccessToken()
  const data = await googleFetch(
    accessToken,
    `https://sheets.googleapis.com/v4/spreadsheets/${spreadsheetId}/values/Faturas!A2:T10000`,
  ) as { values?: unknown[][] }
  return data.values ?? []
}

export const saveInvoiceRows = async (spreadsheetId: string, rows: unknown[][]): Promise<void> => {
  const accessToken = await requestGoogleAccessToken()
  await googleFetch(
    accessToken,
    `https://sheets.googleapis.com/v4/spreadsheets/${spreadsheetId}/values:batchClear`,
    {
      method: 'POST',
      body: JSON.stringify({ ranges: ['Faturas!A2:T10000'] }),
    },
  )

  if (rows.length === 0) return

  await googleFetch(
    accessToken,
    `https://sheets.googleapis.com/v4/spreadsheets/${spreadsheetId}/values/Faturas!A2:T10000?valueInputOption=USER_ENTERED`,
    {
      method: 'PUT',
      body: JSON.stringify({ majorDimension: 'ROWS', values: rows }),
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
