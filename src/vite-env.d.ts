/// <reference types="vite/client" />

interface ImportMetaEnv {
  readonly VITE_GOOGLE_CLIENT_ID?: string
  readonly VITE_ADMIN_EMAIL?: string
  readonly VITE_AUTHORIZED_USERS?: string
}

interface ImportMeta {
  readonly env: ImportMetaEnv
}
