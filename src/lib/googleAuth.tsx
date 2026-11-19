import { useCallback, useState } from 'react'

export type GoogleUser = {
  email: string
  name: string
  picture?: string
  sub: string
  role: 'admin' | 'regular'
}

type GoogleCredentialResponse = {
  credential: string
}

type GoogleAccounts = {
  accounts: {
    oauth2?: {
      initTokenClient: (options: {
        client_id: string
        scope: string
        callback: (response: { access_token?: string; expires_in?: string; error?: string }) => void
      }) => {
        requestAccessToken: (options?: { prompt?: string }) => void
      }
    }
    id: {
      initialize: (options: {
        client_id: string
        callback: (response: GoogleCredentialResponse) => void
        auto_select?: boolean
        cancel_on_tap_outside?: boolean
      }) => void
      renderButton: (
        parent: HTMLElement,
        options: Record<string, string | number | boolean>,
      ) => void
      disableAutoSelect: () => void
    }
  }
}

declare global {
  interface Window {
    google?: GoogleAccounts
  }
}

const SESSION_KEY = 'app-faturas-google-user'

const decodeJwtPayload = (credential: string): Record<string, unknown> => {
  const payload = credential.split('.')[1]
  const base64 = payload.replace(/-/g, '+').replace(/_/g, '/')
  const normalized = base64.padEnd(Math.ceil(base64.length / 4) * 4, '=')
  const json = atob(normalized)
  return JSON.parse(json) as Record<string, unknown>
}

export const loadGoogleSession = (): GoogleUser | null => {
  try {
    const stored = sessionStorage.getItem(SESSION_KEY)
    if (!stored) return null

    const user = JSON.parse(stored) as GoogleUser
    const email = user.email?.trim().toLowerCase()
    const adminEmail = import.meta.env.VITE_ADMIN_EMAIL?.trim().toLowerCase()
    const authorizedUsers = (import.meta.env.VITE_AUTHORIZED_USERS ?? '')
      .split(',')
      .map((item) => item.trim().toLowerCase())
      .filter(Boolean)

    if (!email || (email !== adminEmail && !authorizedUsers.includes(email))) {
      sessionStorage.removeItem(SESSION_KEY)
      return null
    }

    user.role = email === adminEmail ? 'admin' : 'regular'
    return user
  } catch {
    return null
  }
}

export const useGoogleAuth = () => {
  const [user, setUser] = useState<GoogleUser | null>(() => loadGoogleSession())
  const [error, setError] = useState('')

  const signIn = useCallback(
    (container: HTMLElement, silent = false) => {
      const clientId = import.meta.env.VITE_GOOGLE_CLIENT_ID?.trim()

      if (!clientId) {
        setError('Configuração em falta: define VITE_GOOGLE_CLIENT_ID no ficheiro .env.local.')
        return
      }

      if (!window.google?.accounts?.id) {
        if (!silent) {
          setError('O serviço de autenticação da Google ainda não foi carregado.')
        }
        return
      }

      window.google.accounts.id.initialize({
        client_id: clientId,
        callback: (response) => {
          try {
            const payload = decodeJwtPayload(response.credential)
            const nextUser: GoogleUser = {
              email: String(payload.email ?? ''),
              name: String(payload.name ?? payload.email ?? 'Utilizador'),
              picture: typeof payload.picture === 'string' ? payload.picture : undefined,
              sub: String(payload.sub ?? ''),
              role: (payload.email === import.meta.env.VITE_ADMIN_EMAIL) ? 'admin' : 'regular',
            }

            if (!nextUser.email) {
              throw new Error('A conta Google não apresentou um email.')
            }

            const adminEmail = import.meta.env.VITE_ADMIN_EMAIL?.trim().toLowerCase()
            const authorizedUsers = (import.meta.env.VITE_AUTHORIZED_USERS ?? '')
              .split(',')
              .map((email) => email.trim().toLowerCase())
              .filter(Boolean)
            const email = nextUser.email.trim().toLowerCase()

            if (email !== adminEmail && !authorizedUsers.includes(email)) {
              sessionStorage.removeItem(SESSION_KEY)
              setUser(null)
              setError(`A conta ${nextUser.email} não está autorizada a utilizar esta aplicação.`)
              return
            }

            nextUser.role = email === adminEmail ? 'admin' : 'regular'
            sessionStorage.setItem(SESSION_KEY, JSON.stringify(nextUser))
            setUser(nextUser)
            setError('')
          } catch (authError) {
            console.error(authError)
            setError('Não foi possível iniciar sessão com a conta Google.')
          }
        },
        auto_select: false,
        cancel_on_tap_outside: true,
      })

      container.replaceChildren()
      window.google.accounts.id.renderButton(container, {
        type: 'standard',
        theme: 'outline',
        size: 'large',
        text: 'signin_with',
        shape: 'pill',
        locale: 'pt-PT',
        width: 280,
      })
    },
    [setError, setUser],
  )

  const signOut = useCallback(() => {
    window.google?.accounts?.id?.disableAutoSelect()
    sessionStorage.removeItem(SESSION_KEY)
    setUser(null)
  }, [setUser])

  return { user, error, setError, signIn, signOut }
}
