import { saveSessionToken } from './session'

export interface AuthUser {
  id: string
  fullName: string
  username: string
  officeId: string
  officeName: string
  roleId: string
  roleName: string
}

export interface LoginResult {
  sessionToken: string
  user: AuthUser
  expiresAt: string
}

export async function login(
  username: string,
  password: string
): Promise<LoginResult> {
  const response = await fetch(
    'http://localhost:4000/api/auth/login',
    {
      method: 'POST',
      headers: {
        'Content-Type': 'application/json',
      },
      body: JSON.stringify({
        username,
        password,
      }),
    }
  )

  const data = await response.json().catch(() => null)

  if (!response.ok) {
    throw new Error(
      data?.error || 'Login failed.'
    )
  }

  saveSessionToken(data.sessionToken)

  return data as LoginResult
}
