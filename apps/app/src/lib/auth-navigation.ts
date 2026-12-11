/** Keep sign-in return targets inside the dashboard, including after URL normalization. */
export function dashboardReturnPath(value: unknown): string | undefined {
  if (typeof value !== 'string' || !/^\/app(?:[/?]|$)/.test(value)) return
  if (Array.from(value).some((char) => char === '\\' || char.charCodeAt(0) < 32 || char === '\x7f'))
    return
  const pathname = value.split('?')[0] ?? ''
  if (pathname.includes('%') || value.includes('#')) return
  const url = new URL(value, 'https://dashboard.invalid')
  if (url.pathname !== '/app' && !url.pathname.startsWith('/app/')) return
  return url.pathname + url.search
}

export const microsoftSignInNotices = {
  denied: 'Microsoft sign-in was cancelled or declined.',
  expired: 'This sign-in attempt is no longer valid. Start again.',
  unavailable: 'Microsoft sign-in is unavailable. Try again or use another sign-in method.',
  unlinked:
    'Sign in with a passkey or recovery code first, then link Microsoft in Security settings.',
} as const
