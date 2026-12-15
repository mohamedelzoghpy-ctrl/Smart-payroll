export async function apiRequest<T>(path: string, init: RequestInit = {}): Promise<T> {
  const headers = new Headers(init.headers)
  if (init.body && !headers.has('Content-Type')) {
    headers.set('Content-Type', 'application/json')
  }
  const response = await fetch(path, {
    ...init,
    credentials: 'same-origin',
    headers,
  })
  const body = await response.json() as T & { error?: string }
  if (response.status === 401) {
    window.dispatchEvent(new Event('payroll-auth-expired'))
  }
  if (!response.ok) {
    throw new Error(body.error || `تعذر تنفيذ الطلب (${response.status}).`)
  }
  return body
}
