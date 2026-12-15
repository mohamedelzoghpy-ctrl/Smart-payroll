import { useCallback, useEffect, useState } from 'react'
import { PayrollApp } from './App'
import { apiRequest } from './api'

type AuthStatus = {
  setupRequired: boolean
  authenticated: boolean
  username: string | null
  displayName: string | null
}

type ServerState = {
  state: Record<string, unknown> | null
  updatedAt: string | null
}

type PayrollAppState = Record<string, unknown>

const persistedKeys = [
  'smartPayrollEmployees',
  'smartPayrollBranches',
  'smartPayrollCompanyName',
  'smartPayrollWorkHoursPerDay',
  'smartPayrollWorkDaysPerMonth',
  'smartPayrollAttendance',
  'smartPayrollAdjustments',
  'smartPayrollAdvances',
  'smartPayrollArchives',
  'smartPayrollEmployeeStatuses',
  'smartPayrollCarriedBalances',
] as const

const rawStringKeys = new Set(['smartPayrollCompanyName'])

function readLegacyState() {
  const state: Record<string, unknown> = {}
  for (const key of persistedKeys) {
    const saved = localStorage.getItem(key)
    if (saved === null) continue
    if (rawStringKeys.has(key)) {
      state[key] = saved
      continue
    }
    try {
      state[key] = JSON.parse(saved)
    } catch {
      throw new Error(`تعذر ترحيل البيانات القديمة في الحقل ${key}؛ لم تُحذف البيانات من المتصفح.`)
    }
  }
  return state
}

function AuthGate() {
  const [view, setView] = useState<'loading' | 'setup' | 'login' | 'ready' | 'error'>('loading')
  const [username, setUsername] = useState('')
  const [authenticatedUsername, setAuthenticatedUsername] = useState('')
  const [authenticatedDisplayName, setAuthenticatedDisplayName] = useState('')
  const [initialState, setInitialState] = useState<PayrollAppState>({})
  const [password, setPassword] = useState('')
  const [error, setError] = useState('')
  const [busy, setBusy] = useState(false)

  const prepareSession = useCallback(async (status: AuthStatus) => {
    if (!status.authenticated || !status.username) {
      setView(status.setupRequired ? 'setup' : 'login')
      return
    }
    const stored = await apiRequest<ServerState>('/api/state')
    let restoredState = stored.state
    if (!restoredState) {
      restoredState = readLegacyState()
      await apiRequest('/api/state', {
        method: 'PUT',
        body: JSON.stringify({ state: restoredState }),
      })
    }
    for (const key of persistedKeys) localStorage.removeItem(key)
    setInitialState(restoredState)
    setAuthenticatedUsername(status.username)
    setAuthenticatedDisplayName(status.displayName || status.username)
    setError('')
    setView('ready')
  }, [])

  const refresh = useCallback(async () => {
    try {
      const status = await apiRequest<AuthStatus>('/api/auth/status')
      await prepareSession(status)
    } catch (requestError) {
      setError(requestError instanceof Error ? requestError.message : 'تعذر الاتصال بخادم التطبيق.')
      setView('error')
    }
  }, [prepareSession])

  useEffect(() => {
    const timer = window.setTimeout(() => { void refresh() }, 0)
    const handleExpiredSession = () => {
      setAuthenticatedUsername('')
      setAuthenticatedDisplayName('')
      setPassword('')
      setError('انتهت الجلسة. سجل الدخول مرة أخرى.')
      setView('login')
    }
    window.addEventListener('payroll-auth-expired', handleExpiredSession)
    return () => {
      window.clearTimeout(timer)
      window.removeEventListener('payroll-auth-expired', handleExpiredSession)
    }
  }, [refresh])

  const submitCredentials = async (event: React.FormEvent<HTMLFormElement>) => {
    event.preventDefault()
    setBusy(true)
    setError('')
    try {
      const route = view === 'setup' ? '/api/auth/setup' : '/api/auth/login'
      const status = await apiRequest<AuthStatus>(route, {
        method: 'POST',
        body: JSON.stringify({ username, password }),
      })
      await prepareSession(status)
      setPassword('')
    } catch (requestError) {
      setError(requestError instanceof Error ? requestError.message : 'تعذر تسجيل الدخول.')
    } finally {
      setBusy(false)
    }
  }

  const logout = async () => {
    try {
      await apiRequest('/api/auth/logout', { method: 'POST' })
      setAuthenticatedUsername('')
      setAuthenticatedDisplayName('')
      setPassword('')
      setView('login')
    } catch (requestError) {
      setError(requestError instanceof Error ? requestError.message : 'تعذر تسجيل الخروج.')
      setView('error')
    }
  }

  if (view === 'ready') {
    return (
      <PayrollApp
        username={authenticatedUsername}
        displayName={authenticatedDisplayName}
        onDisplayNameChange={setAuthenticatedDisplayName}
        onLogout={logout}
        initialState={initialState}
      />
    )
  }

  return (
    <main className="auth-page" dir="rtl">
      <section className="auth-card">
        <div className="auth-brand-mark">SP</div>
        <h1>Smart Payroll</h1>
        <p className="auth-description">
          {view === 'setup'
            ? 'أنشئ حساب المدير الأول لحماية بيانات الرواتب على هذا الجهاز.'
            : 'سجّل الدخول للوصول إلى بيانات الرواتب المحفوظة محليًا.'}
        </p>
        {view === 'loading' && <p className="auth-feedback">جارٍ الاتصال بالتطبيق...</p>}
        {view === 'error' && (
          <div className="auth-error">
            <p>{error}</p>
            <button
              type="button"
              className="primary-button"
              onClick={() => {
                setError('')
                setView('loading')
                void refresh()
              }}
            >
              إعادة المحاولة
            </button>
          </div>
        )}
        {(view === 'setup' || view === 'login') && (
          <form className="auth-form" onSubmit={submitCredentials}>
            <label>
              اسم المستخدم
              <input
                autoComplete="username"
                minLength={3}
                maxLength={40}
                required
                value={username}
                onChange={(event) => setUsername(event.target.value)}
              />
            </label>
            <label>
              كلمة المرور
              <input
                autoComplete={view === 'setup' ? 'new-password' : 'current-password'}
                minLength={view === 'setup' ? 10 : 1}
                maxLength={128}
                required
                type="password"
                value={password}
                onChange={(event) => setPassword(event.target.value)}
              />
              {view === 'setup' && <small>استخدم 10 أحرف على الأقل.</small>}
            </label>
            {error && <div className="auth-error">{error}</div>}
            <button type="submit" className="primary-button" disabled={busy}>
              {busy ? 'جارٍ التحقق...' : view === 'setup' ? 'إنشاء الحساب' : 'تسجيل الدخول'}
            </button>
          </form>
        )}
        <p className="auth-local-note">يعمل التطبيق محليًا على هذا الجهاز ولا يرسل البيانات إلى الإنترنت.</p>
      </section>
    </main>
  )
}

export default AuthGate
