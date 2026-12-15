import { useEffect, useMemo, useRef, useState } from 'react'
import * as XLSX from '@e965/xlsx'
import { apiRequest } from './api'
import './App.css'

type Page = 'overview' | 'employees' | 'attendance' | 'leaves' | 'advances' | 'payroll' | 'archives' | 'audit' | 'settings'

type PayrollAppProps = {
  username: string
  displayName: string
  onDisplayNameChange: (displayName: string) => void
  onLogout: () => void
  initialState: Record<string, unknown>
}

type AuditEntry = {
  id: number
  occurredAt: string
  actor: string
  actionLabel: string
  category: string
  summary: string
  beforeValue: unknown
  afterValue: unknown
}

type BackupFile = {
  name: string
  createdAt: string
  size: number
}

type BackupPreview = BackupFile & {
  updatedAt: string
  employeeCount: number
  branchCount: number
  archiveCount: number
}

type Employee = {
  id: number
  code: string
  archivedAt?: string
  name: string
  department: string
  branch: string
  salary: number
  workDays: number
  extra: number
  advances: number
  deductions: number
  notes: string
  status: 'نشط' | 'إجازة'
  initials: string
}

function formatEmployeeCode(sequence: number) {
  return `EMP-${String(sequence).padStart(4, '0')}`
}

function getEmployeeCode(employee: Employee) {
  return employee.code.trim() || formatEmployeeCode(employee.id)
}

function assignMissingEmployeeCodes(employees: Employee[]) {
  const reservedCodes = new Set(
    employees.map((employee) => employee.code?.trim().toUpperCase()).filter(Boolean),
  )
  const assignedCodes = new Set<string>()
  let sequence = 1

  return employees.map((employee) => {
    const existingCode = employee.code?.trim().toUpperCase()
    if (existingCode && !assignedCodes.has(existingCode)) {
      assignedCodes.add(existingCode)
      return { ...employee, code: existingCode }
    }

    let code = formatEmployeeCode(sequence)
    while (reservedCodes.has(code) || assignedCodes.has(code)) {
      sequence += 1
      code = formatEmployeeCode(sequence)
    }
    sequence += 1
    assignedCodes.add(code)
    return { ...employee, code }
  })
}

function generateEmployeeCode(employees: Employee[]) {
  const existingCodes = new Set(employees.map((employee) => getEmployeeCode(employee).toUpperCase()))
  let sequence = 1
  let code = formatEmployeeCode(sequence)
  while (existingCodes.has(code)) {
    sequence += 1
    code = formatEmployeeCode(sequence)
  }
  return code
}

function getNextEmployeeId(employees: Employee[]) {
  return employees.reduce((nextId, employee) => Math.max(nextId, employee.id + 1), 1)
}

function findEmployeeByCode(employees: Employee[], value: string) {
  const code = normalizeNumerals(value).trim().toUpperCase()
  const employeeByCode = employees.find((employee) => getEmployeeCode(employee).toUpperCase() === code)
  if (employeeByCode) return employeeByCode

  const legacyCode = code.replace(/^EMP[-\s]?/, '')
  if (!/^\d+$/.test(legacyCode)) return undefined
  const legacyId = Number(legacyCode)
  return Number.isSafeInteger(legacyId)
    ? employees.find((employee) => employee.id === legacyId)
    : undefined
}

type PayrollAdjustment = {
  id: number
  employeeId: number
  type: 'إضافي' | 'خصم'
  date: string
  unit: 'يوم' | 'ساعة'
  quantity: number
  amount: number
}

type EmployeeAdvance = {
  id: number
  employeeId: number
  amount: number
  date: string
  notes: string
  deductionType: 'فوري' | 'دفعات'
  installmentCount: number
  installmentAmount: number
  startDeductionDate: string
}

type PayrollEmployeeStatus = {
  employeeId: number
  periodKey: string
  status: 'مستحق للصرف' | 'مصروف' | 'مصروف جزئي' | 'معلق'
  paidAmount: number
  paidDate: string
  reason: string
  carriedBalanceSettled?: boolean
}

type PayrollArchiveRow = {
  employeeId: number
  name: string
  branch: string
  salary: number
  workDays: number
  due: number
  extra: number
  advance: number
  deduction: number
  net: number
  paymentStatus: PayrollEmployeeStatus['status']
  paidAmount: number
  remaining: number
  carriedBalance?: number
  notes: string
}

type PayrollArchive = {
  startDate: string
  endDate: string
  branch: string
  closedAt: string
  totalNet: number
  rows: PayrollArchiveRow[]
}

type CarriedPayrollBalance = {
  employeeId: number
  periodKey: string
  amount: number
  reason: string
}

let appStateSaveQueue: Promise<unknown> = Promise.resolve()

function saveAppState(state: Record<string, unknown>) {
  const save = appStateSaveQueue.catch(() => undefined).then(() => apiRequest('/api/state', {
    method: 'PUT',
    body: JSON.stringify({ state }),
  }))
  appStateSaveQueue = save
  return save
}

function getStoredState<T>(
  state: Record<string, unknown>,
  key: string,
  fallback: T,
  isExpectedType: (value: unknown) => value is T,
) {
  const value = state[key]
  return isExpectedType(value) ? value : fallback
}

function isObjectRecord(value: unknown): value is Record<string, unknown> {
  return typeof value === 'object' && value !== null && !Array.isArray(value)
}

function isStringArray(value: unknown): value is string[] {
  return Array.isArray(value) && value.every((item) => typeof item === 'string')
}

const navItems: { id: Page; label: string; icon: string }[] = [
  { id: 'overview', label: 'نظرة عامة', icon: '▦' },
  { id: 'employees', label: 'الموظفون', icon: '♙' },
  { id: 'attendance', label: 'الحضور والانصراف', icon: '◷' },
  { id: 'leaves', label: 'الإضافي والخصومات', icon: '±' },
  { id: 'advances', label: 'السلف', icon: '¤' },
  { id: 'payroll', label: 'المرتبات', icon: '₪' },
  { id: 'archives', label: 'أرشيف الفترات', icon: '▤' },
  { id: 'audit', label: 'سجل التدقيق', icon: '◉' },
  { id: 'settings', label: 'الإعدادات', icon: '⚙' },
]

const auditCategoryLabels: Record<string, string> = {
  employees: 'الموظفون',
  settings: 'الإعدادات',
  attendance: 'الحضور والانصراف',
  adjustments: 'الإضافي والخصومات',
  advances: 'السلف',
  payroll: 'أرشيف المرتبات',
  payments: 'الصرف والأرصدة المرحلة',
  security: 'الدخول والأمان',
  backups: 'النسخ الاحتياطية',
}

function formatNumber(value: number) {
  return new Intl.NumberFormat('ar-EG').format(value)
}

function normalizeNumerals(value: string) {
  return value
    .replace(/[٠-٩]/g, (digit) => String(digit.charCodeAt(0) - 0x0660))
    .replace(/[۰-۹]/g, (digit) => String(digit.charCodeAt(0) - 0x06f0))
    .replace(/٫/g, '.')
    .replace(/٬/g, '')
}

function parseImportDate(value: string) {
  const normalized = normalizeNumerals(value).trim()
  const isoDate = /^(\d{4})-(\d{1,2})-(\d{1,2})$/.exec(normalized)
  const localDate = /^(\d{1,2})[/-](\d{1,2})[/-](\d{4})$/.exec(normalized)
  if (!isoDate && !localDate) return null

  let year: number
  let month: number
  let day: number
  if (isoDate) {
    year = Number(isoDate[1])
    month = Number(isoDate[2])
    day = Number(isoDate[3])
  } else {
    const first = Number(localDate?.[1])
    const second = Number(localDate?.[2])
    year = Number(localDate?.[3])
    if (first > 12 && second <= 12) {
      day = first
      month = second
    } else if (second > 12 && first <= 12) {
      month = first
      day = second
    } else {
      day = first
      month = second
    }
  }

  const date = new Date(year, month - 1, day)
  if (
    date.getFullYear() !== year ||
    date.getMonth() !== month - 1 ||
    date.getDate() !== day
  ) return null
  return toLocalDateKey(date)
}

function getDateRange(startDate: string, endDate: string) {
  const start = new Date(`${startDate}T00:00:00`)
  const end = new Date(`${endDate}T00:00:00`)
  const dates: Date[] = []
  if (Number.isNaN(start.getTime()) || Number.isNaN(end.getTime()) || start > end) return dates
  for (const date = new Date(start); date <= end; date.setDate(date.getDate() + 1)) {
    dates.push(new Date(date))
  }
  return dates
}

function toLocalDateKey(date: Date) {
  const year = date.getFullYear()
  const month = String(date.getMonth() + 1).padStart(2, '0')
  const day = String(date.getDate()).padStart(2, '0')
  return `${year}-${month}-${day}`
}

function getCurrentMonthRange() {
  const today = new Date()
  return {
    startDate: toLocalDateKey(new Date(today.getFullYear(), today.getMonth(), 1)),
    endDate: toLocalDateKey(new Date(today.getFullYear(), today.getMonth() + 1, 0)),
  }
}

function formatPeriodLabel(startDate: string, endDate: string) {
  const start = new Date(`${startDate}T00:00:00`)
  const end = new Date(`${endDate}T00:00:00`)
  if (Number.isNaN(start.getTime()) || Number.isNaN(end.getTime()) || start > end) {
    return 'فترة غير محددة'
  }
  if (start.getFullYear() === end.getFullYear() && start.getMonth() === end.getMonth()) {
    return `شهر ${new Intl.DateTimeFormat('ar-EG', { month: 'long', year: 'numeric' }).format(end)}`
  }
  const dateFormatter = new Intl.DateTimeFormat('ar-EG', { year: 'numeric', month: 'short', day: 'numeric' })
  return `من ${dateFormatter.format(start)} إلى ${dateFormatter.format(end)}`
}

function getEmployeeDue(employee: Employee, workDaysOverride?: number, periodDays = 26) {
  const workDays = workDaysOverride ?? (Number.isFinite(employee.workDays) ? employee.workDays : 26)
  const safePeriodDays = Math.max(periodDays, 1)
  return Math.round(employee.salary * Math.min(Math.max(workDays, 0), safePeriodDays) / safePeriodDays)
}

function calculateAdjustmentAmount(employee: Employee, unit: 'يوم' | 'ساعة', quantity: number, workHoursPerDay = 8, workDaysPerMonth = 26) {
  const dailyRate = employee.salary / workDaysPerMonth
  const hourlyRate = dailyRate / workHoursPerDay
  return Math.round((unit === 'يوم' ? dailyRate : hourlyRate) * quantity)
}

export function PayrollApp({ username, displayName, onDisplayNameChange, onLogout, initialState }: PayrollAppProps) {
  const [page, setPage] = useState<Page>('overview')
  const [managerName, setManagerName] = useState(displayName)
  const [managerNameError, setManagerNameError] = useState('')
  const [managerNameSaved, setManagerNameSaved] = useState(false)
  const [managerNameBusy, setManagerNameBusy] = useState(false)
  const [currentPassword, setCurrentPassword] = useState('')
  const [newPassword, setNewPassword] = useState('')
  const [confirmPassword, setConfirmPassword] = useState('')
  const [passwordError, setPasswordError] = useState('')
  const [passwordSaved, setPasswordSaved] = useState(false)
  const [passwordBusy, setPasswordBusy] = useState(false)
  const [showClosePreview, setShowClosePreview] = useState(false)
  const [auditEntries, setAuditEntries] = useState<AuditEntry[]>([])
  const [auditError, setAuditError] = useState('')
  const [auditRefresh, setAuditRefresh] = useState(0)
  const [backupFiles, setBackupFiles] = useState<BackupFile[]>([])
  const [backupError, setBackupError] = useState('')
  const [backupMessage, setBackupMessage] = useState('')
  const [backupBusy, setBackupBusy] = useState(false)
  const [backupPreview, setBackupPreview] = useState<BackupPreview | null>(null)
  const [backupPreviewBusy, setBackupPreviewBusy] = useState('')
  const [backupRestoreBusy, setBackupRestoreBusy] = useState(false)
  const [backupRestoreError, setBackupRestoreError] = useState('')
  const [storageError, setStorageError] = useState('')
  const [saveRetry, setSaveRetry] = useState(0)
  const [sidebarCollapsed, setSidebarCollapsed] = useState(
    localStorage.getItem('smartPayrollSidebarCollapsed') === 'true',
  )
  const [todayInfo] = useState(() => {
    const today = new Date()
    return { key: toLocalDateKey(today), label: today.toLocaleDateString('ar-EG') }
  })
  const [allEmployees, setEmployees] = useState<Employee[]>(() =>
    assignMissingEmployeeCodes(
      getStoredState(initialState, 'smartPayrollEmployees', [], (value): value is Employee[] => Array.isArray(value)),
    ),
  )
  const employees = useMemo(() => allEmployees.filter((employee) => !employee.archivedAt), [allEmployees])
  const archivedEmployees = useMemo(() => allEmployees.filter((employee) => Boolean(employee.archivedAt)), [allEmployees])
  const [search, setSearch] = useState('')
  const [employeeNameSearch, setEmployeeNameSearch] = useState('')
  const [employeeBranchFilter, setEmployeeBranchFilter] = useState('الكل')
  const [showArchivedEmployees, setShowArchivedEmployees] = useState(false)
  const [employeePendingArchive, setEmployeePendingArchive] = useState<Employee | null>(null)
  const [showEmployeeModal, setShowEmployeeModal] = useState(false)
  const [showPrintPreview, setShowPrintPreview] = useState(false)
  const [showPayrollPrintPreview, setShowPayrollPrintPreview] = useState(false)
  const [editingEmployee, setEditingEmployee] = useState<Employee | null>(null)
  const [employeeFormError, setEmployeeFormError] = useState('')
  const [companyName, setCompanyName] = useState(() =>
    getStoredState(initialState, 'smartPayrollCompanyName', '', (value): value is string => typeof value === 'string'),
  )
  const [branches, setBranches] = useState(() =>
    getStoredState(initialState, 'smartPayrollBranches', [], isStringArray),
  )
  const branchInputToFocus = useRef<number | null>(null)
  const [settingsSaved, setSettingsSaved] = useState(false)
  const [settingsError, setSettingsError] = useState('')
  const [adjustmentEmployeeName, setAdjustmentEmployeeName] = useState('')
  const [adjustmentUnit, setAdjustmentUnit] = useState<'يوم' | 'ساعة'>('ساعة')
  const [adjustmentQuantity, setAdjustmentQuantity] = useState('')
  const [workHoursPerDay, setWorkHoursPerDay] = useState(() =>
    Number(initialState.smartPayrollWorkHoursPerDay) || 8,
  )
  const [workDaysPerMonth, setWorkDaysPerMonth] = useState(() =>
    Number(initialState.smartPayrollWorkDaysPerMonth) || 26,
  )
  const [importMessage, setImportMessage] = useState('')
  const [selectedPayrollBranch, setSelectedPayrollBranch] = useState('الكل')
  const [payrollDateRange, setPayrollDateRange] = useState(getCurrentMonthRange)
  const payrollStartDate = payrollDateRange.startDate
  const payrollEndDate = payrollDateRange.endDate
  const setPayrollStartDate = (startDate: string) =>
    setPayrollDateRange((current) => ({ ...current, startDate }))
  const setPayrollEndDate = (endDate: string) =>
    setPayrollDateRange((current) => ({ ...current, endDate }))
  const [payrollArchives, setPayrollArchives] = useState<Record<string, PayrollArchive>>(() =>
    getStoredState(initialState, 'smartPayrollArchives', {}, isObjectRecord) as Record<string, PayrollArchive>,
  )
  const [archiveSearch, setArchiveSearch] = useState('')
  const [archiveBranchFilter, setArchiveBranchFilter] = useState('الكل')
  const [selectedArchiveKey, setSelectedArchiveKey] = useState<string | null>(null)
  const [payrollPeriodStatus, setPayrollPeriodStatus] = useState('')
  const [payrollEmployeeStatuses, setPayrollEmployeeStatuses] = useState<PayrollEmployeeStatus[]>(() =>
    getStoredState(initialState, 'smartPayrollEmployeeStatuses', [], (value): value is PayrollEmployeeStatus[] => Array.isArray(value)),
  )
  const [carriedBalances, setCarriedBalances] = useState<CarriedPayrollBalance[]>(() =>
    getStoredState(initialState, 'smartPayrollCarriedBalances', [], (value): value is CarriedPayrollBalance[] => Array.isArray(value)),
  )
  const [attendanceBranch, setAttendanceBranch] = useState(branches[0] || '')
  const [attendanceRecords, setAttendanceRecords] = useState<Record<string, boolean>>(() =>
    getStoredState(initialState, 'smartPayrollAttendance', {}, isObjectRecord) as Record<string, boolean>,
  )
  const [attendanceImportMessage, setAttendanceImportMessage] = useState('')
  const [attendanceSaveMessage, setAttendanceSaveMessage] = useState('')
  const [attendanceSaveError, setAttendanceSaveError] = useState(false)
  const [adjustments, setAdjustments] = useState<PayrollAdjustment[]>(() =>
    getStoredState(initialState, 'smartPayrollAdjustments', [], (value): value is PayrollAdjustment[] => Array.isArray(value)),
  )
  const [advances, setAdvances] = useState<EmployeeAdvance[]>(() =>
    getStoredState(initialState, 'smartPayrollAdvances', [], (value): value is EmployeeAdvance[] => Array.isArray(value)),
  )
  const [advanceImportMessage, setAdvanceImportMessage] = useState('')
  const [advanceImportError, setAdvanceImportError] = useState(false)

  const persistedAppState = useMemo(() => ({
    smartPayrollEmployees: allEmployees,
    smartPayrollBranches: branches,
    smartPayrollCompanyName: companyName,
    smartPayrollWorkHoursPerDay: workHoursPerDay,
    smartPayrollWorkDaysPerMonth: workDaysPerMonth,
    smartPayrollAttendance: attendanceRecords,
    smartPayrollAdjustments: adjustments,
    smartPayrollAdvances: advances,
    smartPayrollArchives: payrollArchives,
    smartPayrollEmployeeStatuses: payrollEmployeeStatuses,
    smartPayrollCarriedBalances: carriedBalances,
  }), [
    allEmployees,
    branches,
    companyName,
    workHoursPerDay,
    workDaysPerMonth,
    attendanceRecords,
    adjustments,
    advances,
    payrollArchives,
    payrollEmployeeStatuses,
    carriedBalances,
  ])

  useEffect(() => {
    let active = true
    const timer = window.setTimeout(() => {
      const save = saveAppState(persistedAppState)
      void save.then(() => {
        if (active) setStorageError('')
      }).catch((error: unknown) => {
        if (!active) return
        setStorageError(error instanceof Error ? error.message : 'تعذر حفظ البيانات محليًا.')
      })
    }, 250)
    return () => {
      active = false
      window.clearTimeout(timer)
    }
  }, [persistedAppState, saveRetry])

  useEffect(() => {
    if (page !== 'audit') return
    let active = true
    void apiRequest<{ events: AuditEntry[] }>('/api/audit?limit=200')
      .then(({ events }) => {
        if (active) {
          setAuditEntries(events)
          setAuditError('')
        }
      })
      .catch((error: unknown) => {
        if (active) setAuditError(error instanceof Error ? error.message : 'تعذر تحميل سجل التدقيق.')
      })
    return () => { active = false }
  }, [page, auditRefresh])

  useEffect(() => {
    if (page !== 'settings') return
    let active = true
    void apiRequest<{ backups: BackupFile[] }>('/api/backups')
      .then(({ backups }) => {
        if (active) {
          setBackupFiles(backups)
          setBackupError('')
        }
      })
      .catch((error: unknown) => {
        if (active) setBackupError(error instanceof Error ? error.message : 'تعذر تحميل النسخ الاحتياطية.')
      })
    return () => { active = false }
  }, [page])

  const createBackup = async () => {
    setBackupBusy(true)
    setBackupMessage('')
    try {
      const result = await apiRequest<{ backups: BackupFile[] }>('/api/backups', { method: 'POST' })
      setBackupFiles(result.backups)
      setBackupError('')
      setBackupMessage('تم إنشاء النسخة الاحتياطية بنجاح.')
      setAuditRefresh((current) => current + 1)
    } catch (error) {
      setBackupError(error instanceof Error ? error.message : 'تعذر إنشاء النسخة الاحتياطية.')
    } finally {
      setBackupBusy(false)
    }
  }

  const previewBackup = async (name: string) => {
    setBackupPreviewBusy(name)
    setBackupRestoreError('')
    try {
      const preview = await apiRequest<BackupPreview>(
        `/api/backups/preview?name=${encodeURIComponent(name)}`,
      )
      setBackupPreview(preview)
    } catch (error) {
      setBackupRestoreError(error instanceof Error ? error.message : 'تعذر معاينة النسخة الاحتياطية.')
    } finally {
      setBackupPreviewBusy('')
    }
  }

  const restoreBackup = async () => {
    if (!backupPreview) return
    setBackupRestoreBusy(true)
    setBackupRestoreError('')
    try {
      await saveAppState(persistedAppState)
      await apiRequest('/api/backups/restore', {
        method: 'POST',
        body: JSON.stringify({ name: backupPreview.name }),
      })
      window.location.reload()
    } catch (error) {
      setBackupRestoreError(error instanceof Error ? error.message : 'تعذر استعادة النسخة الاحتياطية.')
    } finally {
      setBackupRestoreBusy(false)
    }
  }

  const saveManagerName = async (event: React.FormEvent<HTMLFormElement>) => {
    event.preventDefault()
    setManagerNameBusy(true)
    setManagerNameError('')
    setManagerNameSaved(false)
    try {
      const result = await apiRequest<{ displayName: string }>('/api/account', {
        method: 'PUT',
        body: JSON.stringify({ displayName: managerName }),
      })
      setManagerName(result.displayName)
      onDisplayNameChange(result.displayName)
      setManagerNameSaved(true)
    } catch (requestError) {
      setManagerNameError(requestError instanceof Error ? requestError.message : 'تعذر حفظ اسم مدير النظام.')
    } finally {
      setManagerNameBusy(false)
    }
  }

  const changePassword = async (event: React.FormEvent<HTMLFormElement>) => {
    event.preventDefault()
    setPasswordBusy(true)
    setPasswordError('')
    setPasswordSaved(false)
    try {
      await apiRequest<{ changed: boolean }>('/api/auth/change-password', {
        method: 'POST',
        body: JSON.stringify({ currentPassword, newPassword, confirmPassword }),
      })
      setCurrentPassword('')
      setNewPassword('')
      setConfirmPassword('')
      setPasswordSaved(true)
    } catch (requestError) {
      setPasswordError(requestError instanceof Error ? requestError.message : 'تعذر تغيير كلمة المرور.')
    } finally {
      setPasswordBusy(false)
    }
  }

  useEffect(() => {
    const branchIndex = branchInputToFocus.current
    if (branchIndex === null) return
    const input = document.getElementById(`branch-name-${branchIndex}`)
    input?.focus()
    branchInputToFocus.current = null
  }, [branches.length])

  useEffect(() => {
    localStorage.setItem('smartPayrollSidebarCollapsed', String(sidebarCollapsed))
  }, [sidebarCollapsed])

  const filteredEmployees = useMemo(
    () => employees.filter((employee) => {
      const matchesName = `${employee.name} ${employee.department} ${employee.branch}`
        .toLowerCase()
        .includes(employeeNameSearch.trim().toLowerCase())
      const matchesBranch = employeeBranchFilter === 'الكل' || employee.branch === employeeBranchFilter
      return matchesName && matchesBranch
    }),
    [employees, employeeNameSearch, employeeBranchFilter],
  )
  const archivedPeriods = Object.entries(payrollArchives)
    .filter(([, archive]) => Boolean(archive && Array.isArray(archive.rows)))
    .map(([periodKey, archive]) => {
      const fullyPaidCount = archive.rows.filter((row) => row.paymentStatus === 'مصروف').length
      const partiallyPaidCount = archive.rows.filter((row) => row.paymentStatus === 'مصروف جزئي').length
      return {
        periodKey,
        archive,
        fullyPaidCount,
        partiallyPaidCount,
        unpaidCount: archive.rows.length - fullyPaidCount - partiallyPaidCount,
        carriedForward: archive.rows.reduce((total, row) => total + (Number(row.remaining) || 0), 0),
      }
    })
    .sort((left, right) =>
      right.archive.endDate.localeCompare(left.archive.endDate) ||
      right.archive.closedAt.localeCompare(left.archive.closedAt),
    )
  const archiveBranches = [...new Set(archivedPeriods.map(({ archive }) => archive.branch).filter((branch) => branch !== 'الكل'))]
    .sort((a, b) => a.localeCompare(b, 'ar'))
  const filteredArchivedPeriods = archivedPeriods.filter(({ archive, periodKey }) => {
    const searchTerm = archiveSearch.trim().toLowerCase()
    const matchesSearch = !searchTerm ||
      `${archive.startDate} ${archive.endDate} ${archive.branch} ${periodKey}`.toLowerCase().includes(searchTerm)
    return matchesSearch && (archiveBranchFilter === 'الكل' || archive.branch === archiveBranchFilter)
  })
  const selectedArchive = selectedArchiveKey ? payrollArchives[selectedArchiveKey] : undefined
  const hasCompanyName = Boolean(companyName.trim())
  const companyPrintName = companyName.trim() || 'اسم الشركة غير محدد'

  const payrollPeriodDates = getDateRange(payrollStartDate, payrollEndDate)
  const getPayrollWorkDays = (employee: Employee) => {
    const recordedDays = payrollPeriodDates.filter(
      (date) => attendanceRecords[`${employee.id}-${toLocalDateKey(date)}`] === true,
    ).length
    const hasAttendanceData = payrollPeriodDates.some(
      (date) => Object.prototype.hasOwnProperty.call(attendanceRecords, `${employee.id}-${toLocalDateKey(date)}`),
    )
    return hasAttendanceData
      ? recordedDays
      : (Number.isFinite(employee.workDays) ? employee.workDays : workDaysPerMonth)
  }
  const getAdjustmentTotals = (employee: Employee) => adjustments
    .filter((item) =>
      item.employeeId === employee.id &&
      item.date >= payrollStartDate &&
      item.date <= payrollEndDate,
    )
    .reduce(
      (total, item) => ({
        extra: total.extra + (item.type === 'إضافي' ? item.amount : 0),
        deduction: total.deduction + (item.type === 'خصم' ? item.amount : 0),
      }),
      { extra: 0, deduction: 0 },
    )
  const getAdvanceTotal = (employee: Employee) => advances.reduce((total, item) => {
    if (item.employeeId !== employee.id) return total
    if (!item.deductionType) {
      return item.date >= payrollStartDate && item.date <= payrollEndDate
        ? total + item.amount
        : total
    }
    if (item.deductionType === 'فوري') {
      const deductionDate = item.startDeductionDate || item.date
      return deductionDate >= payrollStartDate && deductionDate <= payrollEndDate
        ? total + item.amount
        : total
    }
    const start = new Date(`${item.startDeductionDate || item.date}T00:00:00`)
    let installments = 0
    if (Number.isNaN(start.getTime())) return total
    for (let index = 0; index < (item.installmentCount || 0); index += 1) {
      const deductionDate = new Date(start)
      deductionDate.setMonth(deductionDate.getMonth() + index)
      const dateKey = toLocalDateKey(deductionDate)
      if (dateKey >= payrollStartDate && dateKey <= payrollEndDate) {
        installments += index === (item.installmentCount || 0) - 1
          ? item.amount - item.installmentAmount * ((item.installmentCount || 1) - 1)
          : item.installmentAmount
      }
    }
    return total + installments
  }, 0)
  const getPayrollDue = (employee: Employee) =>
    getEmployeeDue(employee, getPayrollWorkDays(employee), workDaysPerMonth) +
    getAdjustmentTotals(employee).extra
  const getCarriedBalance = (employeeId: number) =>
    carriedBalances
      .filter((item) => item.employeeId === employeeId)
      .reduce((sum, item) => sum + item.amount, 0)
  const currentPeriodKey = `${payrollStartDate}_${payrollEndDate}_${selectedPayrollBranch}`
  const currentPeriodArchive = payrollArchives[currentPeriodKey]
  const isPayrollPeriodClosed = Boolean(currentPeriodArchive)
  const getPayrollArchiveRow = (employeeId: number) =>
    currentPeriodArchive?.rows.find((row) => row.employeeId === employeeId)
  const calculatePayrollNet = (employee: Employee) => {
    const baseDue = getEmployeeDue(employee, getPayrollWorkDays(employee), workDaysPerMonth)
    const totals = getAdjustmentTotals(employee)
    return baseDue + totals.extra - totals.deduction - getAdvanceTotal(employee) + getCarriedBalance(employee.id)
  }
  const getPayrollNet = (employee: Employee) => {
    const archivedNet = isPayrollPeriodClosed ? getPayrollArchiveRow(employee.id)?.net : undefined
    return archivedNet ?? calculatePayrollNet(employee)
  }
  const getPayrollEmployeeCarriedBalance = (employee: Employee) => {
    if (!isPayrollPeriodClosed) return getCarriedBalance(employee.id)
    const archivedRow = getPayrollArchiveRow(employee.id)
    if (archivedRow?.carriedBalance !== undefined) return archivedRow.carriedBalance
    if (
      archivedRow &&
      [archivedRow.net, archivedRow.due, archivedRow.advance, archivedRow.deduction].every(Number.isFinite)
    ) {
      return archivedRow.net - archivedRow.due + archivedRow.advance + archivedRow.deduction
    }
    return getCarriedBalance(employee.id)
  }

  const payrollStatsEmployees = selectedPayrollBranch === 'الكل'
    ? employees
    : employees.filter((employee) => employee.branch === selectedPayrollBranch)
  const netPayroll = payrollStatsEmployees.reduce((total, employee) => total + getPayrollNet(employee), 0)
  const overviewNetPayroll = employees.reduce((total, employee) => {
    const archive = payrollArchives[`${payrollStartDate}_${payrollEndDate}_الكل`] ??
      payrollArchives[`${payrollStartDate}_${payrollEndDate}_${employee.branch}`]
    const archivedNet = archive?.rows.find((row) => row.employeeId === employee.id)?.net
    return total + (archivedNet ?? calculatePayrollNet(employee))
  }, 0)
  const archiveTotalsByPeriod = new Map<string, { month: string; companyTotal?: number; branchTotal: number }>()
  Object.values(payrollArchives).forEach((archive) => {
    if (!archive.endDate || !Number.isFinite(archive.totalNet)) return
    const key = `${archive.startDate}|${archive.endDate}`
    const totals = archiveTotalsByPeriod.get(key) || { month: archive.endDate.slice(0, 7), branchTotal: 0 }
    if (archive.branch === 'الكل') totals.companyTotal = archive.totalNet
    else totals.branchTotal += archive.totalNet
    archiveTotalsByPeriod.set(key, totals)
  })
  const archivedTotalsByMonth = new Map<string, number>()
  archiveTotalsByPeriod.forEach((totals) => {
    archivedTotalsByMonth.set(
      totals.month,
      (archivedTotalsByMonth.get(totals.month) || 0) + (totals.companyTotal ?? totals.branchTotal),
    )
  })
  const periodEnd = new Date(`${payrollEndDate}T00:00:00`)
  const payrollTrend = Number.isNaN(periodEnd.getTime()) ? [] : Array.from({ length: 6 }, (_, index) => {
    const month = new Date(periodEnd.getFullYear(), periodEnd.getMonth() - 5 + index, 1)
    const monthKey = toLocalDateKey(month).slice(0, 7)
    return {
      monthKey,
      label: new Intl.DateTimeFormat('ar-EG', { month: 'short', year: '2-digit' }).format(month),
      total: monthKey === payrollEndDate.slice(0, 7)
        ? overviewNetPayroll
        : archivedTotalsByMonth.get(monthKey) || 0,
    }
  })
  const maxPayrollTrend = Math.max(...payrollTrend.map((month) => month.total), 0)
  const todayKey = todayInfo.key
  const activeEmployees = employees.filter((employee) => employee.status === 'نشط')
  const presentToday = activeEmployees.filter((employee) =>
    attendanceRecords[`${employee.id}-${todayKey}`] === true,
  ).length
  const trackedToday = activeEmployees.filter((employee) =>
    Object.prototype.hasOwnProperty.call(attendanceRecords, `${employee.id}-${todayKey}`),
  ).length
  const absentToday = trackedToday - presentToday
  const notTrackedToday = activeEmployees.length - trackedToday
  const attendanceRate = activeEmployees.length > 0
    ? Math.round((presentToday / activeEmployees.length) * 100)
    : 0
  const attendanceGradient = activeEmployees.length > 0
    ? `conic-gradient(#5dca8b 0 ${(presentToday / activeEmployees.length) * 100}%, #ec7a7a ${(presentToday / activeEmployees.length) * 100}% ${((presentToday + absentToday) / activeEmployees.length) * 100}%, #e8eaf0 ${((presentToday + absentToday) / activeEmployees.length) * 100}% 100%)`
    : 'conic-gradient(#e8eaf0 0 100%)'
  const getPayrollEmployeeStatus = (employeeId: number) =>
    payrollEmployeeStatuses.find(
      (item) => item.employeeId === employeeId && item.periodKey === currentPeriodKey,
    )
  const getPayrollEmployeePaidAmount = (employee: Employee) => {
    const status = getPayrollEmployeeStatus(employee.id)
    if (status?.status === 'مصروف') return Math.max(getPayrollNet(employee), 0)
    if (status?.status === 'مصروف جزئي') return Math.max(status.paidAmount, 0)
    return 0
  }
  const getPayrollEmployeeRemaining = (employee: Employee) =>
    isPayrollPeriodClosed
      ? getPayrollArchiveRow(employee.id)?.remaining ?? getCarriedBalance(employee.id)
      : Math.max(getPayrollNet(employee) - getPayrollEmployeePaidAmount(employee), 0)
  const closePreviewStats = {
    fullyPaidCount: payrollStatsEmployees.filter((employee) =>
      getPayrollEmployeeStatus(employee.id)?.status === 'مصروف',
    ).length,
    partiallyPaidCount: payrollStatsEmployees.filter((employee) =>
      getPayrollEmployeeStatus(employee.id)?.status === 'مصروف جزئي',
    ).length,
    unpaidCount: payrollStatsEmployees.filter((employee) =>
      !['مصروف', 'مصروف جزئي'].includes(getPayrollEmployeeStatus(employee.id)?.status || ''),
    ).length,
    totalPaid: payrollStatsEmployees.reduce((sum, employee) =>
      sum + getPayrollEmployeePaidAmount(employee), 0,
    ),
    totalRemaining: payrollStatsEmployees.reduce((sum, employee) =>
      sum + getPayrollEmployeeRemaining(employee), 0,
    ),
  }
  const invalidPartialPaymentEmployees = payrollStatsEmployees.filter((employee) => {
    const status = getPayrollEmployeeStatus(employee.id)
    const paidAmount = Number(status?.paidAmount)
    return status?.status === 'مصروف جزئي' &&
      (!Number.isFinite(paidAmount) || paidAmount <= 0 || paidAmount > Math.max(getPayrollNet(employee), 0))
  })
  const invalidPayrollAmountEmployees = payrollStatsEmployees.filter((employee) =>
    !Number.isFinite(getPayrollNet(employee)) || getPayrollNet(employee) < 0,
  )
  const zeroValuePaidEmployees = payrollStatsEmployees.filter((employee) =>
    getPayrollEmployeeStatus(employee.id)?.status === 'مصروف' && getPayrollNet(employee) <= 0,
  )
  const missingPaymentDateCount = payrollStatsEmployees.filter((employee) => {
    const status = getPayrollEmployeeStatus(employee.id)
    return ['مصروف', 'مصروف جزئي'].includes(status?.status || '') && !status?.paidDate
  }).length
  const employeesWithoutAttendanceCount = payrollStatsEmployees.filter((employee) =>
    !payrollPeriodDates.some((date) =>
      Object.prototype.hasOwnProperty.call(attendanceRecords, `${employee.id}-${toLocalDateKey(date)}`),
    ),
  ).length
  const employeesWithoutPaymentStatusCount = payrollStatsEmployees.filter((employee) =>
    !getPayrollEmployeeStatus(employee.id),
  ).length
  const closePeriodErrors: string[] = []
  if (payrollPeriodDates.length === 0) closePeriodErrors.push('حدد فترة زمنية صحيحة قبل الإغلاق.')
  if (payrollStatsEmployees.length === 0) closePeriodErrors.push('لا يوجد موظفون ضمن الفرع والفترة المحددين.')
  if (invalidPartialPaymentEmployees.length > 0) {
    closePeriodErrors.push(
      `راجع مبالغ الصرف الجزئي للموظفين: ${invalidPartialPaymentEmployees.map((employee) => employee.name).join('، ')}.`,
    )
  }
  if (invalidPayrollAmountEmployees.length > 0) {
    closePeriodErrors.push(
      `صافي الراتب غير صالح أو سالب للموظفين: ${invalidPayrollAmountEmployees.map((employee) => employee.name).join('، ')}.`,
    )
  }
  if (zeroValuePaidEmployees.length > 0) {
    closePeriodErrors.push(
      `أزيلوا حالة «مصروف» أو راجعوا صافي الراتب للموظفين: ${zeroValuePaidEmployees.map((employee) => employee.name).join('، ')}.`,
    )
  }
  if (missingPaymentDateCount > 0) {
    closePeriodErrors.push(`يوجد ${missingPaymentDateCount} موظفًا بحالة صرف دون تاريخ صرف مسجل.`)
  }
  const closePeriodWarnings: string[] = []
  if (employeesWithoutPaymentStatusCount > 0) {
    closePeriodWarnings.push(`${employeesWithoutPaymentStatusCount} موظفًا لم تُسجل لهم حالة صرف؛ سيُعاملون كغير مصروفين.`)
  }
  if (employeesWithoutAttendanceCount > 0) {
    closePeriodWarnings.push(`${employeesWithoutAttendanceCount} موظفًا بلا سجلات حضور في الفترة؛ سيُحسب المستحق وفق أيام العمل المسجلة بملف الموظف.`)
  }
  if (closePreviewStats.totalRemaining > 0) {
    closePeriodWarnings.push(`سيُرحل مبلغ ${formatNumber(Math.round(closePreviewStats.totalRemaining))} ج.م عن الموظفين غير المصروفين بالكامل.`)
  }
  const updatePayrollEmployeeStatus = (
    employeeId: number,
    status: PayrollEmployeeStatus['status'],
    paidAmount = 0,
    paidDate = '',
    reason = '',
  ) => {
    setPayrollEmployeeStatuses((current) => [
      ...current.filter((item) => !(item.employeeId === employeeId && item.periodKey === currentPeriodKey)),
      { employeeId, periodKey: currentPeriodKey, status, paidAmount, paidDate, reason, carriedBalanceSettled: false },
    ])
  }

  const closePayrollPeriod = () => {
    if (isPayrollPeriodClosed) {
      setPayrollPeriodStatus('هذه الفترة مؤرشفة ومغلقة بالفعل.')
      return false
    }
    if (closePeriodErrors.length > 0) {
      setPayrollPeriodStatus(closePeriodErrors[0])
      return false
    }
    const settlements = payrollStatsEmployees.map((employee) => {
      const status = getPayrollEmployeeStatus(employee.id)
      const carriedBalance = getCarriedBalance(employee.id)
      const payrollNetAmount = getPayrollNet(employee)
      const currentPeriodNet = payrollNetAmount - carriedBalance
      const balanceOffset = Math.min(carriedBalance, Math.max(-currentPeriodNet, 0))
      const remainingCarriedBalance = carriedBalance - balanceOffset
      const paidAmount = getPayrollEmployeePaidAmount(employee)
      const newlyRecordedPayment = status?.carriedBalanceSettled === false &&
        (status.status === 'مصروف' || status.status === 'مصروف جزئي')
      const paidToCarriedBalance = newlyRecordedPayment
        ? Math.min(remainingCarriedBalance, paidAmount)
        : 0
      const paidToCurrentPeriod = newlyRecordedPayment
        ? Math.max(paidAmount - remainingCarriedBalance, 0)
        : status?.status === 'مصروف'
          ? Math.max(currentPeriodNet, 0)
          : 0
      return {
        employee,
        status,
        balanceReduction: balanceOffset + paidToCarriedBalance,
        carryForwardAmount: Math.max(Math.max(currentPeriodNet, 0) - paidToCurrentPeriod, 0),
      }
    })
    const unpaidBalances: CarriedPayrollBalance[] = settlements
      .filter((settlement) => settlement.carryForwardAmount > 0)
      .map(({ employee, status, carryForwardAmount }) => ({
        employeeId: employee.id,
        periodKey: currentPeriodKey,
        amount: carryForwardAmount,
        reason: status?.reason || 'لم يتم الصرف',
      }))
    const remainingEmployeeCount = settlements.filter(
      (settlement) =>
        Math.max(getCarriedBalance(settlement.employee.id) - settlement.balanceReduction, 0) +
          settlement.carryForwardAmount >
        0,
    ).length
    setCarriedBalances((current) => {
      const settledBalances = settlements.reduce((balances, settlement) => {
        let remainingReduction = settlement.balanceReduction
        return balances
          .map((item) => {
            if (item.employeeId !== settlement.employee.id || remainingReduction <= 0) return item
            const settledAmount = Math.min(item.amount, remainingReduction)
            remainingReduction -= settledAmount
            return { ...item, amount: item.amount - settledAmount }
          })
          .filter((item) => item.amount > 0)
      }, current)
      return [...settledBalances, ...unpaidBalances]
    })
    const periodRows = payrollStatsEmployees.map((employee) => ({
      employeeId: employee.id,
      name: employee.name,
      branch: employee.branch,
      salary: employee.salary,
      workDays: getPayrollWorkDays(employee),
      due: getPayrollDue(employee),
      extra: getAdjustmentTotals(employee).extra,
      advance: getAdvanceTotal(employee),
      deduction: getAdjustmentTotals(employee).deduction,
      net: getPayrollNet(employee),
      paymentStatus: getPayrollEmployeeStatus(employee.id)?.status || 'مستحق للصرف',
      paidAmount: getPayrollEmployeePaidAmount(employee),
      carriedBalance: getCarriedBalance(employee.id),
      remaining: getPayrollEmployeeRemaining(employee),
      notes: employee.notes || '',
    }))
    setPayrollArchives((current) => ({
      ...current,
      [currentPeriodKey]: {
        startDate: payrollStartDate,
        endDate: payrollEndDate,
        branch: selectedPayrollBranch,
        closedAt: new Date().toISOString(),
        totalNet: periodRows.reduce((sum, row) => sum + row.net, 0),
        rows: periodRows,
      },
    }))
    setPayrollPeriodStatus(
      remainingEmployeeCount > 0
        ? `تم إغلاق الفترة وأرشفة بياناتها، وتم ترحيل المتبقي عن ${remainingEmployeeCount} موظف.`
        : 'تم إغلاق الفترة وأرشفة بياناتها بنجاح.',
    )
    return true
  }

  const startNextPayrollPeriod = () => {
    const end = new Date(`${payrollEndDate}T00:00:00`)
    if (Number.isNaN(end.getTime())) return
    const nextStart = new Date(end)
    nextStart.setDate(nextStart.getDate() + 1)
    const nextEnd = new Date(nextStart)
    nextEnd.setMonth(nextEnd.getMonth() + 1)
    nextEnd.setDate(nextEnd.getDate() - 1)
    setPayrollStartDate(toLocalDateKey(nextStart))
    setPayrollEndDate(toLocalDateKey(nextEnd))
    setPayrollPeriodStatus('تم إنشاء فترة مرتبات جديدة.')
  }
  const previewAdjustmentEmployee = employees.find((employee) =>
    `${employee.name} - ${employee.branch}` === adjustmentEmployeeName ||
    employee.name === adjustmentEmployeeName,
  )
  const previewAdjustmentAmount = previewAdjustmentEmployee
    ? calculateAdjustmentAmount(
        previewAdjustmentEmployee,
        adjustmentUnit,
        Number(normalizeNumerals(adjustmentQuantity)) || 0,
        workHoursPerDay,
        workDaysPerMonth,
      )
    : 0

  const addEmployee = (event: React.FormEvent<HTMLFormElement>) => {
    event.preventDefault()
    const form = new FormData(event.currentTarget)
    const name = String(form.get('name') || '').trim()
    if (!name) return
    const department = String(form.get('department') || 'عام')
    const branch = String(form.get('branch') || branches[0] || '')
    if (!branch) {
      setEmployeeFormError('أضف فرعًا من الإعدادات قبل تسجيل الموظفين.')
      return
    }
    const salary = Number(normalizeNumerals(String(form.get('salary') || '0')))
    const workDays = Number(normalizeNumerals(String(form.get('workDays') || '26')))
    if (!Number.isFinite(salary) || salary < 0 || !Number.isFinite(workDays) || workDays < 0 || workDays > 31) {
      setEmployeeFormError('تحقق من الراتب وأيام العمل؛ أيام العمل يجب أن تكون من 0 إلى 31.')
      return
    }
    setEmployeeFormError('')
    const extra = 0
    const advances = 0
    const deductions = 0
    const notes = String(form.get('notes') || '').trim()
    if (editingEmployee) {
      setEmployees((current) => current.map((employee) => employee.id === editingEmployee.id
        ? { ...employee, name, department, branch, salary, workDays, extra, advances, deductions, notes, initials: name.slice(0, 2) }
        : employee))
    } else {
      setEmployees((current) => [
        ...current,
        {
          id: getNextEmployeeId(current),
          code: generateEmployeeCode(current),
          name,
          department,
          branch,
          salary,
          workDays,
          extra,
          advances,
          deductions,
          notes,
          status: 'نشط',
          initials: name.slice(0, 2),
        },
      ])
    }
    event.currentTarget.reset()
    setShowEmployeeModal(false)
    setEditingEmployee(null)
  }

  const openAddModal = () => {
    setEditingEmployee(null)
    setEmployeeFormError('')
    setShowEmployeeModal(true)
  }

  const openEditModal = (employee: Employee) => {
    setEditingEmployee(employee)
    setEmployeeFormError('')
    setShowEmployeeModal(true)
  }

  const confirmArchiveEmployee = () => {
    if (!employeePendingArchive) return
    setEmployees((current) => current.map((employee) => employee.id === employeePendingArchive.id
      ? { ...employee, archivedAt: new Date().toISOString() }
      : employee))
    setEmployeePendingArchive(null)
  }

  const restoreArchivedEmployee = (employeeId: number) => {
    setEmployees((current) => current.map((employee) => employee.id === employeeId
      ? { ...employee, archivedAt: undefined }
      : employee))
  }

  const downloadExcelFile = (filename: string, rows: (string | number)[][]) => {
    const csv = rows.map((row) => row.map((cell) => {
      const value = String(cell)
      return /[",\n]/.test(value) ? `"${value.replace(/"/g, '""')}"` : value
    }).join(',')).join('\n')
    const blob = new Blob(['\ufeff', csv], { type: 'text/csv;charset=utf-8' })
    const url = URL.createObjectURL(blob)
    const link = document.createElement('a')
    link.href = url
    link.download = filename
    document.body.appendChild(link)
    link.click()
    link.remove()
    URL.revokeObjectURL(url)
  }

  const exportEmployees = () => {
    downloadExcelFile('employees.csv', [
      ['كود الموظف', 'اسم الموظف', 'اسم الفرع', 'الراتب'],
      ...employees.map((employee) => [getEmployeeCode(employee), employee.name, employee.branch, employee.salary]),
    ])
  }

  const exportAttendance = () => {
    const dates = getDateRange(payrollStartDate, payrollEndDate)
    const branchEmployees = employees.filter((employee) => employee.branch === attendanceBranch)
    const rows: (string | number)[][] = [
      ['كود الموظف', 'اسم الموظف', 'اسم الفرع', 'من تاريخ', 'إلى تاريخ', ...dates.map((date) => toLocalDateKey(date))],
      ...branchEmployees.map((employee) => [
        getEmployeeCode(employee),
        employee.name,
        employee.branch,
        payrollStartDate,
        payrollEndDate,
        ...dates.map((date) => attendanceRecords[`${employee.id}-${toLocalDateKey(date)}`] ? 'حضور' : 'غائب'),
      ]),
    ]
    const worksheet = XLSX.utils.aoa_to_sheet(rows)
    worksheet['!cols'] = rows[0].map((_, columnIndex) => ({
      wch: columnIndex < 5 ? 18 : 14,
    }))
    const workbook = XLSX.utils.book_new()
    XLSX.utils.book_append_sheet(workbook, worksheet, 'الحضور')
    XLSX.writeFile(workbook, `attendance-${attendanceBranch}-${payrollStartDate}-${payrollEndDate}.xlsx`)
  }

  const downloadAdvancesTemplate = () => {
    const today = toLocalDateKey(new Date())
    const rows: (string | number)[][] = [
      ['كود الموظف', 'اسم الموظف', 'اسم الفرع', 'مبلغ السلفة', 'تاريخ السلفة'],
      ...employees.map((employee) => [getEmployeeCode(employee), employee.name, employee.branch, '', today]),
    ]
    const worksheet = XLSX.utils.aoa_to_sheet(rows)
    worksheet['!cols'] = [{ wch: 16 }, { wch: 26 }, { wch: 22 }, { wch: 18 }, { wch: 18 }]
    const workbook = XLSX.utils.book_new()
    XLSX.utils.book_append_sheet(workbook, worksheet, 'السلف')
    XLSX.writeFile(workbook, 'advances-template.xlsx')
  }

  const importAdvances = async (event: React.ChangeEvent<HTMLInputElement>) => {
    const file = event.target.files?.[0]
    if (!file) return

    setAdvanceImportMessage('')
    setAdvanceImportError(false)
    try {
      const workbook = XLSX.read(await file.arrayBuffer(), { type: 'array' })
      const worksheet = workbook.Sheets[workbook.SheetNames[0]]
      if (!worksheet) {
        setAdvanceImportMessage('الملف لا يحتوي على ورقة بيانات.')
        setAdvanceImportError(true)
        return
      }

      const matrix = XLSX.utils.sheet_to_json<unknown[]>(worksheet, {
        header: 1,
        raw: false,
        defval: '',
      })
      const rows = matrix.map((row) => row.map((value) => String(value ?? '').trim()))
      if (rows.length < 2) {
        setAdvanceImportMessage('لا توجد سجلات سلف في الملف.')
        setAdvanceImportError(true)
        return
      }

      const header = rows[0]
      const codeIndex = header.findIndex((value) => value.includes('كود الموظف'))
      const nameIndex = header.findIndex((value) => value.includes('اسم الموظف'))
      const branchIndex = header.findIndex((value) => value.includes('اسم الفرع'))
      const amountIndex = header.findIndex((value) => value.includes('مبلغ السلفة'))
      const dateIndex = header.findIndex((value) => value.includes('تاريخ السلفة'))
      if ([codeIndex, nameIndex, branchIndex, amountIndex].some((index) => index < 0)) {
        setAdvanceImportMessage('تأكد من وجود الأعمدة: كود الموظف، اسم الموظف، اسم الفرع، ومبلغ السلفة.')
        setAdvanceImportError(true)
        return
      }

      const importedRows: Omit<EmployeeAdvance, 'id'>[] = []
      const errors: string[] = []
      rows.slice(1).forEach((values, index) => {
        if (values.every((value) => !value)) return

        const rowNumber = index + 2
        const rawCode = normalizeNumerals(values[codeIndex]).trim()
        const employee = findEmployeeByCode(employees, rawCode)
        if (!employee) {
          errors.push(`الصف ${rowNumber}: كود الموظف غير موجود.`)
          return
        }

        const normalizeText = (value: string) => value.trim().replace(/\s+/g, ' ')
        if (
          normalizeText(values[nameIndex]) !== normalizeText(employee.name) ||
          normalizeText(values[branchIndex]) !== normalizeText(employee.branch)
        ) {
          errors.push(`الصف ${rowNumber}: اسم الموظف أو الفرع لا يطابق الكود ${rawCode}.`)
          return
        }

        const amountText = normalizeNumerals(values[amountIndex]).replace(/[,\s]/g, '')
        const amount = Number(amountText)
        if (!Number.isFinite(amount) || amount <= 0) {
          errors.push(`الصف ${rowNumber}: مبلغ السلفة يجب أن يكون رقمًا أكبر من صفر.`)
          return
        }

        const date = dateIndex < 0
          ? toLocalDateKey(new Date())
          : parseImportDate(values[dateIndex])
        if (!date) {
          errors.push(`الصف ${rowNumber}: تاريخ السلفة غير صالح. استخدم الصيغة YYYY-MM-DD.`)
          return
        }
        importedRows.push({
          employeeId: employee.id,
          amount,
          date,
          notes: 'مستوردة من ملف Excel',
          deductionType: 'فوري',
          installmentCount: 1,
          installmentAmount: amount,
          startDeductionDate: date,
        })
      })

      if (errors.length > 0) {
        const visibleErrors = errors.slice(0, 5).join(' ')
        const remainingErrors = errors.length > 5 ? ` وهناك ${errors.length - 5} أخطاء أخرى.` : ''
        setAdvanceImportMessage(`لم يتم استيراد أي سلفة. ${visibleErrors}${remainingErrors}`)
        setAdvanceImportError(true)
        return
      }
      if (importedRows.length === 0) {
        setAdvanceImportMessage('لا توجد سجلات سلف صالحة للاستيراد.')
        setAdvanceImportError(true)
        return
      }

      const firstId = Date.now()
      setAdvances((current) => [
        ...current,
        ...importedRows.map((item, index) => ({ ...item, id: firstId + index })),
      ])
      setAdvanceImportMessage(
        dateIndex < 0
          ? `تم استيراد ${importedRows.length} سلفة بتاريخ اليوم وبطريقة خصم فوري.`
          : `تم استيراد ${importedRows.length} سلفة بالتواريخ المحددة في الملف وبطريقة خصم فوري.`,
      )
    } catch {
      setAdvanceImportMessage('تعذر قراءة الملف. تأكد أنه ملف Excel صالح وغير تالف.')
      setAdvanceImportError(true)
    } finally {
      event.target.value = ''
    }
  }

  const importAttendance = async (event: React.ChangeEvent<HTMLInputElement>) => {
    const file = event.target.files?.[0]
    if (!file) return
    let matrix: (string | number)[][] = []
    if (/\.xlsx?$/i.test(file.name)) {
      const workbook = XLSX.read(await file.arrayBuffer(), { type: 'array' })
      const worksheet = workbook.Sheets[workbook.SheetNames[0]]
      matrix = XLSX.utils.sheet_to_json<(string | number)[]>(worksheet, { header: 1, raw: false })
    } else {
      const text = await file.text()
      matrix = text.replace(/^\ufeff/, '').split(/\r?\n/).filter((line) => line.trim()).map(parseCsvLine)
    }
    const lines = matrix.map((row) => row.map((value) => String(value ?? '').trim()))
    if (lines.length < 2) {
      setAttendanceImportMessage('لا توجد بيانات حضور في الملف.')
      event.target.value = ''
      return
    }

    const header = lines[0]
    const codeIndex = header.findIndex((value) => value.includes('كود الموظف'))
    const nameIndex = header.findIndex((value) => value.includes('اسم الموظف'))
    const branchIndex = header.findIndex((value) => value.includes('اسم الفرع'))
    const startIndex = header.findIndex((value) => value.includes('من تاريخ'))
    const endIndex = header.findIndex((value) => value.includes('إلى تاريخ'))
    if ([codeIndex, nameIndex, branchIndex, startIndex, endIndex].some((index) => index < 0)) {
      setAttendanceImportMessage('تأكد أن الملف مطابق لنموذج تصدير الحضور.')
      event.target.value = ''
      return
    }

    const firstValues = lines[1]
    const importedBranch = firstValues[branchIndex]?.trim()
    const importedStart = firstValues[startIndex]?.trim()
    const importedEnd = firstValues[endIndex]?.trim()
    if (importedBranch) setAttendanceBranch(importedBranch)
    if (importedStart) setPayrollStartDate(importedStart)
    if (importedEnd) setPayrollEndDate(importedEnd)

    const dateColumns = header.slice(5)
    const nextRecords: Record<string, boolean> = {}
    lines.slice(1).forEach((values) => {
      const code = values[codeIndex]?.trim()
      if (!code) return
      const employee = findEmployeeByCode(employees, code)
      if (!employee) return
      dateColumns.forEach((date, columnIndex) => {
        if (/^\d{4}-\d{2}-\d{2}$/.test(date)) {
          nextRecords[`${employee.id}-${date}`] = values[5 + columnIndex]?.trim() === 'حضور'
        }
      })
    })
    setAttendanceRecords(nextRecords)
    setAttendanceImportMessage(`تم استيراد بيان الحضور لـ ${lines.length - 1} موظفًا بنجاح.`)
    event.target.value = ''
  }

  const downloadTemplate = () => {
    downloadExcelFile('employees-template.csv', [
      ['اسم الموظف', 'اسم الفرع', 'الراتب'],
    ])
  }

  const parseCsvLine = (line: string) => {
    const values: string[] = []
    let current = ''
    let quoted = false
    for (let index = 0; index < line.length; index += 1) {
      const character = line[index]
      if (character === '"') {
        quoted = !quoted
      } else if (character === ',' && !quoted) {
        values.push(current.trim())
        current = ''
      } else {
        current += character
      }
    }
    values.push(current.trim())
    return values
  }

  const importEmployees = async (event: React.ChangeEvent<HTMLInputElement>) => {
    const file = event.target.files?.[0]
    if (!file) return
    const text = await file.text()
    const lines = text.replace(/^\ufeff/, '').split(/\r?\n/).filter((line) => line.trim())
    if (lines.length < 2) {
      setImportMessage('لا توجد بيانات موظفين في الملف.')
      event.target.value = ''
      return
    }
    const header = parseCsvLine(lines[0])
    const nameIndex = header.findIndex((value) => value.includes('اسم الموظف'))
    const branchIndex = header.findIndex((value) => value.includes('اسم الفرع'))
    const salaryIndex = header.findIndex((value) => value.includes('الراتب'))
    if ([nameIndex, branchIndex, salaryIndex].some((index) => index < 0)) {
      setImportMessage('تأكد أن عنوان الأعمدة يطابق قالب الموظفين.')
      event.target.value = ''
      return
    }
    const imported = lines.slice(1).map((line) => {
      const values = parseCsvLine(line)
      const name = values[nameIndex]?.trim()
      if (!name) return null
      const salary = Number(normalizeNumerals(String(values[salaryIndex] || '0')).replace(/[^\d.-]/g, ''))
      const branch = values[branchIndex]?.trim() || branches[0] || ''
      return {
        name,
        department: 'عام',
        branch,
        salary: Number.isFinite(salary) ? salary : 0,
        workDays: 26,
        extra: 0,
        advances: 0,
        deductions: 0,
        status: 'نشط',
        initials: name.slice(0, 2),
      }
    }).filter((employee): employee is Omit<Employee, 'id' | 'code'> => employee !== null)
    if (imported.length === 0) {
      setImportMessage('لم يتم العثور على موظفين صالحين.')
    } else {
      setEmployees((current) => {
        let nextId = getNextEmployeeId(current)
        const nextEmployees = [...current]
        imported.forEach((employee) => {
          nextEmployees.push({
            ...employee,
            id: nextId,
            code: generateEmployeeCode(nextEmployees),
          })
          nextId += 1
        })
        return nextEmployees
      })
      setImportMessage(`تم استيراد ${imported.length} موظفًا وتوليد أكوادهم تلقائيًا.`)
    }
    event.target.value = ''
  }

  return (
    <div className={`app-shell ${sidebarCollapsed ? 'sidebar-collapsed' : ''}`} dir="rtl">
      <aside className="sidebar">
        <div className="brand">
          <div className="brand-mark">SP</div>
          <div>
            <strong>Smart Payroll</strong>
            <span>نظام المرتبات والموارد البشرية</span>
          </div>
          <button
            type="button"
            className="sidebar-toggle"
            title={sidebarCollapsed ? 'إظهار الشريط الجانبي' : 'إخفاء الشريط الجانبي'}
            onClick={() => setSidebarCollapsed((current) => !current)}
          >
            {sidebarCollapsed ? '‹' : '›'}
          </button>
        </div>

        <nav>
          {navItems.map((item) => (
            <button className={page === item.id ? 'nav-item active' : 'nav-item'} key={item.id} onClick={() => setPage(item.id)}>
              <span className="nav-icon">{item.icon}</span>
              {item.label}
            </button>
          ))}
        </nav>

        <div className="sidebar-footer">
          <div className="avatar small">{displayName.slice(0, 2).toUpperCase()}</div>
          <div>
            <strong>{displayName}</strong>
            <span>مدير النظام · {username}</span>
          </div>
          <button className="icon-button" title="تسجيل الخروج" onClick={onLogout}>↪</button>
        </div>
      </aside>

      <main className="main">
        <header className="topbar">
          <div>
            <p className="eyebrow">{formatPeriodLabel(payrollStartDate, payrollEndDate)}</p>
            <h1>{navItems.find((item) => item.id === page)?.label}</h1>
          </div>
          <div className="topbar-actions">
            <label className="search">
              <span>⌕</span>
              <input value={search} onChange={(event) => setSearch(event.target.value)} placeholder="ابحث..." />
            </label>
            <button className="icon-button notification" title="الإشعارات">♢</button>
          </div>
        </header>
        {storageError && (
          <div className="storage-error-banner" role="alert">
            <span>تعذر حفظ أحدث التغييرات في قاعدة البيانات: {storageError}</span>
            <button type="button" className="secondary-button" onClick={() => setSaveRetry((current) => current + 1)}>
              إعادة المحاولة
            </button>
          </div>
        )}

        {page === 'overview' && (
          <div className="content">
            <section className="card overview-company-card">
              <div className="brand-mark" aria-hidden="true">SP</div>
              <div className="overview-company-details">
                <span>الشركة</span>
                <h2>{hasCompanyName ? companyName : 'لم يتم تحديد اسم الشركة'}</h2>
                <p>{hasCompanyName ? 'لوحة متابعة المرتبات والموارد البشرية' : 'أدخل اسم الشركة من الإعدادات ليظهر هنا وفي نماذج الطباعة.'}</p>
              </div>
              {!hasCompanyName && (
                <button type="button" className="secondary-button" onClick={() => setPage('settings')}>
                  تحديد اسم الشركة
                </button>
              )}
            </section>
            <section className="stats-grid overview-stats-grid">
              <StatCard label="إجمالي الموظفين" value={String(employees.length)} detail="الموظفون المسجلون" icon="♙" tone="violet" />
              <StatCard label="حاضرون اليوم" value={String(presentToday)} detail={`تم تسجيل الحضور لـ ${trackedToday} من ${activeEmployees.length}`} icon="✓" tone="green" />
              <StatCard label="صافي الرواتب" value={`${formatNumber(Math.round(overviewNetPayroll))} ج.م`} detail={formatPeriodLabel(payrollStartDate, payrollEndDate)} icon="₪" tone="blue" />
            </section>

            <section className="dashboard-grid">
              <div className="card payroll-chart">
                <div className="card-header">
                  <div><h2>تطور الرواتب</h2><p>تقدير الفترة المحددة وآخر الفترات المؤرشفة</p></div>
                  <button type="button" className="select-button" onClick={() => setPage('payroll')}>{formatPeriodLabel(payrollStartDate, payrollEndDate)}⌄</button>
                </div>
                <div className="chart">
                  {payrollTrend.map((month) => (
                    <div className="bar-column" key={month.monthKey} title={`${month.label}: ${formatNumber(Math.round(month.total))} ج.م`}>
                      <div className="bar-track">
                        <div
                          className="bar"
                          style={{ height: `${maxPayrollTrend > 0 ? Math.max((month.total / maxPayrollTrend) * 100, month.total > 0 ? 2 : 0) : 0}%` }}
                        />
                      </div>
                      <strong className="chart-value">{month.total > 0 ? formatNumber(Math.round(month.total)) : '—'}</strong>
                      <span>{month.label}</span>
                    </div>
                  ))}
                </div>
              </div>

              <div className="card attendance-card">
                <div className="card-header"><div><h2>حالة الحضور اليوم</h2><p>{todayInfo.label}</p></div></div>
                <div className="donut" style={{ background: attendanceGradient }}>
                  <div className="donut-center"><strong>{attendanceRate}%</strong><span>من الموظفين النشطين</span></div>
                </div>
                <div className="attendance-legend">
                  <span><i className="dot green" />حاضر <strong>{presentToday}</strong></span>
                  <span><i className="dot red" />غائب <strong>{absentToday}</strong></span>
                  <span><i className="dot gray" />غير مسجل <strong>{notTrackedToday}</strong></span>
                </div>
              </div>

              <div className="card recent-card">
                <div className="card-header">
                  <div><h2>أحدث الموظفين</h2><p>المضافون حديثًا</p></div>
                  <button className="link-button" onClick={() => setPage('employees')}>عرض الكل</button>
                </div>
                <div className="employee-table compact">
                  {employees.slice(-4).reverse().map((employee) => (
                    <EmployeeRow employee={employee} key={employee.id} />
                  ))}
                </div>
              </div>

            </section>
          </div>
        )}

        {page === 'employees' && (
          <div className="content">
            <div className="page-actions">
              <div className="employee-actions-right">
                <button className="primary-button" onClick={openAddModal}>+ إضافة موظف</button>
                <button className="secondary-button" onClick={downloadTemplate}>↓ تحميل القالب Excel</button>
                <button
                  type="button"
                  className="secondary-button"
                  onClick={() => setShowArchivedEmployees((current) => !current)}
                >
                  {showArchivedEmployees ? 'إخفاء المؤرشفين' : `المؤرشفون (${archivedEmployees.length})`}
                </button>
              </div>
              <div className="employee-actions-left">
                <label className="secondary-button import-button">
                  ↑ استيراد الموظفين
                  <input type="file" accept=".csv,text/csv" onChange={importEmployees} />
                </label>
                <button className="secondary-button" onClick={exportEmployees}>↓ تصدير الموظفين</button>
                <button type="button" className="secondary-button" onClick={() => setShowPrintPreview(true)}>▣ طباعة البيان</button>
              </div>
            </div>
            {importMessage && <div className="import-message">{importMessage}</div>}
            <div className="employee-code-note">يُنشأ كود الموظف تلقائيًا عند الإضافة أو الاستيراد.</div>
            <div className="employee-search-filters">
              <label>
                <span>اسم الموظف</span>
                <input
                  type="search"
                  value={employeeNameSearch}
                  onChange={(event) => setEmployeeNameSearch(event.target.value)}
                  placeholder="ابحث باسم الموظف"
                />
              </label>
              <label>
                <span>الفرع</span>
                <select
                  value={employeeBranchFilter}
                  onChange={(event) => setEmployeeBranchFilter(event.target.value)}
                >
                  <option>الكل</option>
                  {branches.map((branch) => <option key={branch}>{branch}</option>)}
                </select>
              </label>
              {(employeeNameSearch || employeeBranchFilter !== 'الكل') && (
                <button
                  type="button"
                  className="secondary-button employee-filter-reset"
                  onClick={() => {
                    setEmployeeNameSearch('')
                    setEmployeeBranchFilter('الكل')
                  }}
                >
                  مسح البحث
                </button>
              )}
            </div>
            <div className="card employee-table-card">
              <div className="table-header">
                <span>كود الموظف</span><span>الموظف</span><span>القسم</span><span>الفرع</span><span>الراتب الأساسي</span><span>الحالة</span><span />
              </div>
              {filteredEmployees.map((employee) => (
                <EmployeeRow
                  employee={employee}
                  key={employee.id}
                  full
                  onEdit={openEditModal}
                  onArchive={setEmployeePendingArchive}
                />
              ))}
              {filteredEmployees.length === 0 && <div className="empty-state">لا توجد نتائج مطابقة للبحث</div>}
            </div>
            {showArchivedEmployees && (
              <div className="card employee-table-card archived-employee-table">
                <div className="archived-employee-heading">
                  <h2>الموظفون المؤرشفون</h2>
                  <p>السجلات السابقة محفوظة، ويمكن إعادة تفعيل الموظف.</p>
                </div>
                <div className="table-header">
                  <span>كود الموظف</span><span>الموظف</span><span>القسم</span><span>الفرع</span><span>الراتب الأساسي</span><span>الحالة</span><span />
                </div>
                {archivedEmployees.map((employee) => (
                  <EmployeeRow
                    employee={employee}
                    key={employee.id}
                    full
                    archived
                    onRestore={() => restoreArchivedEmployee(employee.id)}
                  />
                ))}
                {archivedEmployees.length === 0 && <div className="empty-state">لا يوجد موظفون مؤرشفون</div>}
              </div>
            )}
          </div>
        )}

        {page === 'attendance' && (
          <div className="content">
            <div className="attendance-filters">
              <div className="attendance-filter-item">
                <label htmlFor="attendanceBranch">الفرع</label>
                <select id="attendanceBranch" value={attendanceBranch} onChange={(event) => setAttendanceBranch(event.target.value)}>
                  {branches.map((branch) => <option key={branch}>{branch}</option>)}
                </select>
              </div>
              <div className="attendance-filter-item">
                <label htmlFor="attendanceStartDate">من تاريخ الفترة المحددة</label>
                <input
                  id="attendanceStartDate"
                  type="date"
                  value={payrollStartDate}
                  max={payrollEndDate}
                  onChange={(event) => setPayrollStartDate(event.target.value)}
                />
              </div>
              <div className="attendance-filter-item">
                <label htmlFor="attendanceEndDate">إلى تاريخ</label>
                <input
                  id="attendanceEndDate"
                  type="date"
                  value={payrollEndDate}
                  min={payrollStartDate}
                  onChange={(event) => setPayrollEndDate(event.target.value)}
                />
              </div>
              <div className="attendance-actions">
                <button type="button" className="secondary-button" onClick={exportAttendance}>↓ تصدير بيان Excel</button>
                <label className="secondary-button import-button">
                  ↑ إعادة رفع البيان
                  <input type="file" accept=".xlsx,.xls,.csv" onChange={importAttendance} />
                </label>
              </div>
            </div>
            {attendanceImportMessage && <div className="import-message">{attendanceImportMessage}</div>}

            <AttendanceTable
              employees={employees.filter((employee) => employee.branch === attendanceBranch)}
              startDate={payrollStartDate}
              endDate={payrollEndDate}
              records={attendanceRecords}
              onToggle={(key) => setAttendanceRecords((current) => ({ ...current, [key]: !current[key] }))}
            />
            <div className="attendance-save-footer">
              {attendanceSaveMessage && <div className={`${attendanceSaveError ? 'import-message' : 'settings-success'} attendance-save-message`}>{attendanceSaveMessage}</div>}
              <button
                type="button"
                className="primary-button attendance-save-button"
                onClick={async () => {
                  try {
                    await saveAppState(persistedAppState)
                    setAttendanceSaveError(false)
                    setAttendanceSaveMessage('تم حفظ البيانات في قاعدة البيانات.')
                  } catch (error) {
                    setAttendanceSaveError(true)
                    setAttendanceSaveMessage(error instanceof Error ? error.message : 'تعذر حفظ بيانات الحضور.')
                  }
                }}
              >
                حفظ البيانات
              </button>
            </div>
          </div>
        )}

        {page === 'leaves' && (
          <div className="content">
            <form
              className="card adjustment-form-card"
              onSubmit={(event) => {
                event.preventDefault()
                const form = new FormData(event.currentTarget)
                const employeeName = String(form.get('employeeName') || '').trim()
                const employee = employees.find((item) =>
                  `${item.name} - ${item.branch}` === employeeName ||
                  item.name === employeeName,
                )
                if (!employee) return
                const type = String(form.get('type')) as 'إضافي' | 'خصم'
                const date = String(form.get('date'))
                const unit = String(form.get('unit')) as 'يوم' | 'ساعة'
                const quantity = Number(normalizeNumerals(String(form.get('quantity') || '')))
                if (!date || !Number.isFinite(quantity) || quantity <= 0) return
                setAdjustments((current) => [
                  ...current,
                  {
                    id: Date.now(),
                    employeeId: employee.id,
                    type,
                    date,
                    unit,
                    quantity,
                    amount: calculateAdjustmentAmount(employee, unit, quantity, workHoursPerDay, workDaysPerMonth),
                  },
                ])
                event.currentTarget.reset()
                setAdjustmentEmployeeName('')
                setAdjustmentUnit('ساعة')
                setAdjustmentQuantity('')
              }}
            >
              <div className="card-header">
                <div><h2>تسجيل إضافي أو خصم</h2><p>يتم احتساب القيمة آليًا حسب راتب الموظف</p></div>
              </div>
              <div className="adjustment-form-grid">
                <label>الموظف
                  <input
                    name="employeeName"
                    list="employeeNames"
                    required
                    autoComplete="off"
                    placeholder="ابحث باسم الموظف"
                    value={adjustmentEmployeeName}
                    onChange={(event) => setAdjustmentEmployeeName(event.target.value)}
                  />
                  <datalist id="employeeNames">
                    {employees.map((employee) => (
                      <option key={employee.id} value={`${employee.name} - ${employee.branch}`} />
                    ))}
                  </datalist>
                </label>
                <label>النوع
                  <select name="type" required>
                    <option>إضافي</option>
                    <option>خصم</option>
                  </select>
                </label>
                <label>التاريخ<input name="date" type="date" required /></label>
                <label>الوحدة
                  <select name="unit" required value={adjustmentUnit} onChange={(event) => setAdjustmentUnit(event.target.value as 'يوم' | 'ساعة')}>
                    <option>ساعة</option>
                    <option>يوم</option>
                  </select>
                </label>
                <label>العدد<input name="quantity" type="text" inputMode="decimal" pattern="[0-9٠-٩۰-۹]*[.٫]?[0-9٠-٩۰-۹]*" required placeholder="اكتب العدد" value={adjustmentQuantity} onChange={(event) => setAdjustmentQuantity(normalizeNumerals(event.target.value))} /></label>
                <div className="adjustment-calculated-box">
                  <span>المبلغ المحسوب</span>
                  <strong>{formatNumber(previewAdjustmentAmount)} ج.م</strong>
                </div>
                <button type="submit" className="primary-button adjustment-submit">حفظ السجل</button>
              </div>
            </form>

            <div className="card adjustment-table-card">
              <div className="adjustment-table-header">
                <h2>سجل الإضافي والخصومات</h2>
                <p>{adjustments.length} سجل</p>
              </div>
              <div className="adjustment-table-scroll">
                <table className="adjustment-table">
                  <thead>
                    <tr><th>الموظف</th><th>النوع</th><th>التاريخ</th><th>العدد</th><th>القيمة</th><th /></tr>
                  </thead>
                  <tbody>
                    {adjustments.map((item) => {
                      const employee = employees.find((person) => person.id === item.employeeId)
                      return (
                        <tr key={item.id}>
                          <td>{employee?.name || 'موظف محذوف'}</td>
                          <td><span className={`status-badge ${item.type === 'إضافي' ? 'green' : 'red'}`}>{item.type}</span></td>
                          <td>{item.date}</td>
                          <td>{item.quantity} {item.unit}</td>
                          <td><strong>{formatNumber(item.amount)} ج.م</strong></td>
                          <td><button type="button" className="remove-adjustment-button" title="حذف السجل" onClick={() => setAdjustments((current) => current.filter((record) => record.id !== item.id))}>×</button></td>
                        </tr>
                      )
                    })}
                    {adjustments.length === 0 && <tr><td colSpan={6} className="empty-state">لا توجد سجلات إضافي أو خصومات</td></tr>}
                  </tbody>
                </table>
              </div>
            </div>
          </div>
        )}

        {page === 'payroll' && (
          <div className="content">
            <section className="stats-grid">
              <StatCard label="إجمالي الأساسي" value={`${formatNumber(payrollStatsEmployees.reduce((sum, employee) => sum + employee.salary, 0))} ج.م`} detail="الرواتب الأساسية" icon="₪" tone="blue" />
              <StatCard label="المستحقات" value={`${formatNumber(payrollStatsEmployees.reduce((sum, employee) => sum + getPayrollDue(employee), 0))} ج.م`} detail="بعد احتساب الحضور والإضافي" icon="+" tone="green" />
              <StatCard label="السلف والخصومات" value={`${formatNumber(payrollStatsEmployees.reduce((sum, employee) => sum + getAdvanceTotal(employee) + getAdjustmentTotals(employee).deduction, 0))} ج.م`} detail="إجمالي الاستقطاعات" icon="−" tone="orange" />
              <StatCard label="الصافي للدفع" value={`${formatNumber(Math.round(netPayroll))} ج.م`} detail="جاهز للمراجعة" icon="✓" tone="violet" />
            </section>
            <div className="payroll-filter">
              <div className="payroll-filter-item">
                <label htmlFor="payrollBranch">الفرع</label>
                <select
                  id="payrollBranch"
                  value={selectedPayrollBranch}
                  onChange={(event) => setSelectedPayrollBranch(event.target.value)}
                >
                  <option>الكل</option>
                  {branches.map((branch) => <option key={branch}>{branch}</option>)}
                </select>
              </div>
              <div className="payroll-date-range">
                <label htmlFor="payrollStartDate">من تاريخ</label>
                <input
                  id="payrollStartDate"
                  type="date"
                  value={payrollStartDate}
                  max={payrollEndDate}
                  onChange={(event) => setPayrollStartDate(event.target.value)}
                />
                <span>إلى</span>
                <label className="visually-hidden" htmlFor="payrollEndDate">إلى تاريخ</label>
                <input
                  id="payrollEndDate"
                  type="date"
                  value={payrollEndDate}
                  min={payrollStartDate}
                  onChange={(event) => setPayrollEndDate(event.target.value)}
                />
              </div>
              <button type="button" className="secondary-button payroll-print-button" onClick={() => setShowPayrollPrintPreview(true)}>▣ طباعة بيان المرتبات</button>
              <div className="payroll-period-actions">
                <button type="button" className="secondary-button" disabled={isPayrollPeriodClosed} onClick={() => setShowClosePreview(true)}>معاينة وإغلاق الفترة</button>
                <button type="button" className="primary-button" onClick={startNextPayrollPeriod}>بدء فترة جديدة</button>
              </div>
            </div>
            {payrollPeriodStatus && <div className={isPayrollPeriodClosed ? 'settings-success payroll-period-status' : 'import-message payroll-period-status'}>{payrollPeriodStatus}</div>}
            <div className="payroll-by-branch">
              {(selectedPayrollBranch === 'الكل' ? branches : branches.filter((branch) => branch === selectedPayrollBranch)).map((branch) => {
                const branchEmployees = employees.filter((employee) => employee.branch === branch)
                const branchBasic = branchEmployees.reduce((sum, employee) => sum + employee.salary, 0)
                const branchNet = branchEmployees.reduce((sum, employee) => sum + getPayrollNet(employee), 0)
                const paidEmployeeCount = branchEmployees.filter(
                  (employee) => ['مصروف', 'مصروف جزئي'].includes(getPayrollEmployeeStatus(employee.id)?.status || ''),
                ).length
                const allBranchEmployeesPaid = branchEmployees.length > 0 && branchEmployees.every(
                  (employee) => getPayrollEmployeeStatus(employee.id)?.status === 'مصروف',
                )
                return (
                  <div className="card branch-payroll-card" key={branch}>
                    <div className="branch-payroll-header">
                      <div>
                        <h2>{branch}</h2>
                        <p>{branchEmployees.length} موظف</p>
                      </div>
                      <div className="branch-payroll-totals">
                        <span>الأساسي <strong>{formatNumber(branchBasic)} ج.م</strong></span>
                        <span>الصافي <strong>{formatNumber(branchNet)} ج.م</strong></span>
                      </div>
                    </div>
                    <div className="employee-table-card payroll-table">
                      <div className="table-header"><span>الموظف</span><span>الراتب</span><span>أيام العمل</span><span>المستحق</span><span>رصيد مرحل</span><span>الإضافي</span><span>السلف</span><span>الخصومات</span><span>صافي الراتب</span><label className="payroll-select-all-checkbox"><span>صرف كامل</span><input
                        type="checkbox"
                        aria-label={`اختيار صرف جميع رواتب ${branch}`}
                        checked={allBranchEmployeesPaid}
                        ref={(checkbox) => {
                          if (checkbox) checkbox.indeterminate = paidEmployeeCount > 0 && !allBranchEmployeesPaid
                        }}
                        disabled={isPayrollPeriodClosed || branchEmployees.length === 0}
                        onChange={(event) => {
                          const status = event.currentTarget.checked ? 'مصروف' : 'مستحق للصرف'
                          branchEmployees.forEach((employee) => updatePayrollEmployeeStatus(
                            employee.id,
                            status,
                            status === 'مصروف' ? Math.max(getPayrollNet(employee), 0) : 0,
                            status === 'مصروف' ? payrollEndDate : '',
                          ))
                        }}
                      /></label><span>صرف جزئي</span><span>المتبقي</span><span>الملاحظات</span></div>
                      {branchEmployees.map((employee) => {
                        const employeePaymentStatus = getPayrollEmployeeStatus(employee.id)
                        const netAmount = getPayrollNet(employee)
                        return (
                          <div className="table-row full" key={employee.id}>
                            <EmployeeIdentity employee={employee} />
                            <span>{formatNumber(employee.salary)} ج.م</span>
                            <span>{getPayrollWorkDays(employee)} يومًا</span>
                            <span>{formatNumber(getPayrollDue(employee))} ج.م</span>
                            <span className="carried-balance">{formatNumber(getPayrollEmployeeCarriedBalance(employee))} ج.م</span>
                            <span>{formatNumber(getAdjustmentTotals(employee).extra)} ج.م</span>
                            <span>{formatNumber(getAdvanceTotal(employee))} ج.م</span>
                            <span>{formatNumber(getAdjustmentTotals(employee).deduction)} ج.م</span>
                            <strong>{formatNumber(netAmount)} ج.م</strong>
                            <label className="payroll-payment-checkbox">
                              <input
                                type="checkbox"
                                aria-label={`تم صرف راتب ${employee.name}`}
                                checked={employeePaymentStatus?.status === 'مصروف'}
                                disabled={isPayrollPeriodClosed}
                                onChange={(event) => updatePayrollEmployeeStatus(
                                  employee.id,
                                  event.target.checked ? 'مصروف' : 'مستحق للصرف',
                                  event.target.checked ? Math.max(netAmount, 0) : 0,
                                  event.target.checked ? payrollEndDate : '',
                                )}
                              />
                            </label>
                            <label className="payroll-partial-payment">
                              <span className="visually-hidden">مبلغ الصرف الجزئي لـ {employee.name}</span>
                              <input
                                type="text"
                                inputMode="numeric"
                                pattern="[0-9٠-٩۰-۹]*"
                                aria-label={`مبلغ الصرف الجزئي لـ ${employee.name}`}
                                aria-invalid={employeePaymentStatus?.status === 'مصروف جزئي' && (
                                  employeePaymentStatus.paidAmount <= 0 ||
                                  employeePaymentStatus.paidAmount > Math.max(netAmount, 0)
                                )}
                                value={employeePaymentStatus?.status === 'مصروف جزئي' ? employeePaymentStatus.paidAmount : ''}
                                disabled={isPayrollPeriodClosed}
                                onChange={(event) => {
                                  const enteredAmount = normalizeNumerals(event.currentTarget.value)
                                  if (!/^\d*$/.test(enteredAmount)) return
                                  const amount = enteredAmount === '' ? 0 : Number(enteredAmount)
                                  const isValidAmount = amount <= Math.max(netAmount, 0)
                                  setPayrollPeriodStatus(
                                    isValidAmount ? '' : `مبلغ الصرف الجزئي للموظف ${employee.name} يجب ألا يتجاوز صافي الراتب.`,
                                  )
                                  updatePayrollEmployeeStatus(
                                    employee.id,
                                    amount > 0 ? 'مصروف جزئي' : 'مستحق للصرف',
                                    amount,
                                    amount > 0 ? payrollEndDate : '',
                                  )
                                }}
                              />
                            </label>
                            <strong className="payroll-remaining-balance">
                              {formatNumber(getPayrollEmployeeRemaining(employee))} ج.م
                            </strong>
                            <span>{employee.notes || '—'}</span>
                          </div>
                        )
                      })}
                      {branchEmployees.length === 0 && <div className="empty-state">لا يوجد موظفون مرتبطون بهذا الفرع</div>}
                    </div>
                  </div>
                )
              })}
            </div>
          </div>
        )}

        {page === 'archives' && (
          <div className="content">
            <div className="card archive-filters-card">
              <div className="card-header">
                <div><h2>الفترات المغلقة والمؤرشفة</h2><p>{archivedPeriods.length} فترة محفوظة</p></div>
              </div>
              <div className="archive-filters">
                <label>
                  البحث بالتاريخ أو الفرع
                  <input
                    type="search"
                    value={archiveSearch}
                    onChange={(event) => setArchiveSearch(event.target.value)}
                    placeholder="مثال: سنة-شهر أو اسم الفرع"
                  />
                </label>
                <label>
                  الفرع
                  <select value={archiveBranchFilter} onChange={(event) => setArchiveBranchFilter(event.target.value)}>
                    <option>الكل</option>
                    {archiveBranches.map((branch) => <option key={branch}>{branch}</option>)}
                  </select>
                </label>
              </div>
            </div>

            <div className="card archive-list-card">
              <div className="archive-table-scroll">
                <table className="archive-table">
                  <thead>
                    <tr>
                      <th>الفترة</th>
                      <th>الفرع</th>
                      <th>تاريخ الإغلاق</th>
                      <th>عدد الموظفين</th>
                      <th>صرف كامل</th>
                      <th>صرف جزئي</th>
                      <th>غير مصروف</th>
                      <th>إجمالي الصافي</th>
                      <th>المُرحّل</th>
                      <th>التفاصيل</th>
                    </tr>
                  </thead>
                  <tbody>
                    {filteredArchivedPeriods.map(({ periodKey, archive, fullyPaidCount, partiallyPaidCount, unpaidCount, carriedForward }) => (
                      <tr key={periodKey}>
                        <td>{archive.startDate} — {archive.endDate}</td>
                        <td>{archive.branch}</td>
                        <td>{new Date(archive.closedAt).toLocaleString('ar-EG')}</td>
                        <td>{archive.rows.length}</td>
                        <td>{fullyPaidCount}</td>
                        <td>{partiallyPaidCount}</td>
                        <td>{unpaidCount}</td>
                        <td><strong>{formatNumber(archive.totalNet)} ج.م</strong></td>
                        <td>{formatNumber(carriedForward)} ج.م</td>
                        <td>
                          <button type="button" className="secondary-button archive-details-button" onClick={() => setSelectedArchiveKey(periodKey)}>
                            عرض التفاصيل
                          </button>
                        </td>
                      </tr>
                    ))}
                    {filteredArchivedPeriods.length === 0 && (
                      <tr><td colSpan={10} className="empty-state">
                        {archivedPeriods.length === 0 ? 'لا توجد فترات مؤرشفة بعد.' : 'لا توجد فترات مطابقة للبحث.'}
                      </td></tr>
                    )}
                  </tbody>
                </table>
              </div>
            </div>
          </div>
        )}

        {page === 'audit' && (
          <div className="content">
            <div className="card audit-card">
              <div className="card-header">
                <div><h2>سجل عمليات النظام</h2><p>يعرض التغييرات وتسجيل الدخول والنسخ الاحتياطية</p></div>
                <button type="button" className="secondary-button" onClick={() => setAuditRefresh((current) => current + 1)}>
                  تحديث السجل
                </button>
              </div>
              {auditError && <div className="audit-error">{auditError}</div>}
              <div className="audit-list">
                {auditEntries.map((entry) => (
                  <details className="audit-entry" key={entry.id}>
                    <summary>
                      <span className="audit-category">{auditCategoryLabels[entry.category] || entry.category}</span>
                      <span>{entry.summary}</span>
                      <span>{entry.actor}</span>
                      <time dateTime={entry.occurredAt}>{new Date(entry.occurredAt).toLocaleString('ar-EG')}</time>
                    </summary>
                    <div className="audit-entry-details">
                      <strong>{entry.actionLabel}</strong>
                      {(entry.beforeValue !== null || entry.afterValue !== null) && (
                        <div className="audit-values">
                          <div><h3>قبل التغيير</h3><pre>{JSON.stringify(entry.beforeValue, null, 2) || '—'}</pre></div>
                          <div><h3>بعد التغيير</h3><pre>{JSON.stringify(entry.afterValue, null, 2) || '—'}</pre></div>
                        </div>
                      )}
                    </div>
                  </details>
                ))}
                {auditEntries.length === 0 && !auditError && (
                  <div className="empty-state">لا توجد عمليات مسجلة حتى الآن.</div>
                )}
              </div>
            </div>
          </div>
        )}

        {page === 'advances' && (
          <div className="content">
            <section className="card advances-import-card">
              <div>
                <h2>استيراد السلف من ملف Excel</h2>
                <p>يتطلب الملف كود الموظف واسمه وفرعه ومبلغ السلفة. كل صف يضيف سلفة جديدة.</p>
                <p>أدخل تاريخ السلفة بصيغة YYYY-MM-DD. تُخصم السلف المستوردة فورًا.</p>
              </div>
              <div className="advances-import-actions">
                <button type="button" className="secondary-button" onClick={downloadAdvancesTemplate}>↓ تحميل قالب السلف</button>
                <label className="secondary-button import-button">
                  ↑ استيراد ملف Excel
                  <input type="file" accept=".xlsx,.xls" onChange={importAdvances} />
                </label>
              </div>
            </section>
            {advanceImportMessage && (
              <div className={`import-message${advanceImportError ? ' error' : ''}`} role="status">
                {advanceImportMessage}
              </div>
            )}
            <form
              className="card adjustment-form-card"
              onSubmit={(event) => {
                event.preventDefault()
                const form = new FormData(event.currentTarget)
                const employeeName = String(form.get('employeeName') || '').trim()
                const employee = employees.find((item) =>
                  `${item.name} - ${item.branch}` === employeeName || item.name === employeeName,
                )
                const amount = Number(normalizeNumerals(String(form.get('amount') || '')))
                const date = String(form.get('date'))
                const notes = String(form.get('notes') || '').trim()
                const deductionType = String(form.get('deductionType')) as 'فوري' | 'دفعات'
                const installmentCount = Number(normalizeNumerals(String(form.get('installmentCount') || '1')))
                const startDeductionDate = String(form.get('startDeductionDate') || date)
                if (!employee || !Number.isFinite(amount) || amount <= 0 || !date) return
                if (deductionType === 'دفعات' && (!Number.isFinite(installmentCount) || installmentCount < 2)) return
                const safeInstallmentCount = deductionType === 'دفعات' ? Math.floor(installmentCount) : 1
                const installmentAmount = deductionType === 'دفعات'
                  ? Math.floor((amount / safeInstallmentCount) * 100) / 100
                  : amount
                setAdvances((current) => [
                  ...current,
                  {
                    id: Date.now(),
                    employeeId: employee.id,
                    amount,
                    date,
                    notes,
                    deductionType,
                    installmentCount: safeInstallmentCount,
                    installmentAmount,
                    startDeductionDate: deductionType === 'فوري' ? date : startDeductionDate,
                  },
                ])
                event.currentTarget.reset()
              }}
            >
              <div className="card-header">
                <div><h2>تسجيل سلفة موظف</h2><p>تسجل السلفة وتظهر آليًا في خانة السلف بالمرتبات</p></div>
              </div>
              <div className="adjustment-form-grid advances-form-grid">
                <label>الموظف
                  <input name="employeeName" list="advanceEmployeeNames" required autoComplete="off" placeholder="ابحث باسم الموظف" />
                  <datalist id="advanceEmployeeNames">
                    {employees.map((employee) => (
                      <option key={employee.id} value={`${employee.name} - ${employee.branch}`} />
                    ))}
                  </datalist>
                </label>
                <label>مبلغ السلفة<input name="amount" type="text" inputMode="decimal" pattern="[0-9٠-٩۰-۹]*[.٫]?[0-9٠-٩۰-۹]*" required placeholder="اكتب مبلغ السلفة" /></label>
                <label>تاريخ السلفة<input name="date" type="date" required /></label>
                <label>طريقة الخصم
                  <select name="deductionType" required defaultValue="فوري">
                    <option>فوري</option>
                    <option>دفعات</option>
                  </select>
                </label>
                <label>عدد الدفعات<input name="installmentCount" type="text" inputMode="numeric" pattern="[0-9٠-٩۰-۹]*" defaultValue="2" placeholder="اكتب عدد الدفعات" /></label>
                <label>تاريخ بدء الخصم<input name="startDeductionDate" type="date" /></label>
                <label>ملاحظات<input name="notes" placeholder="اختياري" /></label>
                <button type="submit" className="primary-button adjustment-submit">حفظ السلفة</button>
              </div>
            </form>

            <div className="card adjustment-table-card">
              <div className="adjustment-table-header">
                <h2>سجل السلف</h2>
                <p>{advances.length} سلفة</p>
              </div>
              <div className="adjustment-table-scroll">
                <table className="adjustment-table">
                  <thead><tr><th>الموظف</th><th>التاريخ</th><th>المبلغ</th><th>طريقة الخصم</th><th>المتبقي</th><th>الملاحظات</th><th /></tr></thead>
                  <tbody>
                    {advances.map((item) => {
                      const employee = employees.find((person) => person.id === item.employeeId)
                      return (
                        <tr key={item.id}>
                          <td>{employee?.name || 'موظف محذوف'}</td>
                          <td>{item.date}</td>
                          <td><strong>{formatNumber(item.amount)} ج.م</strong></td>
                          <td>{item.deductionType === 'دفعات' ? `${item.installmentCount} دفعات × ${formatNumber(item.installmentAmount)} ج.م` : 'خصم فوري'}</td>
                          <td>{formatNumber(item.deductionType === 'دفعات' ? item.amount - (item.installmentCount || 0) * (item.installmentAmount || 0) : 0)} ج.م</td>
                          <td>{item.notes || '—'}</td>
                          <td><button type="button" className="remove-adjustment-button" title="حذف السلفة" onClick={() => setAdvances((current) => current.filter((record) => record.id !== item.id))}>×</button></td>
                        </tr>
                      )
                    })}
                    {advances.length === 0 && <tr><td colSpan={7} className="empty-state">لا توجد سلف مسجلة</td></tr>}
                  </tbody>
                </table>
              </div>
            </div>
          </div>
        )}

        {page === 'settings' && (
          <div className="content">
            <section className="card manager-account-card">
              <div className="card-header">
                <div><h2>حساب مدير النظام</h2><p>عدّل الاسم الظاهر وكلمة مرور تسجيل الدخول</p></div>
              </div>
              <form className="settings-form manager-name-form" onSubmit={(event) => void saveManagerName(event)}>
                <label>
                  اسم مدير النظام
                  <input
                    autoComplete="name"
                    maxLength={60}
                    minLength={2}
                    required
                    value={managerName}
                    onChange={(event) => {
                      setManagerName(event.target.value)
                      setManagerNameSaved(false)
                    }}
                  />
                </label>
                {managerNameError && <div className="settings-error" role="alert">{managerNameError}</div>}
                {managerNameSaved && <div className="settings-success">تم حفظ اسم مدير النظام.</div>}
                <button type="submit" className="primary-button" disabled={managerNameBusy}>
                  {managerNameBusy ? 'جارٍ الحفظ...' : 'حفظ الاسم'}
                </button>
              </form>
              <form className="settings-form password-change-form" onSubmit={(event) => void changePassword(event)}>
                <div className="password-form-heading">
                  <h3>تغيير كلمة المرور</h3>
                  <p>سيُطلب تسجيل الدخول مجددًا على الأجهزة الأخرى بعد التغيير.</p>
                </div>
                <label>
                  كلمة المرور الحالية
                  <input
                    autoComplete="current-password"
                    maxLength={128}
                    required
                    type="password"
                    value={currentPassword}
                    onChange={(event) => {
                      setCurrentPassword(event.target.value)
                      setPasswordSaved(false)
                    }}
                  />
                </label>
                <label>
                  كلمة المرور الجديدة
                  <input
                    autoComplete="new-password"
                    maxLength={128}
                    minLength={10}
                    required
                    type="password"
                    value={newPassword}
                    onChange={(event) => {
                      setNewPassword(event.target.value)
                      setPasswordSaved(false)
                    }}
                  />
                  <small>استخدم من 10 إلى 128 حرفًا.</small>
                </label>
                <label>
                  تأكيد كلمة المرور الجديدة
                  <input
                    autoComplete="new-password"
                    maxLength={128}
                    minLength={10}
                    required
                    type="password"
                    value={confirmPassword}
                    onChange={(event) => {
                      setConfirmPassword(event.target.value)
                      setPasswordSaved(false)
                    }}
                  />
                </label>
                {passwordError && <div className="settings-error" role="alert">{passwordError}</div>}
                {passwordSaved && <div className="settings-success">تم تغيير كلمة المرور بنجاح.</div>}
                <button type="submit" className="primary-button" disabled={passwordBusy}>
                  {passwordBusy ? 'جارٍ التغيير...' : 'تغيير كلمة المرور'}
                </button>
              </form>
            </section>
            <section className="card backup-settings-card">
              <div className="card-header">
                <div>
                  <h2>النسخ الاحتياطية</h2>
                  <p>نسخ محلية تلقائية يوميًا والاحتفاظ بآخر 7 أيام</p>
                </div>
                <button type="button" className="secondary-button" disabled={backupBusy} onClick={() => void createBackup()}>
                  {backupBusy ? 'جارٍ إنشاء النسخة...' : 'إنشاء نسخة الآن'}
                </button>
              </div>
              {backupMessage && <div className="settings-success backup-message">{backupMessage}</div>}
              {backupError && <div className="import-message backup-message">{backupError}</div>}
              {backupRestoreError && !backupPreview && <div className="settings-error backup-message" role="alert">{backupRestoreError}</div>}
              <div className="backup-list">
                {backupFiles.map((backup) => (
                  <div className="backup-row" key={backup.name}>
                    <div className="backup-row-details">
                      <strong>{new Date(backup.createdAt).toLocaleString('ar-EG')}</strong>
                      <span>{(backup.size / (1024 * 1024)).toFixed(2)} ميجابايت</span>
                    </div>
                    <button
                      type="button"
                      className="secondary-button"
                      disabled={backupBusy || Boolean(backupPreviewBusy)}
                      onClick={() => void previewBackup(backup.name)}
                    >
                      {backupPreviewBusy === backup.name ? 'جارٍ المعاينة...' : 'معاينة الاستعادة'}
                    </button>
                  </div>
                ))}
                {backupFiles.length === 0 && !backupError && <p className="empty-state">سيتم إنشاء النسخة الاحتياطية الأولى تلقائيًا.</p>}
              </div>
              <p className="backup-local-note">قاعدة البيانات والنسخ محفوظة داخل مجلد data على هذا الجهاز، ولا ترفع إلى خدمة سحابية.</p>
            </section>
            {backupPreview && (
              <div className="modal-backdrop" onMouseDown={() => setBackupPreview(null)}>
                <section
                  className="modal backup-restore-modal"
                  role="dialog"
                  aria-modal="true"
                  aria-labelledby="backup-restore-title"
                  onMouseDown={(event) => event.stopPropagation()}
                >
                  <div className="modal-header">
                    <div>
                      <h2 id="backup-restore-title">معاينة استعادة النسخة</h2>
                      <p>{backupPreview.name}</p>
                      <p>{new Date(backupPreview.createdAt).toLocaleString('ar-EG')}</p>
                    </div>
                    <button type="button" aria-label="إغلاق" onClick={() => setBackupPreview(null)}>×</button>
                  </div>
                  <div className="backup-restore-summary">
                    <div><span>الموظفون</span><strong>{backupPreview.employeeCount}</strong></div>
                    <div><span>الفروع</span><strong>{backupPreview.branchCount}</strong></div>
                    <div><span>الفترات المؤرشفة</span><strong>{backupPreview.archiveCount}</strong></div>
                    <div><span>آخر حفظ للبيانات</span><strong>{new Date(backupPreview.updatedAt).toLocaleString('ar-EG')}</strong></div>
                  </div>
                  <p className="backup-restore-warning">ستُستبدل بيانات الرواتب والإعدادات الحالية ببيانات هذه النسخة. سيُنشئ النظام نسخة أمان من البيانات الحالية قبل الاستعادة، ولن يتغير حساب المدير أو سجل التدقيق.</p>
                  {backupRestoreError && <div className="settings-error" role="alert">{backupRestoreError}</div>}
                  <div className="modal-actions">
                    <button type="button" className="secondary-button" disabled={backupRestoreBusy} onClick={() => setBackupPreview(null)}>إلغاء</button>
                    <button type="button" className="primary-button" disabled={backupRestoreBusy} onClick={() => void restoreBackup()}>
                      {backupRestoreBusy ? 'جارٍ الاستعادة...' : 'تأكيد الاستعادة'}
                    </button>
                  </div>
                </section>
              </div>
            )}
            <form
              className="card settings-card"
              onSubmit={(event) => {
                event.preventDefault()
                const form = new FormData(event.currentTarget)
                const nextCompanyName = String(form.get('companyName') || '').trim()
                const nextBranches = branches.map((branch) => branch.trim()).filter(Boolean)
                const nextWorkHoursPerDay = Number(normalizeNumerals(String(form.get('workHoursPerDay') || '')))
                const nextWorkDaysPerMonth = Number(normalizeNumerals(String(form.get('workDaysPerMonth') || '')))
                if (!nextCompanyName || nextBranches.length === 0) return
                if (!Number.isFinite(nextWorkHoursPerDay) || nextWorkHoursPerDay < 1 || nextWorkHoursPerDay > 24 ||
                  !Number.isInteger(nextWorkHoursPerDay * 4)) {
                  setSettingsError('ساعات العمل يجب أن تكون من 1 إلى 24 وبزيادة ربع ساعة.')
                  setSettingsSaved(false)
                  return
                }
                if (!Number.isFinite(nextWorkDaysPerMonth) || nextWorkDaysPerMonth < 1 || nextWorkDaysPerMonth > 31) {
                  setSettingsError('أيام العمل شهريًا يجب أن تكون من 1 إلى 31.')
                  setSettingsSaved(false)
                  return
                }
                setCompanyName(nextCompanyName)
                setBranches(nextBranches)
                setWorkHoursPerDay(nextWorkHoursPerDay)
                setWorkDaysPerMonth(nextWorkDaysPerMonth)
                setSettingsError('')
                setSettingsSaved(true)
              }}
            >
              <div className="card-header">
                <div><h2>بيانات الشركة والفروع</h2><p>اسم الشركة يظهر في النظرة العامة ونماذج الطباعة؛ اسم البرنامج ثابت Smart Payroll</p></div>
              </div>
              <div className="settings-form">
                <label>اسم الشركة<input name="companyName" required defaultValue={companyName} /></label>
                <div className="work-time-settings">
                  <label>ساعات العمل يوميًا
                  <input name="workHoursPerDay" type="text" inputMode="decimal" pattern="[0-9٠-٩۰-۹]*[.٫]?[0-9٠-٩۰-۹]*" required defaultValue={workHoursPerDay} />
                  </label>
                  <label>أيام العمل شهريًا
                  <input name="workDaysPerMonth" type="text" inputMode="numeric" pattern="[0-9٠-٩۰-۹]*" required defaultValue={workDaysPerMonth} />
                  </label>
                </div>
                <div className="branches-section">
                  <div className="branches-header">
                    <span>الفروع</span>
                    <button
                      type="button"
                      className="secondary-button add-branch-button"
                      onClick={() => {
                        const newBranchIndex = branches.length
                        branchInputToFocus.current = newBranchIndex
                        setBranches((current) => [...current, ''])
                      }}
                    >
                      + إضافة فرع
                    </button>
                  </div>
                  <div className="branches-grid">
                    {branches.map((branch, index) => (
                      <div className="branch-card" key={index}>
                        <label>
                          <span>اسم الفرع</span>
                          <input
                            value={branch}
                            id={`branch-name-${index}`}
                            placeholder="اكتب اسم الفرع"
                            onChange={(event) => {
                              const value = event.target.value
                              setBranches((current) => current.map((item, itemIndex) => itemIndex === index ? value : item))
                            }}
                          />
                        </label>
                        <button
                          type="button"
                          className="edit-branch-button"
                          title="تعديل الفرع"
                          onClick={() => {
                            const input = document.getElementById(`branch-name-${index}`) as HTMLInputElement | null
                            input?.focus()
                            input?.select()
                          }}
                        >
                          ✎
                        </button>
                      </div>
                    ))}
                  </div>
                  {branches.length === 1 && <small>يجب الاحتفاظ بفرع واحد على الأقل.</small>}
                </div>
                {settingsSaved && <div className="settings-success">تم حفظ بيانات الشركة والفروع.</div>}
                {settingsError && <div className="import-message">{settingsError}</div>}
                <div className="modal-actions"><button className="primary-button" type="submit">حفظ الإعدادات</button></div>
              </div>
            </form>
          </div>
        )}
      </main>

      {showClosePreview && (
        <div className="modal-backdrop" onMouseDown={() => setShowClosePreview(false)}>
          <section className="modal close-preview-modal" role="dialog" aria-modal="true" aria-labelledby="close-preview-title" onMouseDown={(event) => event.stopPropagation()}>
            <div className="modal-header">
              <div>
                <h2 id="close-preview-title">معاينة إغلاق فترة المرتبات</h2>
                <p>{payrollStartDate} — {payrollEndDate} · {selectedPayrollBranch}</p>
              </div>
              <button type="button" aria-label="إغلاق" onClick={() => setShowClosePreview(false)}>×</button>
            </div>
            <div className="close-preview-summary">
              <div><span>عدد الموظفين</span><strong>{payrollStatsEmployees.length}</strong></div>
              <div><span>إجمالي صافي المرتبات</span><strong>{formatNumber(Math.round(netPayroll))} ج.م</strong></div>
              <div><span>تم صرفه</span><strong>{formatNumber(Math.round(closePreviewStats.totalPaid))} ج.م</strong></div>
              <div><span>المتبقي المتوقع ترحيله</span><strong>{formatNumber(Math.round(closePreviewStats.totalRemaining))} ج.م</strong></div>
              <div><span>صرف كامل</span><strong>{closePreviewStats.fullyPaidCount}</strong></div>
              <div><span>صرف جزئي</span><strong>{closePreviewStats.partiallyPaidCount}</strong></div>
              <div><span>غير مصروف</span><strong>{closePreviewStats.unpaidCount}</strong></div>
              <div><span>دون حالة صرف مسجلة</span><strong>{employeesWithoutPaymentStatusCount}</strong></div>
            </div>
            {closePeriodErrors.length > 0 && (
              <div className="close-preview-messages error" role="alert">
                <strong>تعذر الإغلاق قبل معالجة التالي:</strong>
                {closePeriodErrors.map((message) => <p key={message}>{message}</p>)}
              </div>
            )}
            {closePeriodWarnings.length > 0 && (
              <div className="close-preview-messages warning">
                <strong>مراجعة قبل التأكيد:</strong>
                {closePeriodWarnings.map((message) => <p key={message}>{message}</p>)}
              </div>
            )}
            <p className="close-preview-warning">سيتم إغلاق الفترة وحفظ لقطة الأرشيف وترحيل المبالغ المتبقية للفترة التالية.</p>
            <div className="modal-actions">
              <button type="button" className="secondary-button" onClick={() => setShowClosePreview(false)}>مراجعة البيانات</button>
              <button
                type="button"
                className="primary-button"
                disabled={closePeriodErrors.length > 0}
                onClick={() => {
                  if (closePayrollPeriod()) setShowClosePreview(false)
                }}
              >
                تأكيد الإغلاق والأرشفة
              </button>
            </div>
          </section>
        </div>
      )}

      {showEmployeeModal && (
        <div className="modal-backdrop" onMouseDown={() => { setShowEmployeeModal(false); setEditingEmployee(null) }}>
          <div className="modal" onMouseDown={(event) => event.stopPropagation()}>
            <div className="modal-header"><div><h2>{editingEmployee ? 'تعديل بيانات الموظف' : 'إضافة موظف جديد'}</h2><p>{editingEmployee ? 'حدّث بيانات الموظف وربطه بالفرع' : 'أدخل بيانات الموظف الأساسية'}</p></div><button onClick={() => { setShowEmployeeModal(false); setEditingEmployee(null) }}>×</button></div>
            <form onSubmit={addEmployee}>
              <label>اسم الموظف<input name="name" required defaultValue={editingEmployee?.name || ''} placeholder="اكتب اسم الموظف" /></label>
              <label>القسم<select name="department" defaultValue={editingEmployee?.department || 'عام'}><option>التكنولوجيا</option><option>المالية</option><option>المبيعات</option><option>الموارد البشرية</option><option>عام</option></select></label>
              <label>الفرع
                <select name="branch" required defaultValue={editingEmployee?.branch || branches[0] || ''}>
                  {branches.length === 0 && <option value="" disabled>أضف فرعًا من الإعدادات أولًا</option>}
                  {branches.map((branch) => <option key={branch}>{branch}</option>)}
                </select>
              </label>
              <label>الراتب<input name="salary" required type="text" inputMode="numeric" pattern="[0-9٠-٩۰-۹]*" defaultValue={editingEmployee?.salary || ''} placeholder="اكتب الراتب الأساسي" /></label>
              <label>عدد أيام العمل<input name="workDays" required type="text" inputMode="numeric" pattern="[0-9٠-٩۰-۹]*" defaultValue={editingEmployee?.workDays ?? 26} /></label>
              <label>الملاحظات<textarea name="notes" rows={3} defaultValue={editingEmployee?.notes || ''} placeholder="ملاحظات إضافية للموظف" /></label>
              {employeeFormError && <div className="import-message">{employeeFormError}</div>}
              <div className="modal-actions"><button type="button" className="secondary-button" onClick={() => { setShowEmployeeModal(false); setEditingEmployee(null) }}>إلغاء</button><button className="primary-button" type="submit">{editingEmployee ? 'حفظ التعديلات' : 'إضافة الموظف'}</button></div>
            </form>
          </div>
        </div>
      )}

      {employeePendingArchive && (
        <div className="modal-backdrop" onMouseDown={() => setEmployeePendingArchive(null)}>
          <section
            className="modal employee-archive-modal"
            role="alertdialog"
            aria-modal="true"
            aria-labelledby="archiveEmployeeTitle"
            onMouseDown={(event) => event.stopPropagation()}
          >
            <div className="modal-header">
              <div>
                <h2 id="archiveEmployeeTitle">تأكيد حذف الموظف</h2>
                <p>{employeePendingArchive.name}</p>
              </div>
              <button type="button" aria-label="إغلاق" onClick={() => setEmployeePendingArchive(null)}>×</button>
            </div>
            <p className="employee-archive-warning">
              سيُخفى الموظف من القائمة والعمليات الجديدة، مع الاحتفاظ بسجلاته السابقة وأرشيف الرواتب. يمكنك إعادته من قائمة الموظفين المؤرشفين.
            </p>
            <div className="modal-actions">
              <button type="button" className="secondary-button" onClick={() => setEmployeePendingArchive(null)}>إلغاء</button>
              <button type="button" className="danger-button" onClick={confirmArchiveEmployee}>تأكيد الحذف</button>
            </div>
          </section>
        </div>
      )}

      {showPrintPreview && (
        <div className="print-preview-backdrop">
          <div className="print-preview">
            <div className="print-preview-toolbar">
              <h2>معاينة بيان الموظفين</h2>
              <div>
                <button type="button" className="secondary-button" onClick={() => setShowPrintPreview(false)}>إغلاق</button>
                <button type="button" className="primary-button" onClick={() => window.print()}>طباعة</button>
              </div>
            </div>
            <div className="print-preview-report">
              <h1>{companyPrintName}</h1>
              <h2>بيان الموظفين</h2>
              <p>الفرع: {employeeBranchFilter}</p>
              <p>تاريخ الطباعة: {todayInfo.label}</p>
              {employeeNameSearch && <p>البحث: {employeeNameSearch}</p>}
              <table>
                <thead>
                  <tr><th>الموظف</th><th>القسم</th><th>الفرع</th><th>الراتب الأساسي</th><th>الحالة</th></tr>
                </thead>
                <tbody>
                  {filteredEmployees.map((employee) => (
                    <tr key={employee.id}>
                      <td>{employee.name}</td>
                      <td>{employee.department}</td>
                      <td>{employee.branch}</td>
                      <td>{formatNumber(employee.salary)} ج.م</td>
                      <td>{employee.status}</td>
                    </tr>
                  ))}
                  {filteredEmployees.length === 0 && <tr><td colSpan={5}>لا توجد نتائج مطابقة</td></tr>}
                </tbody>
              </table>
              <PrintSignatures managerName={displayName} />
            </div>
          </div>
        </div>
      )}

      {showPayrollPrintPreview && (
        <div className="print-preview-backdrop payroll-print-preview">
          <div className="print-preview">
            <div className="print-preview-toolbar">
              <h2>معاينة بيان المرتبات</h2>
              <div>
                <button type="button" className="secondary-button" onClick={() => setShowPayrollPrintPreview(false)}>إغلاق</button>
                <button type="button" className="primary-button" onClick={() => window.print()}>طباعة</button>
              </div>
            </div>
            <div className="print-preview-report payroll-print-report">
              <h1>{companyPrintName}</h1>
              <h2>بيان المرتبات</h2>
              <p>الفترة من {payrollStartDate} إلى {payrollEndDate} · الفرع: {selectedPayrollBranch}</p>
              {(selectedPayrollBranch === 'الكل' ? branches : branches.filter((branch) => branch === selectedPayrollBranch)).map((branch) => {
                const branchEmployees = employees.filter((employee) => employee.branch === branch)
                if (branchEmployees.length === 0) return null
                return (
                  <section key={branch}>
                    <h3>{branch}</h3>
                    <table>
                      <thead>
                        <tr>
                          <th>الموظف</th><th>الراتب</th><th>أيام العمل</th><th>المستحق</th><th>رصيد مرحل</th><th>الإضافي</th><th>السلف</th><th>الخصومات</th><th>صافي الراتب</th><th>الملاحظات</th>
                        </tr>
                      </thead>
                      <tbody>
                        {branchEmployees.map((employee) => (
                          <tr key={employee.id}>
                            <td>{employee.name}</td>
                            <td>{formatNumber(employee.salary)} ج.م</td>
                            <td>{getPayrollWorkDays(employee)}</td>
                            <td>{formatNumber(getPayrollDue(employee))} ج.م</td>
                            <td>{formatNumber(getCarriedBalance(employee.id))} ج.م</td>
                            <td>{formatNumber(getAdjustmentTotals(employee).extra)} ج.م</td>
                            <td>{formatNumber(getAdvanceTotal(employee))} ج.م</td>
                            <td>{formatNumber(getAdjustmentTotals(employee).deduction)} ج.م</td>
                            <td><strong>{formatNumber(getPayrollNet(employee))} ج.م</strong></td>
                            <td>{employee.notes || '—'}</td>
                          </tr>
                        ))}
                      </tbody>
                      <tfoot>
                        <tr>
                          <th>إجمالي الفرع</th>
                          <td>{formatNumber(branchEmployees.reduce((sum, employee) => sum + employee.salary, 0))} ج.م</td>
                          <td>{branchEmployees.reduce((sum, employee) => sum + getPayrollWorkDays(employee), 0)} يومًا</td>
                          <td>{formatNumber(branchEmployees.reduce((sum, employee) => sum + getPayrollDue(employee), 0))} ج.م</td>
                          <td>{formatNumber(branchEmployees.reduce((sum, employee) => sum + getCarriedBalance(employee.id), 0))} ج.م</td>
                          <td>{formatNumber(branchEmployees.reduce((sum, employee) => sum + getAdjustmentTotals(employee).extra, 0))} ج.م</td>
                          <td>{formatNumber(branchEmployees.reduce((sum, employee) => sum + getAdvanceTotal(employee), 0))} ج.م</td>
                          <td>{formatNumber(branchEmployees.reduce((sum, employee) => sum + getAdjustmentTotals(employee).deduction, 0))} ج.م</td>
                          <td><strong>{formatNumber(branchEmployees.reduce((sum, employee) => sum + getPayrollNet(employee), 0))} ج.م</strong></td>
                          <td>—</td>
                        </tr>
                      </tfoot>
                    </table>
                  </section>
                )
              })}
              <section className="payroll-grand-total">
                <h3>الإجمالي العام</h3>
                <table>
                  <thead>
                    <tr>
                      <th>الموظف</th><th>الراتب</th><th>أيام العمل</th><th>المستحق</th><th>رصيد مرحل</th><th>الإضافي</th><th>السلف</th><th>الخصومات</th><th>صافي الراتب</th><th>الملاحظات</th>
                    </tr>
                  </thead>
                  <tbody>
                    <tr>
                      <th>الإجمالي العام</th>
                      <td>{formatNumber(employees.filter((employee) => selectedPayrollBranch === 'الكل' || employee.branch === selectedPayrollBranch).reduce((sum, employee) => sum + employee.salary, 0))} ج.م</td>
                      <td>{employees.filter((employee) => selectedPayrollBranch === 'الكل' || employee.branch === selectedPayrollBranch).reduce((sum, employee) => sum + getPayrollWorkDays(employee), 0)} يومًا</td>
                      <td>{formatNumber(employees.filter((employee) => selectedPayrollBranch === 'الكل' || employee.branch === selectedPayrollBranch).reduce((sum, employee) => sum + getPayrollDue(employee), 0))} ج.م</td>
                      <td>{formatNumber(employees.filter((employee) => selectedPayrollBranch === 'الكل' || employee.branch === selectedPayrollBranch).reduce((sum, employee) => sum + getCarriedBalance(employee.id), 0))} ج.م</td>
                      <td>{formatNumber(employees.filter((employee) => selectedPayrollBranch === 'الكل' || employee.branch === selectedPayrollBranch).reduce((sum, employee) => sum + getAdjustmentTotals(employee).extra, 0))} ج.م</td>
                      <td>{formatNumber(employees.filter((employee) => selectedPayrollBranch === 'الكل' || employee.branch === selectedPayrollBranch).reduce((sum, employee) => sum + getAdvanceTotal(employee), 0))} ج.م</td>
                      <td>{formatNumber(employees.filter((employee) => selectedPayrollBranch === 'الكل' || employee.branch === selectedPayrollBranch).reduce((sum, employee) => sum + getAdjustmentTotals(employee).deduction, 0))} ج.م</td>
                      <td><strong>{formatNumber(employees.filter((employee) => selectedPayrollBranch === 'الكل' || employee.branch === selectedPayrollBranch).reduce((sum, employee) => sum + getPayrollNet(employee), 0))} ج.م</strong></td>
                      <td>—</td>
                    </tr>
                  </tbody>
                </table>
              </section>
              <PrintSignatures managerName={displayName} />
            </div>
          </div>
        </div>
      )}

      {selectedArchive && selectedArchiveKey && (
        <div className="print-preview-backdrop" onMouseDown={(event) => {
          if (event.target === event.currentTarget) setSelectedArchiveKey(null)
        }}>
          <div className="print-preview archive-detail-preview" onMouseDown={(event) => event.stopPropagation()}>
            <div className="print-preview-toolbar">
              <h2>تفاصيل الفترة المؤرشفة</h2>
              <div>
                <button type="button" className="secondary-button" onClick={() => setSelectedArchiveKey(null)}>إغلاق</button>
                <button type="button" className="primary-button" onClick={() => window.print()}>طباعة</button>
              </div>
            </div>
            <div className="print-preview-report payroll-print-report">
              <h1>{companyPrintName}</h1>
              <h2>بيان مرتبات مؤرشف</h2>
              <p>الفترة من {selectedArchive.startDate} إلى {selectedArchive.endDate} — الفرع: {selectedArchive.branch}</p>
              <p>تاريخ الإغلاق: {new Date(selectedArchive.closedAt).toLocaleString('ar-EG')}</p>
              <table className="archive-detail-table">
                <thead>
                  <tr>
                    <th>الموظف</th><th>الفرع</th><th>الراتب</th><th>أيام العمل</th><th>المستحق</th>
                    <th>رصيد مرحل</th><th>الإضافي</th><th>السلف</th><th>الخصومات</th>
                    <th>صافي الراتب</th><th>المصروف</th><th>الحالة</th><th>المتبقي</th>
                  </tr>
                </thead>
                <tbody>
                  {selectedArchive.rows.map((row) => {
                    const carriedBalance = row.carriedBalance ??
                      Math.max(row.net - row.due + row.advance + row.deduction, 0)
                    return (
                      <tr key={row.employeeId}>
                        <td>{row.name}</td>
                        <td>{row.branch}</td>
                        <td>{formatNumber(row.salary)} ج.م</td>
                        <td>{row.workDays}</td>
                        <td>{formatNumber(row.due)} ج.م</td>
                        <td>{formatNumber(carriedBalance)} ج.م</td>
                        <td>{formatNumber(row.extra)} ج.م</td>
                        <td>{formatNumber(row.advance)} ج.م</td>
                        <td>{formatNumber(row.deduction)} ج.م</td>
                        <td>{formatNumber(row.net)} ج.م</td>
                        <td>{formatNumber(row.paidAmount)} ج.م</td>
                        <td>{row.paymentStatus}</td>
                        <td>{formatNumber(row.remaining)} ج.م</td>
                      </tr>
                    )
                  })}
                  {selectedArchive.rows.length === 0 && <tr><td colSpan={13}>لا توجد تفاصيل لهذه الفترة.</td></tr>}
                </tbody>
                <tfoot>
                  <tr>
                    <th colSpan={9}>إجمالي صافي الفترة</th>
                    <th>{formatNumber(selectedArchive.totalNet)} ج.م</th>
                    <th>{formatNumber(selectedArchive.rows.reduce((total, row) => total + row.paidAmount, 0))} ج.م</th>
                    <th>—</th>
                    <th>{formatNumber(selectedArchive.rows.reduce((total, row) => total + row.remaining, 0))} ج.م</th>
                  </tr>
                </tfoot>
              </table>
                <PrintSignatures managerName={displayName} />
            </div>
          </div>
        </div>
      )}
    </div>
  )
}
function StatCard({ label, value, detail, icon, tone }: { label: string; value: string; detail: string; icon: string; tone: string }) {
  return (
    <div className="card stat-card">
      <div className={`stat-icon ${tone}`}>{icon}</div>
      <div><p>{label}</p><strong>{value}</strong><span>{detail}</span></div>
    </div>
  )
}

function PrintSignatures({ managerName }: { managerName: string }) {
  return (
    <div className="print-signatures">
      <div><span>إعداد</span><strong>{managerName}</strong><i /></div>
      <div><span>مراجعة</span><i /></div>
      <div><span>اعتماد</span><i /></div>
    </div>
  )
}

function EmployeeIdentity({ employee }: { employee: Employee }) {
  return (
    <div className="employee-identity">
      <div className="avatar">{employee.initials}</div>
      <div><strong>{employee.name}</strong><span>{employee.department}</span></div>
    </div>
  )
}

function EmployeeRow({
  employee,
  full = false,
  archived = false,
  onEdit,
  onArchive,
  onRestore,
}: {
  employee: Employee
  full?: boolean
  archived?: boolean
  onEdit?: (employee: Employee) => void
  onArchive?: (employee: Employee) => void
  onRestore?: () => void
}) {
  const hasActions = onEdit || onArchive || onRestore
  return (
    <div className={full ? `table-row full ${hasActions ? 'employee-row' : ''}` : 'table-row compact'}>
      {full && <span className="employee-code">{getEmployeeCode(employee)}</span>}
      <EmployeeIdentity employee={employee} />
      {full && <>
        <span>{employee.department}</span>
        <span>{employee.branch}</span>
        <span>{formatNumber(employee.salary)} ج.م</span>
        <StatusBadge status={archived ? 'مؤرشف' : employee.status} />
        <div className="employee-row-actions">
          {onEdit && <button type="button" className="more-button" title="تعديل بيانات الموظف" aria-label={`تعديل بيانات ${employee.name}`} onClick={() => onEdit(employee)}>✎</button>}
          {onArchive && <button type="button" className="employee-delete-button" title="حذف الموظف" aria-label={`حذف ${employee.name}`} onClick={() => onArchive(employee)}>×</button>}
          {onRestore && <button type="button" className="employee-restore-button" title="إعادة تفعيل الموظف" aria-label={`إعادة تفعيل ${employee.name}`} onClick={onRestore}>↶</button>}
        </div>
      </>}
    </div>
  )
}

function StatusBadge({ status }: { status: string }) {
  const tone = status === 'نشط' || status === 'مقبولة' || status === 'حاضر'
    ? 'green'
    : status === 'قيد الانتظار' || status === 'إجازة'
      ? 'orange'
      : status === 'مؤرشف' ? 'gray' : 'red'
  return <span className={`status-badge ${tone}`}>{status}</span>
}

function AttendanceTable({
  employees,
  startDate,
  endDate,
  records,
  onToggle,
}: {
  employees: Employee[]
  startDate: string
  endDate: string
  records: Record<string, boolean>
  onToggle: (key: string) => void
}) {
  const start = new Date(`${startDate}T00:00:00`)
  const end = new Date(`${endDate}T00:00:00`)
  const days: Date[] = []

  if (!Number.isNaN(start.getTime()) && !Number.isNaN(end.getTime()) && start <= end) {
    for (const date = new Date(start); date <= end; date.setDate(date.getDate() + 1)) {
      days.push(new Date(date))
    }
  }

  return (
    <div className="card attendance-table-card">
      <div className="attendance-table-header">
        <h2>سجل حضور الموظفين</h2>
        <p>{days.length} يوم محدد</p>
      </div>
      <div className="attendance-table-scroll">
        <table className="attendance-table">
          <thead>
            <tr>
              <th>الموظف</th>
              {days.map((day) => (
                <th key={toLocalDateKey(day)}>
                  <span>{day.toLocaleDateString('ar-EG', { weekday: 'narrow' })}</span>
                  <strong>{day.getDate()}</strong>
                </th>
              ))}
              <th>أيام الحضور</th>
            </tr>
          </thead>
          <tbody>
            {employees.map((employee) => {
              const presentDays = days.filter((day) => records[`${employee.id}-${toLocalDateKey(day)}`]).length
              return (
                <tr key={employee.id}>
                  <td>
                    <EmployeeIdentity employee={employee} />
                  </td>
                  {days.map((day) => {
                    const dateKey = toLocalDateKey(day)
                    const recordKey = `${employee.id}-${dateKey}`
                    return (
                      <td key={recordKey}>
                        <label className="attendance-checkbox" title={`حضور ${employee.name} يوم ${dateKey}`}>
                          <input
                            type="checkbox"
                            checked={Boolean(records[recordKey])}
                            onChange={() => onToggle(recordKey)}
                          />
                          <span>حضور</span>
                        </label>
                      </td>
                    )
                  })}
                  <td><strong className="attendance-count">{presentDays}</strong></td>
                </tr>
              )
            })}
            {employees.length === 0 && (
              <tr>
                <td colSpan={days.length + 2} className="empty-state">لا يوجد موظفون مرتبطون بهذا الفرع</td>
              </tr>
            )}
          </tbody>
        </table>
      </div>
    </div>
  )
}
