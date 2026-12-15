import { useEffect, useMemo, useState } from 'react'
import * as XLSX from '@e965/xlsx'
import './App.css'

type Page = 'overview' | 'employees' | 'attendance' | 'leaves' | 'advances' | 'payroll' | 'settings'

type Employee = {
  id: number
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
  status: 'مستحق للصرف' | 'مصروف' | 'معلق'
  paidAmount: number
  paidDate: string
  reason: string
}

type CarriedPayrollBalance = {
  employeeId: number
  periodKey: string
  amount: number
  reason: string
}

const employeesSeed: Employee[] = [
  { id: 1, name: 'أحمد محمد', department: 'التكنولوجيا', branch: 'الفرع الرئيسي', salary: 12500, workDays: 26, extra: 400, advances: 500, deductions: 250, status: 'نشط', initials: 'أم', notes: '' },
  { id: 2, name: 'سارة علي', department: 'المبيعات', branch: 'فرع القاهرة', salary: 9800, workDays: 24, extra: 300, advances: 300, deductions: 150, status: 'نشط', initials: 'سع', notes: '' },
  { id: 3, name: 'محمود حسن', department: 'المالية', branch: 'فرع الجيزة', salary: 14500, workDays: 26, extra: 600, advances: 0, deductions: 300, status: 'إجازة', initials: 'مح', notes: '' },
  { id: 4, name: 'نور خالد', department: 'التكنولوجيا', branch: 'الفرع الرئيسي', salary: 13200, workDays: 25, extra: 350, advances: 400, deductions: 200, status: 'نشط', initials: 'نخ', notes: '' },
  { id: 5, name: 'يوسف إبراهيم', department: 'الموارد البشرية', branch: 'فرع الإسكندرية', salary: 11000, workDays: 26, extra: 250, advances: 250, deductions: 180, status: 'نشط', initials: 'يإ', notes: '' },
]

const navItems: { id: Page; label: string; icon: string }[] = [
  { id: 'overview', label: 'نظرة عامة', icon: '▦' },
  { id: 'employees', label: 'الموظفون', icon: '♙' },
  { id: 'attendance', label: 'الحضور والانصراف', icon: '◷' },
  { id: 'leaves', label: 'الإضافي والخصومات', icon: '±' },
  { id: 'advances', label: 'السلف', icon: '¤' },
  { id: 'payroll', label: 'المرتبات', icon: '₪' },
  { id: 'settings', label: 'الإعدادات', icon: '⚙' },
]

function formatNumber(value: number) {
  return new Intl.NumberFormat('ar-EG').format(value)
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

function App() {
  const [page, setPage] = useState<Page>('overview')
  const [sidebarCollapsed, setSidebarCollapsed] = useState(
    localStorage.getItem('smartPayrollSidebarCollapsed') === 'true',
  )
  const [employees, setEmployees] = useState<Employee[]>(() => {
    try {
      const saved = localStorage.getItem('smartPayrollEmployees')
      if (saved) {
        const parsed = JSON.parse(saved)
        if (Array.isArray(parsed)) return parsed as Employee[]
      }
    } catch {}
    return employeesSeed
  })
  const [search, setSearch] = useState('')
  const [employeeNameSearch, setEmployeeNameSearch] = useState('')
  const [employeeBranchFilter, setEmployeeBranchFilter] = useState('الكل')
  const [showEmployeeModal, setShowEmployeeModal] = useState(false)
  const [showPrintPreview, setShowPrintPreview] = useState(false)
  const [showPayrollPrintPreview, setShowPayrollPrintPreview] = useState(false)
  const [editingEmployee, setEditingEmployee] = useState<Employee | null>(null)
  const [companyName, setCompanyName] = useState(() => localStorage.getItem('smartPayrollCompanyName') || 'Smart Payroll')
  const [branches, setBranches] = useState(() => {
    const savedBranches = localStorage.getItem('smartPayrollBranches')
    if (!savedBranches) return ['الفرع الرئيسي', 'فرع القاهرة', 'فرع الجيزة', 'فرع الإسكندرية']
    try {
      const parsed = JSON.parse(savedBranches)
      return Array.isArray(parsed) && parsed.length > 0 ? parsed as string[] : ['الفرع الرئيسي']
    } catch {
      return ['الفرع الرئيسي']
    }
  })
  const [settingsSaved, setSettingsSaved] = useState(false)
  const [adjustmentEmployeeName, setAdjustmentEmployeeName] = useState('')
  const [adjustmentUnit, setAdjustmentUnit] = useState<'يوم' | 'ساعة'>('ساعة')
  const [adjustmentQuantity, setAdjustmentQuantity] = useState('')
  const [workHoursPerDay, setWorkHoursPerDay] = useState(() =>
    Number(localStorage.getItem('smartPayrollWorkHoursPerDay')) || 8,
  )
  const [workDaysPerMonth, setWorkDaysPerMonth] = useState(() =>
    Number(localStorage.getItem('smartPayrollWorkDaysPerMonth')) || 26,
  )
  const [importMessage, setImportMessage] = useState('')
  const [selectedPayrollBranch, setSelectedPayrollBranch] = useState('الكل')
  const [payrollStartDate, setPayrollStartDate] = useState('2026-12-01')
  const [payrollEndDate, setPayrollEndDate] = useState('2026-12-31')
  const [payrollArchives, setPayrollArchives] = useState<Record<string, unknown>>(() => {
    try {
      return JSON.parse(localStorage.getItem('smartPayrollArchives') || '{}')
    } catch {
      return {}
    }
  })
  const [payrollPeriodStatus, setPayrollPeriodStatus] = useState('')
  const [payrollEmployeeStatuses, setPayrollEmployeeStatuses] = useState<PayrollEmployeeStatus[]>(() => {
    try {
      return JSON.parse(localStorage.getItem('smartPayrollEmployeeStatuses') || '[]')
    } catch {
      return []
    }
  })
  const [carriedBalances, setCarriedBalances] = useState<CarriedPayrollBalance[]>(() => {
    try {
      return JSON.parse(localStorage.getItem('smartPayrollCarriedBalances') || '[]')
    } catch {
      return []
    }
  })
  const [attendanceBranch, setAttendanceBranch] = useState(branches[0] || 'الفرع الرئيسي')
  const [attendanceStartDate, setAttendanceStartDate] = useState('2026-12-01')
  const [attendanceEndDate, setAttendanceEndDate] = useState('2026-12-31')
  const [attendanceRecords, setAttendanceRecords] = useState<Record<string, boolean>>(() => {
    try {
      return JSON.parse(localStorage.getItem('smartPayrollAttendance') || '{}') as Record<string, boolean>
    } catch {
      return {}
    }
  })
  const [attendanceImportMessage, setAttendanceImportMessage] = useState('')
  const [attendanceSaveMessage, setAttendanceSaveMessage] = useState('')
  const [adjustments, setAdjustments] = useState<PayrollAdjustment[]>(() => {
    try {
      return JSON.parse(localStorage.getItem('smartPayrollAdjustments') || '[]') as PayrollAdjustment[]
    } catch {
      return []
    }
  })
  const [advances, setAdvances] = useState<EmployeeAdvance[]>(() => {
    try {
      return JSON.parse(localStorage.getItem('smartPayrollAdvances') || '[]') as EmployeeAdvance[]
    } catch {
      return []
    }
  })

  useEffect(() => {
    localStorage.setItem('smartPayrollAttendance', JSON.stringify(attendanceRecords))
  }, [attendanceRecords])

  useEffect(() => {
    localStorage.setItem('smartPayrollSidebarCollapsed', String(sidebarCollapsed))
  }, [sidebarCollapsed])

  useEffect(() => {
    localStorage.setItem('smartPayrollAttendanceFilters', JSON.stringify({
      branch: attendanceBranch,
      startDate: attendanceStartDate,
      endDate: attendanceEndDate,
    }))
  }, [attendanceBranch, attendanceStartDate, attendanceEndDate])

  useEffect(() => {
    localStorage.setItem('smartPayrollAdjustments', JSON.stringify(adjustments))
  }, [adjustments])

  useEffect(() => {
    localStorage.setItem('smartPayrollAdvances', JSON.stringify(advances))
  }, [advances])

  useEffect(() => {
    localStorage.setItem('smartPayrollCompanyName', companyName)
  }, [companyName])

  useEffect(() => {
    localStorage.setItem('smartPayrollBranches', JSON.stringify(branches))
  }, [branches])

  useEffect(() => {
    localStorage.setItem('smartPayrollEmployees', JSON.stringify(employees))
  }, [employees])

  useEffect(() => {
    localStorage.setItem('smartPayrollWorkHoursPerDay', String(workHoursPerDay))
  }, [workHoursPerDay])

  useEffect(() => {
    localStorage.setItem('smartPayrollWorkDaysPerMonth', String(workDaysPerMonth))
  }, [workDaysPerMonth])

  useEffect(() => {
    localStorage.setItem('smartPayrollArchives', JSON.stringify(payrollArchives))
  }, [payrollArchives])

  useEffect(() => {
    localStorage.setItem('smartPayrollEmployeeStatuses', JSON.stringify(payrollEmployeeStatuses))
  }, [payrollEmployeeStatuses])

  useEffect(() => {
    localStorage.setItem('smartPayrollCarriedBalances', JSON.stringify(carriedBalances))
  }, [carriedBalances])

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
  const getPayrollNet = (employee: Employee) => {
    const baseDue = getEmployeeDue(employee, getPayrollWorkDays(employee), workDaysPerMonth)
    const totals = getAdjustmentTotals(employee)
    return baseDue + totals.extra - totals.deduction - getAdvanceTotal(employee) + getCarriedBalance(employee.id)
  }

  const payrollStatsEmployees = selectedPayrollBranch === 'الكل'
    ? employees
    : employees.filter((employee) => employee.branch === selectedPayrollBranch)
  const netPayroll = payrollStatsEmployees.reduce((total, employee) => total + getPayrollNet(employee), 0)
  const currentPeriodKey = `${payrollStartDate}_${payrollEndDate}_${selectedPayrollBranch}`
  const isPayrollPeriodClosed = Boolean(payrollArchives[currentPeriodKey])
  const getPayrollEmployeeStatus = (employeeId: number) =>
    payrollEmployeeStatuses.find(
      (item) => item.employeeId === employeeId && item.periodKey === currentPeriodKey,
    )
  const getCarriedBalance = (employeeId: number) =>
    carriedBalances
      .filter((item) => item.employeeId === employeeId)
      .reduce((sum, item) => sum + item.amount, 0)
  const updatePayrollEmployeeStatus = (
    employeeId: number,
    status: PayrollEmployeeStatus['status'],
    paidAmount = 0,
    paidDate = '',
    reason = '',
  ) => {
    setPayrollEmployeeStatuses((current) => [
      ...current.filter((item) => !(item.employeeId === employeeId && item.periodKey === currentPeriodKey)),
      { employeeId, periodKey: currentPeriodKey, status, paidAmount, paidDate, reason },
    ])
    if (status === 'مصروف' && paidAmount > 0) {
      let remainingPaidAmount = paidAmount
      setCarriedBalances((current) =>
        current
          .map((item) => {
            if (item.employeeId !== employeeId || remainingPaidAmount <= 0) return item
            const settledAmount = Math.min(item.amount, remainingPaidAmount)
            remainingPaidAmount -= settledAmount
            return { ...item, amount: item.amount - settledAmount }
          })
          .filter((item) => item.amount > 0),
      )
    }
  }

  const closePayrollPeriod = () => {
    if (isPayrollPeriodClosed) {
      setPayrollPeriodStatus('هذه الفترة مؤرشفة ومغلقة بالفعل.')
      return
    }
    const suspendedBalances: CarriedPayrollBalance[] = payrollStatsEmployees
      .filter((employee) => getPayrollEmployeeStatus(employee.id)?.status === 'معلق')
      .map((employee) => {
        const status = getPayrollEmployeeStatus(employee.id)
        return {
          employeeId: employee.id,
          periodKey: currentPeriodKey,
          amount: Math.max(getPayrollNet(employee) - getCarriedBalance(employee.id), 0),
          reason: status?.reason || 'لم يتم الصرف',
        }
      })
    if (suspendedBalances.length > 0) {
      setCarriedBalances((current) => [...current, ...suspendedBalances])
    }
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
      suspendedBalances.length > 0
        ? `تم إغلاق الفترة وأرشفة بياناتها، وتم ترحيل ${suspendedBalances.length} صرف معلق إلى الفترة القادمة.`
        : 'تم إغلاق الفترة وأرشفة بياناتها بنجاح.',
    )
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
        Number(adjustmentQuantity) || 0,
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
    const branch = String(form.get('branch') || branches[0] || 'الفرع الرئيسي')
    const salary = Number(form.get('salary') || 0)
    const workDays = Number(form.get('workDays') || 26)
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
        { id: Date.now(), name, department, branch, salary, workDays, extra, advances, deductions, notes, status: 'نشط', initials: name.slice(0, 2) },
      ])
    }
    event.currentTarget.reset()
    setShowEmployeeModal(false)
    setEditingEmployee(null)
  }

  const openAddModal = () => {
    setEditingEmployee(null)
    setShowEmployeeModal(true)
  }

  const openEditModal = (employee: Employee) => {
    setEditingEmployee(employee)
    setShowEmployeeModal(true)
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
      ...employees.map((employee) => [employee.id, employee.name, employee.branch, employee.salary]),
    ])
  }

  const exportAttendance = () => {
    const dates = getDateRange(attendanceStartDate, attendanceEndDate)
    const branchEmployees = employees.filter((employee) => employee.branch === attendanceBranch)
    const rows: (string | number)[][] = [
      ['كود الموظف', 'اسم الموظف', 'اسم الفرع', 'من تاريخ', 'إلى تاريخ', ...dates.map((date) => toLocalDateKey(date))],
      ...branchEmployees.map((employee) => [
        employee.id,
        employee.name,
        employee.branch,
        attendanceStartDate,
        attendanceEndDate,
        ...dates.map((date) => attendanceRecords[`${employee.id}-${toLocalDateKey(date)}`] ? 'حضور' : 'غائب'),
      ]),
    ]
    const worksheet = XLSX.utils.aoa_to_sheet(rows)
    worksheet['!cols'] = rows[0].map((_, columnIndex) => ({
      wch: columnIndex < 5 ? 18 : 14,
    }))
    const workbook = XLSX.utils.book_new()
    XLSX.utils.book_append_sheet(workbook, worksheet, 'الحضور')
    XLSX.writeFile(workbook, `attendance-${attendanceBranch}-${attendanceStartDate}-${attendanceEndDate}.xlsx`)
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
    if (importedStart) setAttendanceStartDate(importedStart)
    if (importedEnd) setAttendanceEndDate(importedEnd)

    const dateColumns = header.slice(5)
    const nextRecords: Record<string, boolean> = {}
    lines.slice(1).forEach((values) => {
      const code = values[codeIndex]?.trim()
      if (!code) return
      const employee = employees.find((item) => String(item.id) === code)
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
      ['كود الموظف', 'اسم الموظف', 'اسم الفرع', 'الراتب'],
      ['EMP-001', 'ليلى أحمد', branches[0] || 'الفرع الرئيسي', 8000],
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
    const codeIndex = header.findIndex((value) => value.includes('كود الموظف'))
    const nameIndex = header.findIndex((value) => value.includes('اسم الموظف'))
    const branchIndex = header.findIndex((value) => value.includes('اسم الفرع'))
    const salaryIndex = header.findIndex((value) => value.includes('الراتب'))
    if ([codeIndex, nameIndex, branchIndex, salaryIndex].some((index) => index < 0)) {
      setImportMessage('تأكد أن عنوان الأعمدة يطابق قالب الموظفين.')
      event.target.value = ''
      return
    }
    const imported = lines.slice(1).map((line, index) => {
      const values = parseCsvLine(line)
      const name = values[nameIndex]?.trim()
      if (!name) return null
      const code = values[codeIndex]?.trim()
      const salary = Number(String(values[salaryIndex] || '0').replace(/[^\d.-]/g, ''))
      const branch = values[branchIndex]?.trim() || branches[0] || 'الفرع الرئيسي'
      const numericCode = Number(code.replace(/^EMP-/i, ''))
      return {
        id: Number.isFinite(numericCode) && numericCode > 0 ? numericCode : Date.now() + index,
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
    }).filter((employee): employee is Employee => employee !== null)
    if (imported.length === 0) {
      setImportMessage('لم يتم العثور على موظفين صالحين.')
    } else {
      setEmployees((current) => [...current, ...imported])
      setImportMessage(`تم استيراد ${imported.length} موظفًا بنجاح.`)
    }
    event.target.value = ''
  }

  return (
    <div className={`app-shell ${sidebarCollapsed ? 'sidebar-collapsed' : ''}`} dir="rtl">
      <aside className="sidebar">
        <div className="brand">
          <div className="brand-mark">SP</div>
          <div>
            <strong>{companyName}</strong>
            <span>نظام الموارد البشرية</span>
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
          <div className="avatar small">م ع</div>
          <div>
            <strong>محمد عزام</strong>
            <span>مدير النظام</span>
          </div>
          <button className="icon-button" title="الإعدادات" onClick={() => setPage('settings')}>⚙</button>
        </div>
      </aside>

      <main className="main">
        <header className="topbar">
          <div>
            <p className="eyebrow">شهر ديسمبر 2026</p>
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

        {page === 'overview' && (
          <div className="content">
            <section className="stats-grid">
              <StatCard label="إجمالي الموظفين" value={String(employees.length)} detail="+2 هذا الشهر" icon="♙" tone="violet" />
              <StatCard label="حاضرون اليوم" value="42" detail="من أصل 45 موظف" icon="✓" tone="green" />
              <StatCard label="طلبات الإجازة" value="7" detail="3 بانتظار الموافقة" icon="☼" tone="orange" />
              <StatCard label="صافي الرواتب" value={`${formatNumber(Math.round(netPayroll))} ج.م`} detail="عن شهر ديسمبر" icon="₪" tone="blue" />
            </section>

            <section className="dashboard-grid">
              <div className="card payroll-chart">
                <div className="card-header">
                  <div><h2>تطور الرواتب</h2><p>مقارنة الأشهر الستة الأخيرة</p></div>
                  <button className="select-button">آخر 6 أشهر⌄</button>
                </div>
                <div className="chart">
                  {[58, 68, 63, 75, 71, 88].map((height, index) => (
                    <div className="bar-column" key={index}>
                      <div className="bar-track"><div className="bar" style={{ height: `${height}%` }} /></div>
                      <span>{['يوليو', 'أغسطس', 'سبتمبر', 'أكتوبر', 'نوفمبر', 'ديسمبر'][index]}</span>
                    </div>
                  ))}
                </div>
              </div>

              <div className="card attendance-card">
                <div className="card-header"><div><h2>حالة الحضور اليوم</h2><p>آخر تحديث منذ دقيقة</p></div></div>
                <div className="donut">
                  <div className="donut-center"><strong>93%</strong><span>حضور</span></div>
                </div>
                <div className="attendance-legend">
                  <span><i className="dot green" />حاضر <strong>42</strong></span>
                  <span><i className="dot orange" />متأخر <strong>3</strong></span>
                  <span><i className="dot red" />غائب <strong>2</strong></span>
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

              <div className="card leaves-card">
                <div className="card-header">
                  <div><h2>طلبات الإجازة</h2><p>تحتاج إلى مراجعتك</p></div>
                  <button className="link-button" onClick={() => setPage('leaves')}>عرض الكل</button>
                </div>
                <LeaveRequest name="سارة علي" type="إجازة سنوية" dates="16 - 18 ديسمبر" status="قيد الانتظار" />
                <LeaveRequest name="يوسف إبراهيم" type=" إذن شخصي" dates="15 ديسمبر، ساعتان" status="قيد الانتظار" />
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
                <span>الموظف</span><span>القسم</span><span>الفرع</span><span>الراتب الأساسي</span><span>الحالة</span><span />
              </div>
              {filteredEmployees.map((employee) => <EmployeeRow employee={employee} key={employee.id} full onEdit={openEditModal} />)}
              {filteredEmployees.length === 0 && <div className="empty-state">لا توجد نتائج مطابقة للبحث</div>}
            </div>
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
                <label htmlFor="attendanceStartDate">من تاريخ</label>
                <input
                  id="attendanceStartDate"
                  type="date"
                  value={attendanceStartDate}
                  max={attendanceEndDate}
                  onChange={(event) => setAttendanceStartDate(event.target.value)}
                />
              </div>
              <div className="attendance-filter-item">
                <label htmlFor="attendanceEndDate">إلى تاريخ</label>
                <input
                  id="attendanceEndDate"
                  type="date"
                  value={attendanceEndDate}
                  min={attendanceStartDate}
                  onChange={(event) => setAttendanceEndDate(event.target.value)}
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
              startDate={attendanceStartDate}
              endDate={attendanceEndDate}
              records={attendanceRecords}
              onToggle={(key) => setAttendanceRecords((current) => ({ ...current, [key]: !current[key] }))}
            />
            <div className="attendance-save-footer">
              {attendanceSaveMessage && <div className="settings-success attendance-save-message">{attendanceSaveMessage}</div>}
              <button
                type="button"
                className="primary-button attendance-save-button"
                onClick={() => {
                  localStorage.setItem('smartPayrollAttendance', JSON.stringify(attendanceRecords))
                  localStorage.setItem('smartPayrollAttendanceFilters', JSON.stringify({
                    branch: attendanceBranch,
                    startDate: attendanceStartDate,
                    endDate: attendanceEndDate,
                  }))
                  setAttendanceSaveMessage('تم الحفظ')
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
                const quantity = Number(form.get('quantity'))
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
                <label>العدد<input name="quantity" type="text" inputMode="decimal" pattern="[0-9]*[.]?[0-9]*" required placeholder="اكتب العدد" value={adjustmentQuantity} onChange={(event) => setAdjustmentQuantity(event.target.value)} /></label>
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
                <button type="button" className="secondary-button" disabled={isPayrollPeriodClosed} onClick={closePayrollPeriod}>إغلاق وأرشفة الفترة</button>
                <button type="button" className="primary-button" onClick={startNextPayrollPeriod}>بدء فترة جديدة</button>
              </div>
            </div>
            {payrollPeriodStatus && <div className={isPayrollPeriodClosed ? 'settings-success payroll-period-status' : 'import-message payroll-period-status'}>{payrollPeriodStatus}</div>}
            <div className="payroll-by-branch">
              {(selectedPayrollBranch === 'الكل' ? branches : branches.filter((branch) => branch === selectedPayrollBranch)).map((branch) => {
                const branchEmployees = employees.filter((employee) => employee.branch === branch)
                const branchBasic = branchEmployees.reduce((sum, employee) => sum + employee.salary, 0)
                const branchNet = branchEmployees.reduce((sum, employee) => sum + getPayrollNet(employee), 0)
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
                      <div className="table-header"><span>الموظف</span><span>الراتب</span><span>أيام العمل</span><span>المستحق</span><span>الإضافي</span><span>السلف</span><span>الخصومات</span><span>صافي الراتب</span><span>رصيد مرحل</span><span>حالة الصرف</span><span>الملاحظات</span></div>
                      {branchEmployees.map((employee) => (
                        <div className="table-row full" key={employee.id}>
                          <EmployeeIdentity employee={employee} />
                          <span>{formatNumber(employee.salary)} ج.م</span>
                          <span>{getPayrollWorkDays(employee)} يومًا</span>
                          <span>{formatNumber(getPayrollDue(employee))} ج.م</span>
                          <span>{formatNumber(getAdjustmentTotals(employee).extra)} ج.م</span>
                          <span>{formatNumber(getAdvanceTotal(employee))} ج.م</span>
                          <span>{formatNumber(getAdjustmentTotals(employee).deduction)} ج.م</span>
                          <strong>{formatNumber(getPayrollNet(employee))} ج.م</strong>
                          <span className="carried-balance">{formatNumber(getCarriedBalance(employee.id))} ج.م</span>
                          <select
                            className="payroll-status-select"
                            value={getPayrollEmployeeStatus(employee.id)?.status || 'مستحق للصرف'}
                            onChange={(event) => {
                              const status = event.target.value as PayrollEmployeeStatus['status']
                              if (status === 'مصروف') {
                                const paidAmount = window.prompt('المبلغ المدفوع:', String(getPayrollNet(employee)))
                                if (paidAmount === null) return
                                const paidDate = window.prompt('تاريخ الصرف:', payrollEndDate)
                                updatePayrollEmployeeStatus(employee.id, status, Number(paidAmount) || 0, paidDate || payrollEndDate)
                              } else if (status === 'معلق') {
                                const reason = window.prompt('سبب التعليق:')
                                if (reason === null) return
                                updatePayrollEmployeeStatus(employee.id, status, 0, '', reason)
                              } else {
                                updatePayrollEmployeeStatus(employee.id, status)
                              }
                            }}
                          >
                            <option>مستحق للصرف</option>
                            <option>مصروف</option>
                            <option>معلق</option>
                          </select>
                          <span>{employee.notes || '—'}</span>
                        </div>
                      ))}
                      {branchEmployees.length === 0 && <div className="empty-state">لا يوجد موظفون مرتبطون بهذا الفرع</div>}
                    </div>
                  </div>
                )
              })}
            </div>
          </div>
        )}

        {page === 'advances' && (
          <div className="content">
            <form
              className="card adjustment-form-card"
              onSubmit={(event) => {
                event.preventDefault()
                const form = new FormData(event.currentTarget)
                const employeeName = String(form.get('employeeName') || '').trim()
                const employee = employees.find((item) =>
                  `${item.name} - ${item.branch}` === employeeName || item.name === employeeName,
                )
                const amount = Number(form.get('amount'))
                const date = String(form.get('date'))
                const notes = String(form.get('notes') || '').trim()
                const deductionType = String(form.get('deductionType')) as 'فوري' | 'دفعات'
                const installmentCount = Number(form.get('installmentCount') || 1)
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
                <label>مبلغ السلفة<input name="amount" type="text" inputMode="decimal" pattern="[0-9]*[.]?[0-9]*" required placeholder="اكتب مبلغ السلفة" /></label>
                <label>تاريخ السلفة<input name="date" type="date" required /></label>
                <label>طريقة الخصم
                  <select name="deductionType" required defaultValue="فوري">
                    <option>فوري</option>
                    <option>دفعات</option>
                  </select>
                </label>
                <label>عدد الدفعات<input name="installmentCount" type="text" inputMode="numeric" pattern="[0-9]*" defaultValue="2" placeholder="اكتب عدد الدفعات" /></label>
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
            <form
              className="card settings-card"
              onSubmit={(event) => {
                event.preventDefault()
                const form = new FormData(event.currentTarget)
                const nextCompanyName = String(form.get('companyName') || '').trim()
                const nextBranches = branches.map((branch) => branch.trim()).filter(Boolean)
                const nextWorkHoursPerDay = Number(form.get('workHoursPerDay'))
                const nextWorkDaysPerMonth = Number(form.get('workDaysPerMonth'))
                if (!nextCompanyName || nextBranches.length === 0) return
                if (!Number.isFinite(nextWorkHoursPerDay) || nextWorkHoursPerDay <= 0) return
                if (!Number.isFinite(nextWorkDaysPerMonth) || nextWorkDaysPerMonth <= 0) return
                setCompanyName(nextCompanyName)
                setBranches(nextBranches)
                setWorkHoursPerDay(nextWorkHoursPerDay)
                setWorkDaysPerMonth(nextWorkDaysPerMonth)
                setSettingsSaved(true)
              }}
            >
              <div className="card-header">
                <div><h2>بيانات الشركة والفروع</h2><p>عرّف اسم الشركة والفروع المتاحة لربط الموظفين</p></div>
              </div>
              <div className="settings-form">
                <label>اسم الشركة<input name="companyName" required defaultValue={companyName} /></label>
                <div className="work-time-settings">
                  <label>ساعات العمل يوميًا
                    <input name="workHoursPerDay" type="number" min="1" max="24" step="0.25" required defaultValue={workHoursPerDay} />
                  </label>
                  <label>أيام العمل شهريًا
                    <input name="workDaysPerMonth" type="number" min="1" max="31" step="1" required defaultValue={workDaysPerMonth} />
                  </label>
                </div>
                <div className="branches-section">
                  <div className="branches-header">
                    <span>الفروع</span>
                    <button
                      type="button"
                      className="secondary-button add-branch-button"
                      onClick={() => setBranches((current) => [...current, `فرع جديد ${current.length + 1}`])}
                    >
                      + إضافة فرع
                    </button>
                  </div>
                  <div className="branches-grid">
                    {branches.map((branch, index) => (
                      <div className="branch-card" key={`${index}-${branch}`}>
                        <label>
                          <span>اسم الفرع</span>
                          <input
                            value={branch}
                            id={`branch-name-${index}`}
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
                <div className="modal-actions"><button className="primary-button" type="submit">حفظ الإعدادات</button></div>
              </div>
            </form>
          </div>
        )}
      </main>

      {showEmployeeModal && (
        <div className="modal-backdrop" onMouseDown={() => { setShowEmployeeModal(false); setEditingEmployee(null) }}>
          <div className="modal" onMouseDown={(event) => event.stopPropagation()}>
            <div className="modal-header"><div><h2>{editingEmployee ? 'تعديل بيانات الموظف' : 'إضافة موظف جديد'}</h2><p>{editingEmployee ? 'حدّث بيانات الموظف وربطه بالفرع' : 'أدخل بيانات الموظف الأساسية'}</p></div><button onClick={() => { setShowEmployeeModal(false); setEditingEmployee(null) }}>×</button></div>
            <form onSubmit={addEmployee}>
              <label>اسم الموظف<input name="name" required defaultValue={editingEmployee?.name || ''} placeholder="مثال: ليلى أحمد" /></label>
              <label>القسم<select name="department" defaultValue={editingEmployee?.department || 'التكنولوجيا'}><option>التكنولوجيا</option><option>المالية</option><option>المبيعات</option><option>الموارد البشرية</option><option>عام</option></select></label>
              <label>الفرع
                <select name="branch" required defaultValue={editingEmployee?.branch || branches[0]}>
                  {branches.map((branch) => <option key={branch}>{branch}</option>)}
                </select>
              </label>
              <label>الراتب<input name="salary" required type="number" min="0" defaultValue={editingEmployee?.salary || ''} placeholder="8000" /></label>
              <label>عدد أيام العمل<input name="workDays" required type="number" min="0" max="31" defaultValue={editingEmployee?.workDays ?? 26} /></label>
              <label>الملاحظات<textarea name="notes" rows={3} defaultValue={editingEmployee?.notes || ''} placeholder="ملاحظات إضافية للموظف" /></label>
              <div className="modal-actions"><button type="button" className="secondary-button" onClick={() => { setShowEmployeeModal(false); setEditingEmployee(null) }}>إلغاء</button><button className="primary-button" type="submit">{editingEmployee ? 'حفظ التعديلات' : 'إضافة الموظف'}</button></div>
            </form>
          </div>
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
              <h1>{companyName}</h1>
              <h2>بيان الموظفين</h2>
              {employeeBranchFilter !== 'الكل' && <p>الفرع: {employeeBranchFilter}</p>}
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
              <h1>{companyName}</h1>
              <h2>بيان المرتبات</h2>
              <p>الفترة من {payrollStartDate} إلى {payrollEndDate}</p>
              {(selectedPayrollBranch === 'الكل' ? branches : branches.filter((branch) => branch === selectedPayrollBranch)).map((branch) => {
                const branchEmployees = employees.filter((employee) => employee.branch === branch)
                if (branchEmployees.length === 0) return null
                return (
                  <section key={branch}>
                    <h3>{branch}</h3>
                    <table>
                      <thead>
                        <tr>
                          <th>الموظف</th><th>الراتب</th><th>أيام العمل</th><th>المستحق</th><th>الإضافي</th><th>السلف</th><th>الخصومات</th><th>صافي الراتب</th><th>رصيد مرحل</th><th>الملاحظات</th>
                        </tr>
                      </thead>
                      <tbody>
                        {branchEmployees.map((employee) => (
                          <tr key={employee.id}>
                            <td>{employee.name}</td>
                            <td>{formatNumber(employee.salary)} ج.م</td>
                            <td>{getPayrollWorkDays(employee)}</td>
                            <td>{formatNumber(getPayrollDue(employee))} ج.م</td>
                            <td>{formatNumber(getAdjustmentTotals(employee).extra)} ج.م</td>
                            <td>{formatNumber(getAdvanceTotal(employee))} ج.م</td>
                            <td>{formatNumber(getAdjustmentTotals(employee).deduction)} ج.م</td>
                            <td><strong>{formatNumber(getPayrollNet(employee))} ج.م</strong></td>
                            <td>{formatNumber(getCarriedBalance(employee.id))} ج.م</td>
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
                          <td>{formatNumber(branchEmployees.reduce((sum, employee) => sum + getAdjustmentTotals(employee).extra, 0))} ج.م</td>
                          <td>{formatNumber(branchEmployees.reduce((sum, employee) => sum + getAdvanceTotal(employee), 0))} ج.م</td>
                          <td>{formatNumber(branchEmployees.reduce((sum, employee) => sum + getAdjustmentTotals(employee).deduction, 0))} ج.م</td>
                          <td><strong>{formatNumber(branchEmployees.reduce((sum, employee) => sum + getPayrollNet(employee), 0))} ج.م</strong></td>
                          <td>{formatNumber(branchEmployees.reduce((sum, employee) => sum + getCarriedBalance(employee.id), 0))} ج.م</td>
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
                      <th>الموظف</th><th>الراتب</th><th>أيام العمل</th><th>المستحق</th><th>الإضافي</th><th>السلف</th><th>الخصومات</th><th>صافي الراتب</th><th>رصيد مرحل</th><th>الملاحظات</th>
                    </tr>
                  </thead>
                  <tbody>
                    <tr>
                      <th>الإجمالي العام</th>
                      <td>{formatNumber(employees.filter((employee) => selectedPayrollBranch === 'الكل' || employee.branch === selectedPayrollBranch).reduce((sum, employee) => sum + employee.salary, 0))} ج.م</td>
                      <td>{employees.filter((employee) => selectedPayrollBranch === 'الكل' || employee.branch === selectedPayrollBranch).reduce((sum, employee) => sum + getPayrollWorkDays(employee), 0)} يومًا</td>
                      <td>{formatNumber(employees.filter((employee) => selectedPayrollBranch === 'الكل' || employee.branch === selectedPayrollBranch).reduce((sum, employee) => sum + getPayrollDue(employee), 0))} ج.م</td>
                      <td>{formatNumber(employees.filter((employee) => selectedPayrollBranch === 'الكل' || employee.branch === selectedPayrollBranch).reduce((sum, employee) => sum + getAdjustmentTotals(employee).extra, 0))} ج.م</td>
                      <td>{formatNumber(employees.filter((employee) => selectedPayrollBranch === 'الكل' || employee.branch === selectedPayrollBranch).reduce((sum, employee) => sum + getAdvanceTotal(employee), 0))} ج.م</td>
                      <td>{formatNumber(employees.filter((employee) => selectedPayrollBranch === 'الكل' || employee.branch === selectedPayrollBranch).reduce((sum, employee) => sum + getAdjustmentTotals(employee).deduction, 0))} ج.م</td>
                      <td><strong>{formatNumber(employees.filter((employee) => selectedPayrollBranch === 'الكل' || employee.branch === selectedPayrollBranch).reduce((sum, employee) => sum + getPayrollNet(employee), 0))} ج.م</strong></td>
                      <td>{formatNumber(employees.filter((employee) => selectedPayrollBranch === 'الكل' || employee.branch === selectedPayrollBranch).reduce((sum, employee) => sum + getCarriedBalance(employee.id), 0))} ج.م</td>
                      <td>—</td>
                    </tr>
                  </tbody>
                </table>
              </section>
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

function EmployeeIdentity({ employee }: { employee: Employee }) {
  return (
    <div className="employee-identity">
      <div className="avatar">{employee.initials}</div>
      <div><strong>{employee.name}</strong><span>{employee.department}</span></div>
    </div>
  )
}

function EmployeeRow({ employee, full = false, onEdit }: { employee: Employee; full?: boolean; onEdit?: (employee: Employee) => void }) {
  return (
    <div className={full ? `table-row full ${onEdit ? 'employee-row' : ''}` : 'table-row compact'}>
      <EmployeeIdentity employee={employee} />
      {full && <>
        <span>{employee.department}</span>
        <span>{employee.branch}</span>
        <span>{formatNumber(employee.salary)} ج.م</span>
        <StatusBadge status={employee.status} />
        <button className="more-button" title="تعديل بيانات الموظف" onClick={() => onEdit?.(employee)}>✎</button>
      </>}
    </div>
  )
}

function StatusBadge({ status }: { status: string }) {
  const tone = status === 'نشط' || status === 'مقبولة' || status === 'حاضر' ? 'green' : status === 'قيد الانتظار' || status === 'إجازة' ? 'orange' : 'red'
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

function LeaveRequest({ name, type, dates, status, full = false }: { name: string; type: string; dates: string; status: string; full?: boolean }) {
  return (
    <div className={full ? 'leave-request full' : 'leave-request'}>
      <div className="avatar">{name.slice(0, 2)}</div>
      <div className="leave-name"><strong>{name}</strong><span>{type}</span></div>
      <span className="leave-dates">{dates}</span>
      {full && <StatusBadge status={status} />}
      {status === 'قيد الانتظار' && <div className="leave-actions"><button title="رفض">×</button><button title="قبول">✓</button></div>}
    </div>
  )
}

export default App
