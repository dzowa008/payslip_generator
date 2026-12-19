import { useCallback, useEffect, useMemo, useState } from 'react'
import { Wallet, ReceiptText, RefreshCw, Plus, Loader2, Inbox } from 'lucide-react'
import { supabase, netSalaryOf, type Employee, type PayslipRecord } from './lib/supabase'
import { Scene3DBackground } from './components/Scene3DBackground'
import { EmployeeCard } from './components/EmployeeCard'
import { PayslipModal, HistoryStrip } from './components/PayslipModal'
import { AddEmployeeModal } from './components/AddEmployeeModal'

const now = new Date()

export default function App() {
  const [employees, setEmployees] = useState<Employee[]>([])
  const [payslips, setPayslips] = useState<PayslipRecord[]>([])
  const [loading, setLoading] = useState(true)
  const [loadError, setLoadError] = useState<string | null>(null)
  const [month, setMonth] = useState(now.getMonth() + 1)
  const [year, setYear] = useState(now.getFullYear())
  const [companyName, setCompanyName] = useState('GWAVAVA ENTERPRISE')
  const [openPayslip, setOpenPayslip] = useState<PayslipRecord | null>(null)
  const [showAdd, setShowAdd] = useState(false)
  const [toast, setToast] = useState<string | null>(null)

  const loadData = useCallback(async () => {
    setLoading(true)
    setLoadError(null)
    const [empRes, payRes] = await Promise.all([
      supabase.from('employees').select('*').order('name'),
      supabase.from('payslips').select('*').order('created_at', { ascending: false }).limit(50),
    ])
    if (empRes.error || payRes.error) {
      setLoadError('Could not load your data. Please refresh the page.')
    } else {
      setEmployees(empRes.data ?? [])
      setPayslips(payRes.data ?? [])
    }
    setLoading(false)
  }, [])

  useEffect(() => {
    loadData()
  }, [loadData])

  const showToast = useCallback((message: string) => {
    setToast(message)
    setTimeout(() => setToast(null), 2600)
  }, [])

  const generatePayslip = useCallback(
    async (employee: Employee) => {
      const net = netSalaryOf(employee)
      const { data, error } = await supabase
        .from('payslips')
        .insert({
          employee_fk: employee.id,
          employee_name: employee.name,
          employee_code: employee.employee_id,
          period_month: month,
          period_year: year,
          basic_salary: employee.basic_salary,
          allowance: employee.allowance,
          deductions: employee.deductions,
          net_salary: net,
          company_name: companyName,
          notes: '',
        })
        .select()
        .single()
      if (error || !data) {
        showToast('Sorry, generating the payslip failed. Please try again.')
        return
      }
      setPayslips((prev) => [data, ...prev])
      setOpenPayslip(data)
      showToast(`Payslip created for ${employee.name}`)
    },
    [month, year, companyName, showToast]
  )

  const deletePayslip = useCallback(async (id: string) => {
    await supabase.from('payslips').delete().eq('id', id)
    setPayslips((prev) => prev.filter((p) => p.id !== id))
    setOpenPayslip(null)
  }, [])

  const historyCountFor = useCallback(
    (employeeId: string) =>
      payslips.filter((p) => p.employee_fk === employeeId).length,
    [payslips]
  )

  const payslipsForEmployee = useCallback(
    (employeeId: string) =>
      payslips
        .filter((p) => p.employee_fk === employeeId)
        .sort((a, b) =>
          b.period_year - a.period_year || b.period_month - a.period_month
        ),
    [payslips]
  )

  const totalNetPayroll = useMemo(
    () => employees.reduce((sum, e) => sum + netSalaryOf(e), 0),
    [employees]
  )

  return (
    <div className="min-h-screen">
      {/* Hero */}
      <header className="relative overflow-hidden bg-gradient-to-b from-brand-950 via-brand-900 to-brand-800 pb-24 pt-14 text-white">
        <Scene3DBackground />
        <div className="relative mx-auto max-w-6xl px-6">
          <div className="flex items-center gap-3">
            <div className="flex h-11 w-11 items-center justify-center rounded-2xl bg-white/10 shadow-inner backdrop-blur">
              <Wallet className="text-sky-300" size={22} />
            </div>
            <div>
              <p className="font-display text-lg font-bold leading-tight">Boss_smarta.zw</p>
              <p className="text-xs text-brand-200">Payslip Studio</p>
            </div>
          </div>

          <div className="mt-14 max-w-2xl animate-fade-up">
            <h1 className="font-display text-4xl font-extrabold leading-[1.15] tracking-tight sm:text-6xl">
              Beautiful payslips,
              <span className="block bg-gradient-to-r from-sky-300 to-cyan-200 bg-clip-text text-transparent">
                generated in seconds.
              </span>
            </h1>
            <p className="mt-5 text-lg leading-relaxed text-brand-100/90">
              Pick an employee, choose the month, and print a clean, professional payslip your
              team will actually enjoy receiving.
            </p>
          </div>

          {/* Floating 3D stat cards */}
          <div className="mt-14 grid grid-cols-1 gap-4 sm:grid-cols-3">
            <StatCard delay="0ms" label="Employees" value={String(employees.length)} />
            <StatCard delay="120ms" label="Payslips generated" value={String(payslips.length)} />
            <StatCard
              delay="240ms"
              label="Total net payroll"
              value={`$${totalNetPayroll.toLocaleString('en-US', { minimumFractionDigits: 2 })}`}
            />
          </div>
        </div>
        <div className="absolute bottom-0 left-0 right-0 h-16 bg-gradient-to-t from-[#f4f7fb] to-transparent" />
      </header>

      <main className="relative mx-auto max-w-6xl px-6 pb-24">
        {/* Controls */}
        <section className="-mt-14 rounded-3xl border border-slate-200/80 bg-white/90 p-6 shadow-[0_20px_50px_-20px_rgba(21,42,84,0.25)] backdrop-blur no-print">
          <div className="grid grid-cols-1 gap-4 md:grid-cols-[1.4fr_1fr_1fr_auto]">
            <label className="block">
              <span className="mb-1.5 block text-xs font-semibold uppercase tracking-wider text-slate-400">
                Company name on payslip
              </span>
              <input
                value={companyName}
                onChange={(e) => setCompanyName(e.target.value)}
                className="w-full rounded-xl border border-slate-200 bg-white px-4 py-2.5 text-sm font-medium text-slate-800 outline-none transition-colors focus:border-brand-400 focus:ring-2 focus:ring-brand-100"
              />
            </label>
            <label className="block">
              <span className="mb-1.5 block text-xs font-semibold uppercase tracking-wider text-slate-400">
                Month
              </span>
              <select
                value={month}
                onChange={(e) => setMonth(Number(e.target.value))}
                className="w-full rounded-xl border border-slate-200 bg-white px-4 py-2.5 text-sm font-medium text-slate-800 outline-none focus:border-brand-400"
              >
                {Array.from({ length: 12 }, (_, i) => (
                  <option key={i + 1} value={i + 1}>
                    {new Date(2000, i, 1).toLocaleString('en-US', { month: 'long' })}
                  </option>
                ))}
              </select>
            </label>
            <label className="block">
              <span className="mb-1.5 block text-xs font-semibold uppercase tracking-wider text-slate-400">
                Year
              </span>
              <select
                value={year}
                onChange={(e) => setYear(Number(e.target.value))}
                className="w-full rounded-xl border border-slate-200 bg-white px-4 py-2.5 text-sm font-medium text-slate-800 outline-none focus:border-brand-400"
              >
                {[now.getFullYear() - 1, now.getFullYear(), now.getFullYear() + 1].map((y) => (
                  <option key={y} value={y}>
                    {y}
                  </option>
                ))}
              </select>
            </label>
            <div className="flex items-end">
              <button
                onClick={() => setShowAdd(true)}
                className="flex w-full items-center justify-center gap-2 rounded-xl border-2 border-dashed border-brand-300 bg-brand-50/60 px-4 py-2.5 text-sm font-semibold text-brand-700 transition-all hover:border-brand-500 hover:bg-brand-100/60 md:w-auto"
              >
                <Plus size={16} />
                Add employee
              </button>
            </div>
          </div>
        </section>

        {/* Employee grid */}
        <section className="mt-10">
          {loading ? (
            <div className="flex items-center justify-center gap-3 py-24 text-slate-400">
              <Loader2 className="animate-spin" size={20} />
              <span className="text-sm font-medium">Loading your team…</span>
            </div>
          ) : loadError ? (
            <div className="mx-auto max-w-md rounded-2xl border border-rose-200 bg-rose-50 p-6 text-center">
              <p className="font-semibold text-rose-700">{loadError}</p>
              <button
                onClick={loadData}
                className="mx-auto mt-4 flex items-center gap-2 rounded-xl bg-rose-600 px-4 py-2 text-sm font-semibold text-white hover:bg-rose-700"
              >
                <RefreshCw size={15} />
                Try again
              </button>
            </div>
          ) : employees.length === 0 ? (
            <div className="mx-auto max-w-md rounded-2xl border border-slate-200 bg-white p-10 text-center">
              <Inbox className="mx-auto text-slate-300" size={40} />
              <p className="mt-4 font-display font-semibold text-slate-700">No employees yet</p>
              <p className="mt-1 text-sm text-slate-500">
                Add your first employee to start generating payslips.
              </p>
              <button
                onClick={() => setShowAdd(true)}
                className="mt-5 inline-flex items-center gap-2 rounded-xl bg-brand-700 px-4 py-2.5 text-sm font-semibold text-white hover:bg-brand-800"
              >
                <Plus size={16} />
                Add employee
              </button>
            </div>
          ) : (
            <>
              <div className="mb-5 flex items-center gap-2 text-sm font-medium text-slate-500">
                <ReceiptText size={16} className="text-brand-600" />
                Select an employee to generate a payslip for{' '}
                <strong className="text-slate-700">
                  {new Date(2000, month - 1, 1).toLocaleString('en-US', { month: 'long' })} {year}
                </strong>
              </div>
              <div className="grid grid-cols-1 gap-6 sm:grid-cols-2 lg:grid-cols-3">
                {employees.map((employee, i) => (
                  <EmployeeCard
                    key={employee.id}
                    employee={employee}
                    index={i}
                    onGenerate={generatePayslip}
                    onView={(e) => {
                      const history = payslipsForEmployee(e.id)
                      if (history.length > 0) {
                        setOpenPayslip(history[0])
                      } else {
                        showToast(
                          `No payslips for ${e.name} yet — press Generate to create one.`
                        )
                      }
                    }}
                    historyCount={historyCountFor(employee.id)}
                  />
                ))}
              </div>
            </>
          )}

          <HistoryStrip payslips={payslips.slice(0, 8)} onOpen={setOpenPayslip} />
        </section>
      </main>

      <footer className="border-t border-slate-200 bg-white py-8 text-center text-sm text-slate-400 no-print">
        Boss_smarta.zw · Payslip Studio — payslips are saved to your workspace automatically.
      </footer>

      {openPayslip && (
        <PayslipModal
          payslips={payslipsForEmployee(openPayslip.employee_fk)}
          initialId={openPayslip.id}
          onClose={() => setOpenPayslip(null)}
          onDelete={deletePayslip}
          canDelete
        />
      )}

      {showAdd && (
        <AddEmployeeModal
          onClose={() => setShowAdd(false)}
          onAdded={(employee) => {
            setEmployees((prev) => [...prev, employee].sort((a, b) => a.name.localeCompare(b.name)))
            setShowAdd(false)
            showToast(`${employee.name} added to your team`)
          }}
        />
      )}

      {toast && (
        <div className="fixed bottom-6 left-1/2 z-[60] -translate-x-1/2 rounded-full bg-brand-950 px-5 py-3 text-sm font-medium text-white shadow-2xl animate-fade-up no-print">
          {toast}
        </div>
      )}
    </div>
  )
}

function StatCard({ label, value, delay }: { label: string; value: string; delay: string }) {
  return (
    <div
      className="tilt-scene animate-fade-up"
      style={{ animationDelay: delay }}
    >
      <div
        className="tilt-card rounded-2xl border border-white/10 bg-white/10 p-5 backdrop-blur-md transition-colors hover:bg-white/15"
        onMouseMove={(e) => {
          const el = e.currentTarget
          const rect = el.getBoundingClientRect()
          const x = (e.clientX - rect.left) / rect.width - 0.5
          const y = (e.clientY - rect.top) / rect.height - 0.5
          el.style.transform = `rotateY(${x * 14}deg) rotateX(${-y * 14}deg)`
        }}
        onMouseLeave={(e) => {
          e.currentTarget.style.transform = 'rotateY(0deg) rotateX(0deg)'
        }}
      >
        <div className="tilt-inner">
          <p className="text-xs font-semibold uppercase tracking-wider text-brand-200">{label}</p>
          <p className="tilt-deep mt-1 font-mono text-2xl font-bold text-white">{value}</p>
        </div>
      </div>
    </div>
  )
}
