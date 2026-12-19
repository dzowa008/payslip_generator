import { useState } from 'react'
import { FileText, Eye, Sparkles } from 'lucide-react'
import { formatMoney, netSalaryOf, type Employee } from '../lib/supabase'
import { useTilt } from '../hooks/useTilt'

interface EmployeeCardProps {
  employee: Employee
  index: number
  onGenerate: (employee: Employee) => void
  onView: (employee: Employee) => void
  historyCount: number
}

export function EmployeeCard({ employee, index, onGenerate, onView, historyCount }: EmployeeCardProps) {
  const tilt = useTilt(8)
  const [generating, setGenerating] = useState(false)
  const net = netSalaryOf(employee)

  const handleGenerate = () => {
    setGenerating(true)
    onGenerate(employee)
    setTimeout(() => setGenerating(false), 900)
  }

  return (
    <div
      className="tilt-scene animate-fade-up"
      style={{ animationDelay: `${index * 90}ms` }}
    >
      <div
        ref={tilt.ref}
        onMouseMove={tilt.onMouseMove}
        onMouseLeave={tilt.onMouseLeave}
        className="tilt-card group relative rounded-2xl border border-slate-200/80 bg-white p-6 shadow-[0_10px_40px_-12px_rgba(21,42,84,0.15)] hover:shadow-[0_30px_60px_-15px_rgba(21,42,84,0.3)]"
      >
        <div className="tilt-inner">
          <div className="flex items-start justify-between">
            <div
              className="tilt-deep flex h-12 w-12 items-center justify-center rounded-xl bg-gradient-to-br from-brand-500 to-brand-800 font-display text-lg font-bold text-white shadow-lg shadow-brand-500/30"
            >
              {employee.name
                .split(' ')
                .map((part) => part[0])
                .slice(0, 2)
                .join('')}
            </div>
            {historyCount > 0 && (
              <span className="rounded-full bg-brand-50 px-3 py-1 text-xs font-semibold text-brand-700">
                {historyCount} payslip{historyCount > 1 ? 's' : ''}
              </span>
            )}
          </div>

          <h3 className="mt-4 font-display text-lg font-bold text-brand-950">{employee.name}</h3>
          <p className="font-mono text-xs text-slate-400">{employee.employee_id}</p>
          {employee.email && (
            <p className="mt-1 truncate text-xs text-slate-500">{employee.email}</p>
          )}

          <dl className="mt-5 space-y-2 rounded-xl bg-slate-50 p-4 text-sm">
            <div className="flex justify-between">
              <dt className="text-slate-500">Basic</dt>
              <dd className="font-mono font-semibold text-slate-800">${formatMoney(Number(employee.basic_salary))}</dd>
            </div>
            <div className="flex justify-between">
              <dt className="text-slate-500">Allowance</dt>
              <dd className="font-mono font-semibold text-emerald-600">+${formatMoney(Number(employee.allowance))}</dd>
            </div>
            <div className="flex justify-between">
              <dt className="text-slate-500">Deductions</dt>
              <dd className="font-mono font-semibold text-rose-600">-${formatMoney(Number(employee.deductions))}</dd>
            </div>
            <div className="flex justify-between border-t border-slate-200 pt-2">
              <dt className="font-semibold text-brand-900">Net Pay</dt>
              <dd className="font-mono font-bold text-brand-900">${formatMoney(net)}</dd>
            </div>
          </dl>

          <div className="mt-5 flex gap-2">
            <button
              onClick={handleGenerate}
              disabled={generating}
              className="flex flex-1 items-center justify-center gap-2 rounded-xl bg-gradient-to-r from-brand-600 to-brand-800 px-4 py-2.5 text-sm font-semibold text-white shadow-lg shadow-brand-600/25 transition-all duration-200 hover:-translate-y-0.5 hover:shadow-xl hover:shadow-brand-600/35 active:translate-y-0 disabled:opacity-70"
            >
              {generating ? (
                <>
                  <Sparkles size={16} className="animate-spin-slow" style={{ animationDuration: '1.2s' }} />
                  Generating…
                </>
              ) : (
                <>
                  <FileText size={16} />
                  Generate
                </>
              )}
            </button>
            <button
              onClick={() => onView(employee)}
              title="View payslip history"
              className="rounded-xl border border-slate-200 bg-white px-3 py-2.5 text-slate-500 transition-colors hover:border-brand-300 hover:text-brand-700"
            >
              <Eye size={16} />
            </button>
          </div>
        </div>
      </div>
    </div>
  )
}
