import { useState } from 'react'
import { X, Printer, Trash2, Clock } from 'lucide-react'
import { formatMoney, MONTH_NAMES, type PayslipRecord } from '../lib/supabase'
import { PayslipSheet } from './PayslipSheet'

interface PayslipModalProps {
  payslips: PayslipRecord[]
  initialId: string
  onClose: () => void
  onDelete: (id: string) => void
  canDelete?: boolean
}

export function PayslipModal({ payslips, initialId, onClose, onDelete, canDelete = false }: PayslipModalProps) {
  const [selectedId, setSelectedId] = useState(initialId)
  const [deleting, setDeleting] = useState(false)
  const payslip = payslips.find((p) => p.id === selectedId) ?? payslips[0]

  if (!payslip) return null

  const showSwitcher = payslips.length > 1

  const handleDelete = async () => {
    setDeleting(true)
    const remaining = payslips.filter((p) => p.id !== payslip.id)
    await onDelete(payslip.id)
    setDeleting(false)
    if (remaining.length === 0) {
      onClose()
    } else {
      setSelectedId(remaining[0].id)
    }
  }

  return (
    <div
      className="fixed inset-0 z-50 flex items-start justify-center overflow-y-auto bg-brand-950/60 p-4 backdrop-blur-sm no-print"
      onClick={onClose}
    >
      <div className="my-8 w-full max-w-2xl" onClick={(e) => e.stopPropagation()}>
        <div className="rounded-2xl bg-white shadow-2xl">
          <div className="flex items-center justify-between gap-3 border-b border-slate-100 px-6 py-4 no-print">
            <p className="truncate font-display text-sm font-semibold text-brand-900">
              {payslip.employee_name} — {MONTH_NAMES[payslip.period_month - 1]} {payslip.period_year}
            </p>
            <div className="flex shrink-0 items-center gap-2">
              {canDelete && (
                <button
                  onClick={handleDelete}
                  disabled={deleting}
                  className="rounded-lg p-2 text-slate-400 transition-colors hover:bg-rose-50 hover:text-rose-600 disabled:opacity-50"
                  title="Delete this payslip"
                >
                  <Trash2 size={16} />
                </button>
              )}
              <button
                onClick={() => window.print()}
                className="flex items-center gap-2 rounded-lg bg-brand-700 px-3 py-2 text-xs font-semibold text-white transition-colors hover:bg-brand-800"
              >
                <Printer size={14} />
                Print / Save PDF
              </button>
              <button
                onClick={onClose}
                className="rounded-lg p-2 text-slate-400 transition-colors hover:bg-slate-100 hover:text-slate-700"
              >
                <X size={18} />
              </button>
            </div>
          </div>

          {showSwitcher && (
            <div className="flex gap-2 overflow-x-auto border-b border-slate-100 px-6 py-3 no-print">
              {payslips.map((p) => {
                const active = p.id === selectedId
                return (
                  <button
                    key={p.id}
                    onClick={() => setSelectedId(p.id)}
                    className={`flex shrink-0 items-center gap-1.5 rounded-full px-3.5 py-1.5 text-xs font-semibold transition-all ${
                      active
                        ? 'bg-brand-700 text-white shadow-md shadow-brand-600/30'
                        : 'bg-slate-100 text-slate-600 hover:bg-brand-50 hover:text-brand-700'
                    }`}
                  >
                    <Clock size={12} />
                    {MONTH_NAMES[p.period_month - 1].slice(0, 3)} {p.period_year}
                    <span className={active ? 'text-brand-100' : 'text-emerald-600'}>
                      ${formatMoney(p.net_salary)}
                    </span>
                  </button>
                )
              })}
            </div>
          )}

          <div className="p-4 sm:p-6">
            <PayslipSheet payslip={payslip} />
          </div>
        </div>
      </div>
    </div>
  )
}

export function HistoryStrip({
  payslips,
  onOpen,
}: {
  payslips: PayslipRecord[]
  onOpen: (p: PayslipRecord) => void
}) {
  if (payslips.length === 0) return null
  return (
    <div className="mt-8 no-print">
      <h3 className="mb-3 font-display text-sm font-semibold uppercase tracking-wider text-slate-500">
        Recently generated
      </h3>
      <div className="flex flex-wrap gap-2">
        {payslips.map((p) => (
          <button
            key={p.id}
            onClick={() => onOpen(p)}
            className="group flex items-center gap-2 rounded-full border border-slate-200 bg-white px-4 py-2 text-sm transition-all hover:-translate-y-0.5 hover:border-brand-300 hover:shadow-md"
          >
            <span className="font-semibold text-brand-900">{p.employee_name}</span>
            <span className="text-slate-400">
              {MONTH_NAMES[p.period_month - 1].slice(0, 3)} {p.period_year}
            </span>
            <span className="font-mono text-xs text-emerald-600">${formatMoney(p.net_salary)}</span>
          </button>
        ))}
      </div>
    </div>
  )
}
