import { formatMoney, MONTH_NAMES, type PayslipRecord } from '../lib/supabase'

interface PayslipSheetProps {
  payslip: PayslipRecord
}

export function PayslipSheet({ payslip }: PayslipSheetProps) {
  const earnings = [
    { label: 'Basic Salary', value: payslip.basic_salary },
    { label: 'Allowances', value: payslip.allowance },
  ]
  const totalEarnings = payslip.basic_salary + payslip.allowance

  return (
    <div
      id="print-area"
      className="payslip-paper relative overflow-hidden rounded-2xl border border-slate-200 bg-white shadow-[0_25px_60px_-15px_rgba(21,42,84,0.25)] print:border-0 print:shadow-none"
    >
      <div className="payslip-shine absolute inset-0 rounded-2xl no-print" />
      <div className="h-2 w-full bg-gradient-to-r from-brand-600 via-sky-400 to-brand-800" />

      <div className="p-6 sm:p-10">
        <div className="flex flex-col items-start justify-between gap-4 border-b-2 border-brand-900/10 pb-6 sm:flex-row sm:items-center">
          <div>
            <h2 className="font-display text-2xl font-bold tracking-tight text-brand-950 sm:text-3xl">
              {payslip.company_name}
            </h2>
            <p className="mt-1 text-sm font-medium text-slate-500">
              Payslip for {MONTH_NAMES[payslip.period_month - 1]} {payslip.period_year}
            </p>
          </div>
          <div className="rounded-xl bg-brand-50 px-4 py-2 text-right">
            <p className="text-[11px] font-semibold uppercase tracking-wider text-brand-700">Net Pay</p>
            <p className="font-mono text-xl font-bold text-brand-900 sm:text-2xl">
              ${formatMoney(payslip.net_salary)}
            </p>
          </div>
        </div>

        <div className="grid grid-cols-1 gap-x-8 gap-y-1 py-6 sm:grid-cols-2">
          <Row label="Employee Name" value={payslip.employee_name} />
          <Row label="Employee ID" value={payslip.employee_code} mono />
          <Row
            label="Pay Period"
            value={`${MONTH_NAMES[payslip.period_month - 1]} ${payslip.period_year}`}
          />
          <Row label="Generated On" value={new Date(payslip.created_at).toLocaleDateString()} />
        </div>

        <div className="overflow-hidden rounded-xl border border-slate-200">
          <table className="w-full text-sm">
            <thead>
              <tr className="bg-brand-950 text-white">
                <th className="px-4 py-3 text-left font-semibold">Earnings</th>
                <th className="px-4 py-3 text-right font-semibold">Amount (USD)</th>
              </tr>
            </thead>
            <tbody>
              {earnings.map((line) => (
                <tr key={line.label} className="border-t border-slate-100">
                  <td className="px-4 py-3 font-medium text-slate-700">{line.label}</td>
                  <td className="px-4 py-3 text-right font-mono text-slate-900">
                    {formatMoney(Number(line.value))}
                  </td>
                </tr>
              ))}
              <tr className="border-t border-slate-100 bg-slate-50">
                <td className="px-4 py-3 font-semibold text-slate-700">Gross Earnings</td>
                <td className="px-4 py-3 text-right font-mono font-semibold text-slate-900">
                  {formatMoney(totalEarnings)}
                </td>
              </tr>
            </tbody>
            <tfoot>
              <tr className="bg-brand-50/70">
                <th className="px-4 py-2.5 text-left text-xs uppercase tracking-wide text-brand-800">
                  Deductions
                </th>
                <td className="px-4 py-2.5 text-right font-mono text-sm font-semibold text-rose-600">
                  -{formatMoney(payslip.deductions)}
                </td>
              </tr>
            </tfoot>
          </table>
        </div>

        <div className="mt-6 flex flex-col gap-3 rounded-xl bg-gradient-to-r from-brand-900 to-brand-700 p-5 text-white sm:flex-row sm:items-center sm:justify-between">
          <span className="text-sm font-semibold uppercase tracking-widest text-brand-100">
            Net Salary
          </span>
          <span className="font-mono text-3xl font-bold">${formatMoney(payslip.net_salary)}</span>
        </div>

        {payslip.notes ? (
          <p className="mt-4 rounded-lg bg-amber-50 px-4 py-3 text-sm text-amber-900">
            {payslip.notes}
          </p>
        ) : null}

        <div className="mt-8 flex items-end justify-between border-t border-dashed border-slate-300 pt-4">
          <p className="text-xs text-slate-400">
            This is a computer-generated payslip from Boss_smarta.zw and does not require a
            signature.
          </p>
          <div className="hidden w-40 border-t border-slate-400 pt-1 text-center text-xs text-slate-500 sm:block">
            Authorised
          </div>
        </div>
      </div>
    </div>
  )
}

function Row({ label, value, mono = false }: { label: string; value: string; mono?: boolean }) {
  return (
    <div className="flex items-baseline justify-between border-b border-dashed border-slate-200 py-2 sm:justify-start sm:gap-3">
      <span className="w-32 shrink-0 text-xs font-semibold uppercase tracking-wide text-slate-400">
        {label}
      </span>
      <span className={`text-sm font-semibold text-slate-800 ${mono ? 'font-mono' : ''}`}>
        {value}
      </span>
    </div>
  )
}
