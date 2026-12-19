import { useState } from 'react'
import { X, UserPlus } from 'lucide-react'
import { supabase, type Employee } from '../lib/supabase'

interface AddEmployeeModalProps {
  onClose: () => void
  onAdded: (employee: Employee) => void
}

const emptyForm = {
  name: '',
  employee_id: '',
  email: '',
  basic_salary: '',
  allowance: '',
  deductions: '',
}

export function AddEmployeeModal({ onClose, onAdded }: AddEmployeeModalProps) {
  const [form, setForm] = useState(emptyForm)
  const [saving, setSaving] = useState(false)
  const [error, setError] = useState<string | null>(null)

  const set = (key: keyof typeof emptyForm) => (e: React.ChangeEvent<HTMLInputElement>) =>
    setForm((prev) => ({ ...prev, [key]: e.target.value }))

  const handleSubmit = async (e: React.FormEvent) => {
    e.preventDefault()
    setError(null)
    if (!form.name.trim() || !form.employee_id.trim()) {
      setError('Employee name and ID are required.')
      return
    }
    setSaving(true)
    const { data, error: dbError } = await supabase
      .from('employees')
      .insert({
        name: form.name.trim(),
        employee_id: form.employee_id.trim(),
        email: form.email.trim(),
        basic_salary: Number(form.basic_salary) || 0,
        allowance: Number(form.allowance) || 0,
        deductions: Number(form.deductions) || 0,
      })
      .select()
      .single()
    setSaving(false)
    if (dbError || !data) {
      setError(
        dbError?.code === '23505'
          ? 'An employee with that ID already exists.'
          : 'Could not save the employee. Please try again.'
      )
      return
    }
    onAdded(data)
  }

  return (
    <div
      className="fixed inset-0 z-50 flex items-center justify-center bg-brand-950/60 p-4 backdrop-blur-sm"
      onClick={onClose}
    >
      <form
        onClick={(e) => e.stopPropagation()}
        onSubmit={handleSubmit}
        className="w-full max-w-lg rounded-2xl bg-white p-6 shadow-2xl animate-fade-up"
      >
        <div className="flex items-center justify-between">
          <h2 className="font-display text-lg font-bold text-brand-950">Add employee</h2>
          <button
            type="button"
            onClick={onClose}
            className="rounded-lg p-2 text-slate-400 hover:bg-slate-100 hover:text-slate-700"
          >
            <X size={18} />
          </button>
        </div>

        <div className="mt-5 grid grid-cols-1 gap-4 sm:grid-cols-2">
          <Field label="Full name" required value={form.name} onChange={set('name')} placeholder="Jane Chirwa" />
          <Field label="Employee ID" required value={form.employee_id} onChange={set('employee_id')} placeholder="63X123456789A12" />
          <div className="sm:col-span-2">
            <Field label="Email (optional)" type="email" value={form.email} onChange={set('email')} placeholder="jane@example.com" />
          </div>
          <Field label="Basic salary ($)" type="number" min="0" step="0.01" value={form.basic_salary} onChange={set('basic_salary')} placeholder="700" />
          <Field label="Allowance ($)" type="number" min="0" step="0.01" value={form.allowance} onChange={set('allowance')} placeholder="50" />
          <div className="sm:col-span-2">
            <Field label="Deductions ($)" type="number" min="0" step="0.01" value={form.deductions} onChange={set('deductions')} placeholder="100" />
          </div>
        </div>

        {error && (
          <p className="mt-4 rounded-lg bg-rose-50 px-4 py-2.5 text-sm font-medium text-rose-700">
            {error}
          </p>
        )}

        <button
          type="submit"
          disabled={saving}
          className="mt-6 flex w-full items-center justify-center gap-2 rounded-xl bg-gradient-to-r from-brand-600 to-brand-800 px-4 py-3 text-sm font-semibold text-white shadow-lg shadow-brand-600/25 transition-all hover:-translate-y-0.5 disabled:opacity-70"
        >
          <UserPlus size={16} />
          {saving ? 'Saving…' : 'Save employee'}
        </button>
      </form>
    </div>
  )
}

interface FieldProps {
  label: string
  value: string
  onChange: (e: React.ChangeEvent<HTMLInputElement>) => void
  placeholder?: string
  type?: string
  required?: boolean
  min?: string
  step?: string
}

function Field({ label, value, onChange, placeholder, type = 'text', required, min, step }: FieldProps) {
  return (
    <label className="block">
      <span className="mb-1.5 block text-xs font-semibold uppercase tracking-wider text-slate-400">
        {label}
        {required && <span className="text-rose-500"> *</span>}
      </span>
      <input
        type={type}
        value={value}
        onChange={onChange}
        placeholder={placeholder}
        required={required}
        min={min}
        step={step}
        className="w-full rounded-xl border border-slate-200 bg-white px-4 py-2.5 text-sm font-medium text-slate-800 outline-none transition-colors placeholder:text-slate-300 focus:border-brand-400 focus:ring-2 focus:ring-brand-100"
      />
    </label>
  )
}
