import { createClient } from '@supabase/supabase-js'

const supabaseUrl = import.meta.env.VITE_SUPABASE_URL as string
const supabaseAnonKey = import.meta.env.VITE_SUPABASE_ANON_KEY as string

export const supabase = createClient(supabaseUrl, supabaseAnonKey)

export interface Employee {
  id: string
  employee_id: string
  name: string
  email: string
  basic_salary: number
  allowance: number
  deductions: number
  created_at: string
}

export interface PayslipRecord {
  id: string
  employee_fk: string
  employee_name: string
  employee_code: string
  period_month: number
  period_year: number
  basic_salary: number
  allowance: number
  deductions: number
  net_salary: number
  company_name: string
  notes: string
  created_at: string
}

export const MONTH_NAMES = [
  'January', 'February', 'March', 'April', 'May', 'June',
  'July', 'August', 'September', 'October', 'November', 'December',
]

export function formatMoney(value: number): string {
  return value.toLocaleString('en-US', {
    minimumFractionDigits: 2,
    maximumFractionDigits: 2,
  })
}

export function netSalaryOf(e: Pick<Employee, 'basic_salary' | 'allowance' | 'deductions'>): number {
  return Number(e.basic_salary) + Number(e.allowance) - Number(e.deductions)
}
