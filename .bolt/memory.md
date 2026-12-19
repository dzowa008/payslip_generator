# Project memory

## Product intent & audience

- Web app ("Payslip Studio") that generates payslips for employees of a small business; used by the owner/admin, not self-service for employees.
- Core flow: select employee → pick month/year/company name → generate payslip → print or save as PDF.
- Payslip history persisted to a database; every issued payslip stays on record and can be reopened.
- Employees can be added via an "Add employee" button.

## Brand personality & voice

- Professional payroll tool with a polished, modern feel — trustworthy and clear rather than playful.
- UI copy should stay simple and task-focused; payslips themselves look like real payroll documents.

## Visual design & UX direction

- Aesthetic: clean, clear layout with 3D animation as the signature element.
- Hero dashboard uses a deep-blue 3D scene: floating gradient shapes, perspective grid.
- Stat cards and employee cards tilt in 3D on mouse move/hover (custom 3D tilt hook).
- Payslips styled like professional payroll paper with a shine effect.
- Print view outputs only the clean payslip sheet (no app chrome).

## Decisions, constraints & rationale

- Initial employee data was imported from the user's spreadsheet: 5 employees (Melanie Dzowa, Wayne Hardson, Vincent Mugondora, Decent Gwavava, Michel Bonde) with IDs, emails, basic salary, allowances, deductions.
- Database stores employees and payslip records (migration already in place).
- Month/year and company name are chosen globally at the top before generating, not per-payslip prompts.
- Employee cards show salary breakdown and a count of past payslips.

## Open questions & assumptions

- Currency, pay frequency, and tax/deduction rules were taken as-is from spreadsheet data — confirm whether tax calculations should be computed rather than passed through.
- Whether payslips need per-employee company names or one company at a time.
- Admin authentication not currently required; confirm if payroll data should be access-protected later.