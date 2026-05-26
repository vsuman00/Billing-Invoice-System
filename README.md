# VB6 Billing Invoice System

This is a Visual Basic 6.0 desktop project scaffold for a billing and invoice system.

## Features

- Admin login
- Customer management
- Product/service management
- Invoice creation
- Automatic subtotal, tax, discount, and grand total calculation
- Invoice history
- Invoice print helper
- Basic sales report queries

## Project Files

- `BillingInvoiceSystem.vbp` - VB6 project file
- `database/schema.sql` - MS Access table creation SQL
- `Modules/modConnection.bas` - ADO database connection
- `Modules/modInvoice.bas` - invoice number and print helpers
- `Modules/modCalculation.bas` - invoice calculation helpers
- `Forms/*.frm` - VB6 form source files
- `docs/FORM_IMPLEMENTATION_PLAN.md` - form-by-form build plan

## Setup In VB6

1. Open Microsoft Access and create `BillingDB.mdb` in this folder.
2. Run the SQL statements from `database/schema.sql`.
3. Open `BillingInvoiceSystem.vbp` in Visual Basic 6.0.
4. In VB6, enable this reference:
   - Microsoft ActiveX Data Objects 2.8 Library
5. Run the project.

Default login:

```text
Username: admin
Password: admin123
```

## Demo Flow

1. Login as admin.
2. Add customer.
3. Add product.
4. Create invoice.
5. Add product rows.
6. Save invoice.
7. Search invoice history.
8. Print invoice.

