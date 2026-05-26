# Form Implementation Plan

## frmLogin

Purpose: validate admin user and open dashboard.

Controls:

- `txtUsername`
- `txtPassword`
- `cmdLogin`
- `cmdExit`

Logic:

- On login, query `Users`.
- If valid, hide login and open `frmMain`.
- If invalid, show message.

## frmMain

Purpose: main navigation screen.

Controls:

- `cmdCustomers`
- `cmdProducts`
- `cmdInvoice`
- `cmdHistory`
- `cmdReports`
- `cmdExit`

Logic:

- Each button opens its matching form.

## frmCustomer

Purpose: add, edit, delete, and search customers.

Controls:

- Text boxes for name, phone, email, address
- Search box
- List/grid
- Add, update, delete, clear buttons

Logic:

- Load all customers on form load.
- Search by customer name or phone.
- Save customer with validation for required name.

## frmProduct

Purpose: manage products/services.

Controls:

- Text boxes for product name, price, tax percent, stock quantity
- Search box
- List/grid
- Add, update, delete, clear buttons

Logic:

- Validate price, tax, and stock.
- Save products to `Products`.
- Search by product name.

## frmInvoice

Purpose: create invoice.

Controls:

- Customer combo
- Product combo
- Quantity textbox
- Discount textbox
- Invoice grid/list
- Subtotal, tax, discount, grand total labels
- Add item, save invoice, print, clear buttons

Logic:

- Generate invoice number on load.
- Add selected products to invoice list.
- Recalculate totals after every item or discount change.
- Save one row to `Invoices`, then rows to `InvoiceItems`.
- Reduce product stock after save.

## frmInvoiceHistory

Purpose: search and reprint saved invoices.

Controls:

- Search textbox
- Date filters
- Invoice list/grid
- View details button
- Print button

Logic:

- Search by invoice number or customer name.
- Load invoice items for selected invoice.
- Call `PrintInvoice`.

## frmReports

Purpose: show simple sales totals.

Reports:

- Daily sales
- Monthly sales
- Product sales summary

Logic:

- Query `Invoices` and `InvoiceItems`.
- Show totals in labels or grid.

