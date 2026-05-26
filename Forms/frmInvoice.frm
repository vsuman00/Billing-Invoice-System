VERSION 5.00
Begin VB.Form frmInvoice
   Caption         =   "Create Invoice"
   ClientHeight    =   7200
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   9000
   LinkTopic       =   "Form1"
   ScaleHeight     =   7200
   ScaleWidth      =   9000
   StartUpPosition =   2
   Begin VB.CommandButton cmdClear
      Caption         =   "Clear"
      Height          =   375
      Left            =   6000
      TabIndex        =   20
      Top             =   6600
      Width           =   1200
   End
   Begin VB.CommandButton cmdPrint
      Caption         =   "Print Last"
      Height          =   375
      Left            =   4560
      TabIndex        =   19
      Top             =   6600
      Width           =   1200
   End
   Begin VB.CommandButton cmdSave
      Caption         =   "Save Invoice"
      Height          =   375
      Left            =   3000
      TabIndex        =   18
      Top             =   6600
      Width           =   1320
   End
   Begin VB.TextBox txtDiscount
      Height          =   315
      Left            =   7320
      TabIndex        =   17
      Text            =   "0"
      Top             =   4560
      Width           =   1000
   End
   Begin VB.Label lblGrandTotal
      Caption         =   "Grand Total: 0"
      Height          =   255
      Left            =   5880
      TabIndex        =   16
      Top             =   5880
      Width           =   2400
   End
   Begin VB.Label lblDiscount
      Caption         =   "Discount: 0"
      Height          =   255
      Left            =   5880
      TabIndex        =   15
      Top             =   5520
      Width           =   2400
   End
   Begin VB.Label lblTax
      Caption         =   "Tax: 0"
      Height          =   255
      Left            =   5880
      TabIndex        =   14
      Top             =   5160
      Width           =   2400
   End
   Begin VB.Label lblSubTotal
      Caption         =   "Subtotal: 0"
      Height          =   255
      Left            =   5880
      TabIndex        =   13
      Top             =   4800
      Width           =   2400
   End
   Begin VB.ListBox lstItems
      Height          =   3000
      Left            =   360
      TabIndex        =   12
      Top             =   3360
      Width           =   5160
   End
   Begin VB.CommandButton cmdAddItem
      Caption         =   "Add Item"
      Height          =   375
      Left            =   6000
      TabIndex        =   11
      Top             =   2760
      Width           =   1200
   End
   Begin VB.TextBox txtQty
      Height          =   315
      Left            =   1560
      TabIndex        =   10
      Text            =   "1"
      Top             =   2760
      Width           =   1000
   End
   Begin VB.ComboBox cboProduct
      Height          =   315
      Left            =   1560
      Style           =   2
      TabIndex        =   9
      Top             =   2160
      Width           =   3600
   End
   Begin VB.ComboBox cboCustomer
      Height          =   315
      Left            =   1560
      Style           =   2
      TabIndex        =   8
      Top             =   1560
      Width           =   3600
   End
   Begin VB.Label lblInvoiceDate
      Caption         =   "Date"
      Height          =   255
      Left            =   1560
      TabIndex        =   7
      Top             =   960
      Width           =   3000
   End
   Begin VB.Label lblInvoiceNo
      Caption         =   "Invoice No"
      Height          =   255
      Left            =   1560
      TabIndex        =   6
      Top             =   480
      Width           =   3000
   End
   Begin VB.Label Label6
      Caption         =   "Discount %"
      Height          =   255
      Left            =   5880
      TabIndex        =   5
      Top             =   4620
      Width           =   1200
   End
   Begin VB.Label Label5
      Caption         =   "Quantity"
      Height          =   255
      Left            =   360
      TabIndex        =   4
      Top             =   2820
      Width           =   1000
   End
   Begin VB.Label Label4
      Caption         =   "Product"
      Height          =   255
      Left            =   360
      TabIndex        =   3
      Top             =   2220
      Width           =   1000
   End
   Begin VB.Label Label3
      Caption         =   "Customer"
      Height          =   255
      Left            =   360
      TabIndex        =   2
      Top             =   1620
      Width           =   1000
   End
   Begin VB.Label Label2
      Caption         =   "Date"
      Height          =   255
      Left            =   360
      TabIndex        =   1
      Top             =   960
      Width           =   1000
   End
   Begin VB.Label Label1
      Caption         =   "Invoice No"
      Height          =   255
      Left            =   360
      TabIndex        =   0
      Top             =   480
      Width           =   1000
   End
End
Attribute VB_Name = "frmInvoice"
Option Explicit

Private itemProductIDs() As Long
Private itemQtys() As Long
Private itemPrices() As Currency
Private itemTaxes() As Double
Private itemLineTotals() As Currency
Private itemCount As Long
Private lastInvoiceID As Long

Private Sub Form_Load()
    ClearInvoice
End Sub

Private Sub LoadCustomers()
    Dim rs As ADODB.Recordset
    cboCustomer.Clear
    Set rs = OpenRecordset("SELECT CustomerID, CustomerName FROM Customers ORDER BY CustomerName")
    Do While Not rs.EOF
        cboCustomer.AddItem rs!CustomerID & " | " & rs!CustomerName
        rs.MoveNext
    Loop
    rs.Close
    If cboCustomer.ListCount > 0 Then cboCustomer.ListIndex = 0
End Sub

Private Sub LoadProducts()
    Dim rs As ADODB.Recordset
    cboProduct.Clear
    Set rs = OpenRecordset("SELECT ProductID, ProductName, Price, TaxPercent FROM Products ORDER BY ProductName")
    Do While Not rs.EOF
        cboProduct.AddItem rs!ProductID & " | " & rs!ProductName & " | " & rs!Price & " | " & rs!TaxPercent
        rs.MoveNext
    Loop
    rs.Close
    If cboProduct.ListCount > 0 Then cboProduct.ListIndex = 0
End Sub

Private Sub cmdAddItem_Click()
    Dim parts() As String
    Dim productID As Long
    Dim productName As String
    Dim price As Currency
    Dim taxPercent As Double
    Dim qty As Long
    Dim lineTotal As Currency

    If cboProduct.ListIndex < 0 Then
        MsgBox "Select product.", vbExclamation
        Exit Sub
    End If
    If Not IsNumeric(txtQty.Text) Or CLng(txtQty.Text) <= 0 Then
        MsgBox "Enter valid quantity.", vbExclamation
        Exit Sub
    End If

    parts = Split(cboProduct.Text, " | ")
    productID = CLng(parts(0))
    productName = parts(1)
    price = CCur(parts(2))
    taxPercent = CDbl(parts(3))
    qty = CLng(txtQty.Text)
    lineTotal = CalculateLineTotal(qty, price)

    itemCount = itemCount + 1
    ReDim Preserve itemProductIDs(1 To itemCount)
    ReDim Preserve itemQtys(1 To itemCount)
    ReDim Preserve itemPrices(1 To itemCount)
    ReDim Preserve itemTaxes(1 To itemCount)
    ReDim Preserve itemLineTotals(1 To itemCount)

    itemProductIDs(itemCount) = productID
    itemQtys(itemCount) = qty
    itemPrices(itemCount) = price
    itemTaxes(itemCount) = taxPercent
    itemLineTotals(itemCount) = lineTotal

    lstItems.AddItem productName & " | Qty: " & qty & " | Price: " & FormatCurrency(price) & " | Tax: " & taxPercent & "% | Total: " & FormatCurrency(lineTotal)
    RecalculateTotals
End Sub

Private Sub txtDiscount_Change()
    RecalculateTotals
End Sub

Private Sub RecalculateTotals()
    Dim i As Long
    Dim subTotal As Currency
    Dim taxAmount As Currency
    Dim discountAmount As Currency
    Dim discountPercent As Double
    Dim grandTotal As Currency

    For i = 1 To itemCount
        subTotal = subTotal + itemLineTotals(i)
        taxAmount = taxAmount + CalculateTax(itemLineTotals(i), itemTaxes(i))
    Next i

    If IsNumeric(txtDiscount.Text) Then discountPercent = CDbl(txtDiscount.Text)
    discountAmount = CalculateDiscount(subTotal, discountPercent)
    grandTotal = CalculateGrandTotal(subTotal, taxAmount, discountAmount)

    lblSubTotal.Caption = "Subtotal: " & FormatCurrency(subTotal)
    lblTax.Caption = "Tax: " & FormatCurrency(taxAmount)
    lblDiscount.Caption = "Discount: " & FormatCurrency(discountAmount)
    lblGrandTotal.Caption = "Grand Total: " & FormatCurrency(grandTotal)
End Sub

Private Sub cmdSave_Click()
    Dim rs As ADODB.Recordset
    Dim i As Long
    Dim customerParts() As String
    Dim customerID As Long
    Dim subTotal As Currency
    Dim taxAmount As Currency
    Dim discountAmount As Currency
    Dim grandTotal As Currency
    Dim discountPercent As Double

    If cboCustomer.ListIndex < 0 Then
        MsgBox "Select customer.", vbExclamation
        Exit Sub
    End If
    If itemCount = 0 Then
        MsgBox "Add at least one item.", vbExclamation
        Exit Sub
    End If

    customerParts = Split(cboCustomer.Text, " | ")
    customerID = CLng(customerParts(0))

    For i = 1 To itemCount
        subTotal = subTotal + itemLineTotals(i)
        taxAmount = taxAmount + CalculateTax(itemLineTotals(i), itemTaxes(i))
    Next i
    If IsNumeric(txtDiscount.Text) Then discountPercent = CDbl(txtDiscount.Text)
    discountAmount = CalculateDiscount(subTotal, discountPercent)
    grandTotal = CalculateGrandTotal(subTotal, taxAmount, discountAmount)

    OpenConnection
    Conn.Execute "INSERT INTO Invoices (InvoiceNo, CustomerID, InvoiceDate, SubTotal, TaxAmount, DiscountAmount, GrandTotal) VALUES (" & SqlText(lblInvoiceNo.Caption) & "," & customerID & "," & SqlDate(Now) & "," & subTotal & "," & taxAmount & "," & discountAmount & "," & grandTotal & ")"

    Set rs = OpenRecordset("SELECT MAX(InvoiceID) AS NewID FROM Invoices")
    lastInvoiceID = CLng(rs!NewID)
    rs.Close

    For i = 1 To itemCount
        Conn.Execute "INSERT INTO InvoiceItems (InvoiceID, ProductID, Quantity, Price, TaxPercent, LineTotal) VALUES (" & lastInvoiceID & "," & itemProductIDs(i) & "," & itemQtys(i) & "," & itemPrices(i) & "," & itemTaxes(i) & "," & itemLineTotals(i) & ")"
        Conn.Execute "UPDATE Products SET StockQty = StockQty - " & itemQtys(i) & " WHERE ProductID=" & itemProductIDs(i)
    Next i

    MsgBox "Invoice saved successfully.", vbInformation
End Sub

Private Sub cmdPrint_Click()
    If lastInvoiceID = 0 Then
        MsgBox "Save an invoice first.", vbExclamation
        Exit Sub
    End If
    PrintInvoice lastInvoiceID
End Sub

Private Sub cmdClear_Click()
    ClearInvoice
End Sub

Private Sub ClearInvoice()
    itemCount = 0
    lastInvoiceID = 0
    Erase itemProductIDs
    Erase itemQtys
    Erase itemPrices
    Erase itemTaxes
    Erase itemLineTotals
    lstItems.Clear
    txtQty.Text = "1"
    txtDiscount.Text = "0"
    lblInvoiceNo.Caption = GenerateInvoiceNo()
    lblInvoiceDate.Caption = Format$(Now, "dd-mmm-yyyy hh:nn")
    LoadCustomers
    LoadProducts
    RecalculateTotals
End Sub

