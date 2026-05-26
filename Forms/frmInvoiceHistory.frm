VERSION 5.00
Begin VB.Form frmInvoiceHistory
   Caption         =   "Invoice History"
   ClientHeight    =   6000
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   8200
   LinkTopic       =   "Form1"
   ScaleHeight     =   6000
   ScaleWidth      =   8200
   StartUpPosition =   2
   Begin VB.CommandButton cmdPrint
      Caption         =   "Print"
      Height          =   375
      Left            =   6840
      TabIndex        =   5
      Top             =   840
      Width           =   1000
   End
   Begin VB.CommandButton cmdSearch
      Caption         =   "Search"
      Height          =   375
      Left            =   4680
      TabIndex        =   4
      Top             =   240
      Width           =   1000
   End
   Begin VB.TextBox txtSearch
      Height          =   315
      Left            =   1440
      TabIndex        =   3
      Top             =   300
      Width           =   3000
   End
   Begin VB.ListBox lstItems
      Height          =   2100
      Left            =   360
      TabIndex        =   2
      Top             =   3480
      Width           =   7480
   End
   Begin VB.ListBox lstInvoices
      Height          =   2100
      Left            =   360
      TabIndex        =   1
      Top             =   960
      Width           =   6240
   End
   Begin VB.Label Label1
      Caption         =   "Search"
      Height          =   255
      Left            =   360
      TabIndex        =   0
      Top             =   360
      Width           =   1000
   End
End
Attribute VB_Name = "frmInvoiceHistory"
Option Explicit

Private selectedInvoiceID As Long

Private Sub Form_Load()
    LoadInvoices ""
End Sub

Private Sub cmdSearch_Click()
    LoadInvoices txtSearch.Text
End Sub

Private Sub LoadInvoices(ByVal keyword As String)
    Dim rs As ADODB.Recordset
    Dim sqlText As String

    selectedInvoiceID = 0
    lstInvoices.Clear
    lstItems.Clear

    sqlText = "SELECT I.InvoiceID, I.InvoiceNo, I.InvoiceDate, C.CustomerName, I.GrandTotal FROM Invoices I INNER JOIN Customers C ON I.CustomerID=C.CustomerID"
    If Trim$(keyword) <> "" Then
        sqlText = sqlText & " WHERE I.InvoiceNo LIKE '%" & Replace(keyword, "'", "''") & "%' OR C.CustomerName LIKE '%" & Replace(keyword, "'", "''") & "%'"
    End If
    sqlText = sqlText & " ORDER BY I.InvoiceID DESC"

    Set rs = OpenRecordset(sqlText)
    Do While Not rs.EOF
        lstInvoices.AddItem rs!InvoiceID & " | " & rs!InvoiceNo & " | " & Format$(rs!InvoiceDate, "dd-mmm-yyyy") & " | " & rs!CustomerName & " | " & FormatCurrency(rs!GrandTotal)
        rs.MoveNext
    Loop
    rs.Close
End Sub

Private Sub lstInvoices_Click()
    Dim parts() As String
    If lstInvoices.ListIndex < 0 Then Exit Sub

    parts = Split(lstInvoices.List(lstInvoices.ListIndex), " | ")
    selectedInvoiceID = CLng(parts(0))
    LoadInvoiceItems selectedInvoiceID
End Sub

Private Sub LoadInvoiceItems(ByVal invoiceID As Long)
    Dim rs As ADODB.Recordset
    lstItems.Clear

    Set rs = OpenRecordset("SELECT P.ProductName, II.Quantity, II.Price, II.TaxPercent, II.LineTotal FROM InvoiceItems II INNER JOIN Products P ON II.ProductID=P.ProductID WHERE II.InvoiceID=" & invoiceID)
    Do While Not rs.EOF
        lstItems.AddItem rs!ProductName & " | Qty: " & rs!Quantity & " | Price: " & FormatCurrency(rs!Price) & " | Tax: " & rs!TaxPercent & "% | Total: " & FormatCurrency(rs!LineTotal)
        rs.MoveNext
    Loop
    rs.Close
End Sub

Private Sub cmdPrint_Click()
    If selectedInvoiceID = 0 Then
        MsgBox "Select invoice first.", vbExclamation
        Exit Sub
    End If
    PrintInvoice selectedInvoiceID
End Sub

