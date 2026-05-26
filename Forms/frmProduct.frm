VERSION 5.00
Begin VB.Form frmProduct
   Caption         =   "Product Management"
   ClientHeight    =   6000
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   7800
   LinkTopic       =   "Form1"
   ScaleHeight     =   6000
   ScaleWidth      =   7800
   StartUpPosition =   2
   Begin VB.ListBox lstProducts
      Height          =   2400
      Left            =   360
      TabIndex        =   12
      Top             =   3240
      Width           =   7080
   End
   Begin VB.TextBox txtSearch
      Height          =   315
      Left            =   1560
      TabIndex        =   11
      Top             =   2760
      Width           =   3000
   End
   Begin VB.CommandButton cmdSearch
      Caption         =   "Search"
      Height          =   375
      Left            =   4680
      TabIndex        =   10
      Top             =   2700
      Width           =   1000
   End
   Begin VB.CommandButton cmdClear
      Caption         =   "Clear"
      Height          =   375
      Left            =   5640
      TabIndex        =   9
      Top             =   2160
      Width           =   1000
   End
   Begin VB.CommandButton cmdDelete
      Caption         =   "Delete"
      Height          =   375
      Left            =   4560
      TabIndex        =   8
      Top             =   2160
      Width           =   1000
   End
   Begin VB.CommandButton cmdUpdate
      Caption         =   "Update"
      Height          =   375
      Left            =   3480
      TabIndex        =   7
      Top             =   2160
      Width           =   1000
   End
   Begin VB.CommandButton cmdAdd
      Caption         =   "Add"
      Height          =   375
      Left            =   2400
      TabIndex        =   6
      Top             =   2160
      Width           =   1000
   End
   Begin VB.TextBox txtStock
      Height          =   315
      Left            =   1560
      TabIndex        =   3
      Top             =   1320
      Width           =   3000
   End
   Begin VB.TextBox txtTax
      Height          =   315
      Left            =   1560
      TabIndex        =   2
      Top             =   960
      Width           =   3000
   End
   Begin VB.TextBox txtPrice
      Height          =   315
      Left            =   1560
      TabIndex        =   1
      Top             =   600
      Width           =   3000
   End
   Begin VB.TextBox txtProductName
      Height          =   315
      Left            =   1560
      TabIndex        =   0
      Top             =   240
      Width           =   3000
   End
   Begin VB.Label Label5
      Caption         =   "Search"
      Height          =   255
      Left            =   360
      Top             =   2820
      Width           =   1000
   End
   Begin VB.Label Label4
      Caption         =   "Stock Qty"
      Height          =   255
      Left            =   360
      Top             =   1380
      Width           =   1000
   End
   Begin VB.Label Label3
      Caption         =   "Tax %"
      Height          =   255
      Left            =   360
      Top             =   1020
      Width           =   1000
   End
   Begin VB.Label Label2
      Caption         =   "Price"
      Height          =   255
      Left            =   360
      Top             =   660
      Width           =   1000
   End
   Begin VB.Label Label1
      Caption         =   "Product"
      Height          =   255
      Left            =   360
      Top             =   300
      Width           =   1000
   End
End
Attribute VB_Name = "frmProduct"
Option Explicit

Private selectedID As Long

Private Sub Form_Load()
    LoadProducts ""
End Sub

Private Sub LoadProducts(ByVal keyword As String)
    Dim rs As ADODB.Recordset
    Dim sqlText As String

    lstProducts.Clear
    sqlText = "SELECT * FROM Products"
    If Trim$(keyword) <> "" Then
        sqlText = sqlText & " WHERE ProductName LIKE '%" & Replace(keyword, "'", "''") & "%'"
    End If
    sqlText = sqlText & " ORDER BY ProductName"

    Set rs = OpenRecordset(sqlText)
    Do While Not rs.EOF
        lstProducts.AddItem rs!ProductID & " | " & rs!ProductName & " | " & FormatCurrency(rs!Price) & " | Stock: " & rs!StockQty
        rs.MoveNext
    Loop
    rs.Close
End Sub

Private Function IsValidProduct() As Boolean
    If Trim$(txtProductName.Text) = "" Then
        MsgBox "Product name is required.", vbExclamation
        Exit Function
    End If
    If Not IsNumeric(txtPrice.Text) Or Not IsNumeric(txtTax.Text) Or Not IsNumeric(txtStock.Text) Then
        MsgBox "Price, tax, and stock must be numeric.", vbExclamation
        Exit Function
    End If
    IsValidProduct = True
End Function

Private Sub cmdAdd_Click()
    If Not IsValidProduct Then Exit Sub

    OpenConnection
    Conn.Execute "INSERT INTO Products (ProductName, Price, TaxPercent, StockQty) VALUES (" & SqlText(txtProductName.Text) & "," & CCur(txtPrice.Text) & "," & CDbl(txtTax.Text) & "," & CLng(txtStock.Text) & ")"
    ClearForm
    LoadProducts ""
End Sub

Private Sub cmdUpdate_Click()
    If selectedID = 0 Then
        MsgBox "Select a product first.", vbExclamation
        Exit Sub
    End If
    If Not IsValidProduct Then Exit Sub

    OpenConnection
    Conn.Execute "UPDATE Products SET ProductName=" & SqlText(txtProductName.Text) & ", Price=" & CCur(txtPrice.Text) & ", TaxPercent=" & CDbl(txtTax.Text) & ", StockQty=" & CLng(txtStock.Text) & " WHERE ProductID=" & selectedID
    ClearForm
    LoadProducts ""
End Sub

Private Sub cmdDelete_Click()
    If selectedID = 0 Then
        MsgBox "Select a product first.", vbExclamation
        Exit Sub
    End If
    If MsgBox("Delete selected product?", vbQuestion + vbYesNo) = vbNo Then Exit Sub

    OpenConnection
    Conn.Execute "DELETE FROM Products WHERE ProductID=" & selectedID
    ClearForm
    LoadProducts ""
End Sub

Private Sub cmdSearch_Click()
    LoadProducts txtSearch.Text
End Sub

Private Sub cmdClear_Click()
    ClearForm
    LoadProducts ""
End Sub

Private Sub lstProducts_Click()
    Dim parts() As String
    Dim rs As ADODB.Recordset

    If lstProducts.ListIndex < 0 Then Exit Sub
    parts = Split(lstProducts.List(lstProducts.ListIndex), " | ")
    selectedID = CLng(parts(0))

    Set rs = OpenRecordset("SELECT * FROM Products WHERE ProductID=" & selectedID)
    If Not rs.EOF Then
        txtProductName.Text = rs!ProductName & ""
        txtPrice.Text = rs!Price & ""
        txtTax.Text = rs!TaxPercent & ""
        txtStock.Text = rs!StockQty & ""
    End If
    rs.Close
End Sub

Private Sub ClearForm()
    selectedID = 0
    txtProductName.Text = ""
    txtPrice.Text = ""
    txtTax.Text = ""
    txtStock.Text = ""
    txtSearch.Text = ""
End Sub

