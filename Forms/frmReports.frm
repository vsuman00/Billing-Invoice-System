VERSION 5.00
Begin VB.Form frmReports
   Caption         =   "Sales Reports"
   ClientHeight    =   4200
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   6400
   LinkTopic       =   "Form1"
   ScaleHeight     =   4200
   ScaleWidth      =   6400
   StartUpPosition =   2
   Begin VB.CommandButton cmdRefresh
      Caption         =   "Refresh"
      Height          =   375
      Left            =   2520
      TabIndex        =   0
      Top             =   3120
      Width           =   1200
   End
   Begin VB.Label lblMonthly
      Caption         =   "Monthly Sales: 0"
      Height          =   375
      Left            =   1200
      TabIndex        =   3
      Top             =   1920
      Width           =   4000
   End
   Begin VB.Label lblDaily
      Caption         =   "Today Sales: 0"
      Height          =   375
      Left            =   1200
      TabIndex        =   2
      Top             =   1320
      Width           =   4000
   End
   Begin VB.Label lblTotal
      Caption         =   "Total Sales: 0"
      Height          =   375
      Left            =   1200
      TabIndex        =   1
      Top             =   720
      Width           =   4000
   End
End
Attribute VB_Name = "frmReports"
Option Explicit

Private Sub Form_Load()
    LoadReport
End Sub

Private Sub cmdRefresh_Click()
    LoadReport
End Sub

Private Sub LoadReport()
    lblTotal.Caption = "Total Sales: " & FormatCurrency(ReadTotal("SELECT SUM(GrandTotal) AS Amount FROM Invoices"))
    lblDaily.Caption = "Today Sales: " & FormatCurrency(ReadTotal("SELECT SUM(GrandTotal) AS Amount FROM Invoices WHERE DateValue(InvoiceDate)=Date()"))
    lblMonthly.Caption = "Monthly Sales: " & FormatCurrency(ReadTotal("SELECT SUM(GrandTotal) AS Amount FROM Invoices WHERE Month(InvoiceDate)=Month(Date()) AND Year(InvoiceDate)=Year(Date())"))
End Sub

Private Function ReadTotal(ByVal sqlText As String) As Currency
    Dim rs As ADODB.Recordset
    Set rs = OpenRecordset(sqlText)
    If Not rs.EOF And Not IsNull(rs!Amount) Then
        ReadTotal = CCur(rs!Amount)
    End If
    rs.Close
End Function

