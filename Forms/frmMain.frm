VERSION 5.00
Begin VB.Form frmMain
   Caption         =   "Billing Invoice System"
   ClientHeight    =   4200
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   6000
   LinkTopic       =   "Form1"
   ScaleHeight     =   4200
   ScaleWidth      =   6000
   StartUpPosition =   2
   Begin VB.CommandButton cmdExit
      Caption         =   "Exit"
      Height          =   495
      Left            =   2160
      TabIndex        =   5
      Top             =   3240
      Width           =   1815
   End
   Begin VB.CommandButton cmdReports
      Caption         =   "Reports"
      Height          =   495
      Left            =   2160
      TabIndex        =   4
      Top             =   2640
      Width           =   1815
   End
   Begin VB.CommandButton cmdHistory
      Caption         =   "Invoice History"
      Height          =   495
      Left            =   2160
      TabIndex        =   3
      Top             =   2040
      Width           =   1815
   End
   Begin VB.CommandButton cmdInvoice
      Caption         =   "Create Invoice"
      Height          =   495
      Left            =   2160
      TabIndex        =   2
      Top             =   1440
      Width           =   1815
   End
   Begin VB.CommandButton cmdProducts
      Caption         =   "Products"
      Height          =   495
      Left            =   2160
      TabIndex        =   1
      Top             =   840
      Width           =   1815
   End
   Begin VB.CommandButton cmdCustomers
      Caption         =   "Customers"
      Height          =   495
      Left            =   2160
      TabIndex        =   0
      Top             =   240
      Width           =   1815
   End
End
Attribute VB_Name = "frmMain"
Option Explicit

Private Sub cmdCustomers_Click()
    frmCustomer.Show
End Sub

Private Sub cmdProducts_Click()
    frmProduct.Show
End Sub

Private Sub cmdInvoice_Click()
    frmInvoice.Show
End Sub

Private Sub cmdHistory_Click()
    frmInvoiceHistory.Show
End Sub

Private Sub cmdReports_Click()
    frmReports.Show
End Sub

Private Sub cmdExit_Click()
    CloseConnection
    End
End Sub

