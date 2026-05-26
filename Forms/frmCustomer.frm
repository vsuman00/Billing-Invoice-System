VERSION 5.00
Begin VB.Form frmCustomer
   Caption         =   "Customer Management"
   ClientHeight    =   6300
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   7800
   LinkTopic       =   "Form1"
   ScaleHeight     =   6300
   ScaleWidth      =   7800
   StartUpPosition =   2
   Begin VB.ListBox lstCustomers
      Height          =   2400
      Left            =   360
      TabIndex        =   8
      Top             =   3360
      Width           =   7080
   End
   Begin VB.TextBox txtSearch
      Height          =   315
      Left            =   1560
      TabIndex        =   7
      Top             =   2880
      Width           =   3000
   End
   Begin VB.CommandButton cmdSearch
      Caption         =   "Search"
      Height          =   375
      Left            =   4680
      TabIndex        =   6
      Top             =   2820
      Width           =   1000
   End
   Begin VB.CommandButton cmdClear
      Caption         =   "Clear"
      Height          =   375
      Left            =   5640
      TabIndex        =   5
      Top             =   2160
      Width           =   1000
   End
   Begin VB.CommandButton cmdDelete
      Caption         =   "Delete"
      Height          =   375
      Left            =   4560
      TabIndex        =   4
      Top             =   2160
      Width           =   1000
   End
   Begin VB.CommandButton cmdUpdate
      Caption         =   "Update"
      Height          =   375
      Left            =   3480
      TabIndex        =   3
      Top             =   2160
      Width           =   1000
   End
   Begin VB.CommandButton cmdAdd
      Caption         =   "Add"
      Height          =   375
      Left            =   2400
      TabIndex        =   2
      Top             =   2160
      Width           =   1000
   End
   Begin VB.TextBox txtAddress
      Height          =   675
      Left            =   1560
      MultiLine       =   -1
      TabIndex        =   1
      Top             =   1320
      Width           =   4800
   End
   Begin VB.TextBox txtEmail
      Height          =   315
      Left            =   1560
      TabIndex        =   0
      Top             =   960
      Width           =   3000
   End
   Begin VB.TextBox txtPhone
      Height          =   315
      Left            =   1560
      TabIndex        =   9
      Top             =   600
      Width           =   3000
   End
   Begin VB.TextBox txtName
      Height          =   315
      Left            =   1560
      TabIndex        =   10
      Top             =   240
      Width           =   3000
   End
   Begin VB.Label Label5
      Caption         =   "Search"
      Height          =   255
      Left            =   360
      Top             =   2940
      Width           =   1000
   End
   Begin VB.Label Label4
      Caption         =   "Address"
      Height          =   255
      Left            =   360
      Top             =   1380
      Width           =   1000
   End
   Begin VB.Label Label3
      Caption         =   "Email"
      Height          =   255
      Left            =   360
      Top             =   1020
      Width           =   1000
   End
   Begin VB.Label Label2
      Caption         =   "Phone"
      Height          =   255
      Left            =   360
      Top             =   660
      Width           =   1000
   End
   Begin VB.Label Label1
      Caption         =   "Name"
      Height          =   255
      Left            =   360
      Top             =   300
      Width           =   1000
   End
End
Attribute VB_Name = "frmCustomer"
Option Explicit

Private selectedID As Long

Private Sub Form_Load()
    LoadCustomers ""
End Sub

Private Sub LoadCustomers(ByVal keyword As String)
    Dim rs As ADODB.Recordset
    Dim sqlText As String

    lstCustomers.Clear
    sqlText = "SELECT * FROM Customers"
    If Trim$(keyword) <> "" Then
        sqlText = sqlText & " WHERE CustomerName LIKE '%" & Replace(keyword, "'", "''") & "%' OR Phone LIKE '%" & Replace(keyword, "'", "''") & "%'"
    End If
    sqlText = sqlText & " ORDER BY CustomerName"

    Set rs = OpenRecordset(sqlText)
    Do While Not rs.EOF
        lstCustomers.AddItem rs!CustomerID & " | " & rs!CustomerName & " | " & rs!Phone
        rs.MoveNext
    Loop
    rs.Close
End Sub

Private Sub cmdAdd_Click()
    If Trim$(txtName.Text) = "" Then
        MsgBox "Customer name is required.", vbExclamation
        Exit Sub
    End If

    OpenConnection
    Conn.Execute "INSERT INTO Customers (CustomerName, Phone, Email, Address) VALUES (" & SqlText(txtName.Text) & "," & SqlText(txtPhone.Text) & "," & SqlText(txtEmail.Text) & "," & SqlText(txtAddress.Text) & ")"
    ClearForm
    LoadCustomers ""
End Sub

Private Sub cmdUpdate_Click()
    If selectedID = 0 Then
        MsgBox "Select a customer first.", vbExclamation
        Exit Sub
    End If

    OpenConnection
    Conn.Execute "UPDATE Customers SET CustomerName=" & SqlText(txtName.Text) & ", Phone=" & SqlText(txtPhone.Text) & ", Email=" & SqlText(txtEmail.Text) & ", Address=" & SqlText(txtAddress.Text) & " WHERE CustomerID=" & selectedID
    ClearForm
    LoadCustomers ""
End Sub

Private Sub cmdDelete_Click()
    If selectedID = 0 Then
        MsgBox "Select a customer first.", vbExclamation
        Exit Sub
    End If
    If MsgBox("Delete selected customer?", vbQuestion + vbYesNo) = vbNo Then Exit Sub

    OpenConnection
    Conn.Execute "DELETE FROM Customers WHERE CustomerID=" & selectedID
    ClearForm
    LoadCustomers ""
End Sub

Private Sub cmdSearch_Click()
    LoadCustomers txtSearch.Text
End Sub

Private Sub cmdClear_Click()
    ClearForm
    LoadCustomers ""
End Sub

Private Sub lstCustomers_Click()
    Dim parts() As String
    Dim rs As ADODB.Recordset

    If lstCustomers.ListIndex < 0 Then Exit Sub
    parts = Split(lstCustomers.List(lstCustomers.ListIndex), " | ")
    selectedID = CLng(parts(0))

    Set rs = OpenRecordset("SELECT * FROM Customers WHERE CustomerID=" & selectedID)
    If Not rs.EOF Then
        txtName.Text = rs!CustomerName & ""
        txtPhone.Text = rs!Phone & ""
        txtEmail.Text = rs!Email & ""
        txtAddress.Text = rs!Address & ""
    End If
    rs.Close
End Sub

Private Sub ClearForm()
    selectedID = 0
    txtName.Text = ""
    txtPhone.Text = ""
    txtEmail.Text = ""
    txtAddress.Text = ""
    txtSearch.Text = ""
End Sub

