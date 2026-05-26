VERSION 5.00
Begin VB.Form frmLogin
   Caption         =   "Login - Billing Invoice System"
   ClientHeight    =   3000
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   4800
   LinkTopic       =   "Form1"
   ScaleHeight     =   3000
   ScaleWidth      =   4800
   StartUpPosition =   2
   Begin VB.CommandButton cmdExit
      Caption         =   "Exit"
      Height          =   375
      Left            =   2520
      TabIndex        =   3
      Top             =   2160
      Width           =   1215
   End
   Begin VB.CommandButton cmdLogin
      Caption         =   "Login"
      Height          =   375
      Left            =   1080
      TabIndex        =   2
      Top             =   2160
      Width           =   1215
   End
   Begin VB.TextBox txtPassword
      Height          =   315
      IMEMode         =   3
      Left            =   1800
      PasswordChar    =   "*"
      TabIndex        =   1
      Top             =   1440
      Width           =   2055
   End
   Begin VB.TextBox txtUsername
      Height          =   315
      Left            =   1800
      TabIndex        =   0
      Top             =   900
      Width           =   2055
   End
   Begin VB.Label Label2
      Caption         =   "Password"
      Height          =   255
      Left            =   840
      TabIndex        =   5
      Top             =   1500
      Width           =   855
   End
   Begin VB.Label Label1
      Caption         =   "Username"
      Height          =   255
      Left            =   840
      TabIndex        =   4
      Top             =   960
      Width           =   855
   End
End
Attribute VB_Name = "frmLogin"
Option Explicit

Private Sub Form_Load()
    txtUsername.Text = "admin"
    txtPassword.Text = "admin123"
End Sub

Private Sub cmdLogin_Click()
    Dim rs As ADODB.Recordset
    Dim sqlText As String

    If Trim$(txtUsername.Text) = "" Or Trim$(txtPassword.Text) = "" Then
        MsgBox "Enter username and password.", vbExclamation
        Exit Sub
    End If

    sqlText = "SELECT * FROM Users WHERE Username=" & SqlText(txtUsername.Text) & " AND UserPassword=" & SqlText(txtPassword.Text)
    Set rs = OpenRecordset(sqlText)

    If rs.EOF Then
        MsgBox "Invalid login.", vbCritical
    Else
        frmMain.Show
        Unload Me
    End If

    rs.Close
End Sub

Private Sub cmdExit_Click()
    CloseConnection
    End
End Sub
