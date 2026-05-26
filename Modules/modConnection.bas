Attribute VB_Name = "modConnection"
Option Explicit

Public Conn As ADODB.Connection

Public Sub OpenConnection()
    If Not Conn Is Nothing Then
        If Conn.State = adStateOpen Then Exit Sub
    End If

    Set Conn = New ADODB.Connection
    Conn.ConnectionString = "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=" & App.Path & "\BillingDB.mdb;Persist Security Info=False;"
    Conn.Open
End Sub

Public Sub CloseConnection()
    If Not Conn Is Nothing Then
        If Conn.State = adStateOpen Then Conn.Close
        Set Conn = Nothing
    End If
End Sub

Public Function OpenRecordset(ByVal sqlText As String) As ADODB.Recordset
    Dim rs As ADODB.Recordset

    OpenConnection
    Set rs = New ADODB.Recordset
    rs.Open sqlText, Conn, adOpenKeyset, adLockOptimistic
    Set OpenRecordset = rs
End Function

Public Function SqlText(ByVal value As String) As String
    SqlText = "'" & Replace(value, "'", "''") & "'"
End Function

Public Function SqlDate(ByVal value As Date) As String
    SqlDate = "#" & Format$(value, "mm/dd/yyyy hh:nn:ss") & "#"
End Function

