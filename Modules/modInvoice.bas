Attribute VB_Name = "modInvoice"
Option Explicit

Public Function GenerateInvoiceNo() As String
    Dim rs As ADODB.Recordset
    Dim nextNo As Long

    Set rs = OpenRecordset("SELECT MAX(InvoiceID) AS LastID FROM Invoices")
    If rs.EOF Or IsNull(rs!LastID) Then
        nextNo = 1
    Else
        nextNo = CLng(rs!LastID) + 1
    End If
    rs.Close

    GenerateInvoiceNo = "INV-" & Format$(Date, "yyyymmdd") & "-" & Format$(nextNo, "0000")
End Function

Public Sub PrintInvoice(ByVal invoiceID As Long)
    Dim rsInv As ADODB.Recordset
    Dim rsItems As ADODB.Recordset
    Dim y As Integer

    Set rsInv = OpenRecordset("SELECT I.*, C.CustomerName, C.Phone, C.Address FROM Invoices I INNER JOIN Customers C ON I.CustomerID = C.CustomerID WHERE I.InvoiceID=" & invoiceID)
    If rsInv.EOF Then
        MsgBox "Invoice not found.", vbExclamation
        Exit Sub
    End If

    Set rsItems = OpenRecordset("SELECT P.ProductName, II.Quantity, II.Price, II.TaxPercent, II.LineTotal FROM InvoiceItems II INNER JOIN Products P ON II.ProductID = P.ProductID WHERE II.InvoiceID=" & invoiceID)

    Printer.FontName = "Courier New"
    Printer.FontSize = 10
    Printer.Print "VB6 Billing Invoice System"
    Printer.Print String$(60, "-")
    Printer.Print "Invoice No: " & rsInv!InvoiceNo
    Printer.Print "Date      : " & Format$(rsInv!InvoiceDate, "dd-mmm-yyyy hh:nn")
    Printer.Print "Customer  : " & rsInv!CustomerName
    Printer.Print "Phone     : " & rsInv!Phone
    Printer.Print String$(60, "-")
    Printer.Print "Product"; Tab(25); "Qty"; Tab(32); "Price"; Tab(43); "Tax"; Tab(52); "Total"
    Printer.Print String$(60, "-")

    Do While Not rsItems.EOF
        Printer.Print Left$(rsItems!ProductName, 22); Tab(25); rsItems!Quantity; Tab(32); FormatCurrency(rsItems!Price); Tab(43); rsItems!TaxPercent & "%"; Tab(52); FormatCurrency(rsItems!LineTotal)
        rsItems.MoveNext
    Loop

    Printer.Print String$(60, "-")
    Printer.Print "Subtotal       : " & FormatCurrency(rsInv!SubTotal)
    Printer.Print "Tax Amount     : " & FormatCurrency(rsInv!TaxAmount)
    Printer.Print "Discount       : " & FormatCurrency(rsInv!DiscountAmount)
    Printer.Print "Grand Total    : " & FormatCurrency(rsInv!GrandTotal)
    Printer.Print String$(60, "-")
    Printer.Print "Thank you."
    Printer.EndDoc

    rsItems.Close
    rsInv.Close
End Sub

