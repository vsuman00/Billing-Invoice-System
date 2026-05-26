Attribute VB_Name = "modCalculation"
Option Explicit

Public Function CalculateLineTotal(ByVal qty As Long, ByVal price As Currency) As Currency
    CalculateLineTotal = qty * price
End Function

Public Function CalculateTax(ByVal lineTotal As Currency, ByVal taxPercent As Double) As Currency
    CalculateTax = lineTotal * taxPercent / 100
End Function

Public Function CalculateDiscount(ByVal subTotal As Currency, ByVal discountPercent As Double) As Currency
    CalculateDiscount = subTotal * discountPercent / 100
End Function

Public Function CalculateGrandTotal(ByVal subTotal As Currency, ByVal taxAmount As Currency, ByVal discountAmount As Currency) As Currency
    CalculateGrandTotal = subTotal + taxAmount - discountAmount
End Function

