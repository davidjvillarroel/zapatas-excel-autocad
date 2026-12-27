Attribute VB_Name = "ThisDrawing"
Attribute VB_Base = "0{720DB9AF-D62C-4ED0-A377-429C22312852}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = True
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = True
Option Explicit
Dim ExcelApp As Object
Function ExcelConnect()
' This function connects excel with autocad

'On Error Resume Next
'Set excelapp = GetObject("C:\ruta\al\archivo\Calculos6.4.xlsx")
'Set excelapp = GetObject("C:\ruta\al\archivo\Calculos6.4.xlsx")
'Set excelapp = GetObject("C:\ruta\al\archivo\Calculos6.4.xlsx")
Set ExcelApp = GetObject("D:\Programa Fundaciones 1\Planillas Fundacion 1")

If Err Then
    Err.Clear
    Set ExcelApp = CreateObject("Excel.Application")
    ExcelApp.Visible = True
        If Err Then
        MsgBox Err.Description
        Exit Function
        End If
End If
'MsgBox "Now running " & excelapp.Name
End Function

Function ExcelClose() ' This function closes the connection between excel and Autocad
Set ExcelApp = Nothing
End Function

Function GetCellValue(row As Integer, column As Integer) As Double
' This function returns the value of a given cell in excel.
GetCellValue = ExcelApp.ActiveSheet.Cells(row, column).Value
End Function
Function GetCellValue2(row As Integer, column As Integer) As String
' This function returns the value of a given cell in excel.
GetCellValue2 = ExcelApp.ActiveSheet.Cells(row, column).Value
End Function

