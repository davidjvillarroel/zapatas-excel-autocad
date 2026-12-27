Attribute VB_Name = "UserForm1"
Attribute VB_Base = "0{94646C4C-5CDC-4AD9-B43F-BCFCA4964345}{F039B074-09A6-4E72-AB20-0921A78E5EA7}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False
Option Explicit
Dim ExcelApp As Object
Function ExcelConnect()
' This function connects excel with autocad

Set ExcelApp = GetObject("C:\ruta\al\archivo\Planillas Fundacion 1.xlsm")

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

Private Sub UserForm_Initialize()

ExcelConnect

Dim rango, celda As Range

Set rango = ExcelApp.Worksheets("VBA Zapata aislada").Range("B4:B53")

For Each celda In rango
    ComboBox1.AddItem celda.Value
Next celda
End Sub

Private Sub ComboBox1_Change()

End Sub

Private Sub UserForm_Click()

End Sub

