VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} UserForm1 
   Caption         =   "Zapatas Aisladas"
   ClientHeight    =   3015
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   4560
   OleObjectBlob   =   "Zapata aislada SN1.frx":0000
   StartUpPosition =   1  'Centrar en propietario
End
Attribute VB_Name = "UserForm1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim i As Integer
'//Listas para guardar valores y usarlos en todos los calculos
    '//Dimensiones y aceros de zapatas
Dim VDimensionesZapata As ArrayList 'Dimensiones lado A lado B y altura h
Dim VAcerosZapDiam As ArrayList 'Diametros de As1 As2 y As3
Dim VAcerosZapCant As ArrayList 'Cantidades de As1 As2 y As3
    '//Dimensiones y aceros de columna
Dim VDimensionesColumna As ArrayList 'Dimensiones de la columna
Dim VAcerosColDiam As ArrayList 'Diametros de aceros de columna
Dim VAcerosColCant As ArrayList 'Cantidad de aceros de columna
Dim VEstribSeparac As ArrayList 'Separacion y diametro de estribos
    '//Lista de Recubrimiento y Sobreancho de columma
Dim VRecSob As ArrayList


Option Explicit
Dim ExcelApp As Object
Function ExcelConnect()
' This function connects excel with autocad

'On Error Resume Next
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
Set rango = ExcelApp.Worksheets("VBA Zapata Aislada").Range("B4:B14")

For Each celda In rango

    ComboBox1.AddItem celda.Value
Next celda

End Sub
Private Sub CommandButton1_Click()
PuntoInsertar
End Sub
Private Sub CommandButton2_Click()
Datos_Matriz
Constantes
End Sub
Sub PuntoInsertar()
Dim PuntoInicial As Variant
UserForm1.Hide
PuntoInicial = ThisDrawing.Utility.GetPoint(, "Seleccionar Punto")
UserForm1.show

MsgBox PuntoInicial(0) & "," & PuntoInicial(1) & "," & PuntoInicial(2)
End Sub

Public Sub Datos_Matriz()

ExcelConnect

Dim DimensionesZapata(1 To 3) As Range
Dim AcerosZapata(1 To 3, 1 To 2) As Range

Dim DimensionesColumna(1 To 2) As Range
Dim AcerosColumna(1 To 4, 1 To 2) As Range
Dim RecSob(1 To 2) As Range  'recubrimiento y sobreancho de columnas

'//Designando valores a los vectores

Set DimensionesZapata(1) = ExcelApp.Worksheets("VBA Zapata Aislada").Range("e5") 'Lado mayor A
Set DimensionesZapata(2) = ExcelApp.Worksheets("VBA Zapata Aislada").Range("f5") 'Lado menor B
Set DimensionesZapata(3) = ExcelApp.Worksheets("VBA Zapata Aislada").Range("g5") 'Altura h

Set AcerosZapata(1, 1) = ExcelApp.Worksheets("VBA Zapata Aislada").Range("i5") 'Acero As1
Set AcerosZapata(1, 2) = ExcelApp.Worksheets("VBA Zapata Aislada").Range("h5") 'Cantidad N
Set AcerosZapata(2, 1) = ExcelApp.Worksheets("VBA Zapata Aislada").Range("k5") 'Acero As1
Set AcerosZapata(2, 2) = ExcelApp.Worksheets("VBA Zapata Aislada").Range("j5") 'Cantidad N
Set AcerosZapata(3, 1) = ExcelApp.Worksheets("VBA Zapata Aislada").Range("m5") 'Acero As1
Set AcerosZapata(3, 2) = ExcelApp.Worksheets("VBA Zapata Aislada").Range("l5") 'Cantidad N

Set DimensionesColumna(1) = ExcelApp.Worksheets("VBA Zapata Aislada").Range("p5") 'Lado mayor a
Set DimensionesColumna(2) = ExcelApp.Worksheets("VBA Zapata Aislada").Range("q5") 'Lado mayor b

Set AcerosColumna(1, 1) = ExcelApp.Worksheets("VBA Zapata Aislada").Range("r5") 'Separacion S
Set AcerosColumna(1, 2) = ExcelApp.Worksheets("VBA Zapata Aislada").Range("s5") 'Diametro Estribo
Set AcerosColumna(2, 1) = ExcelApp.Worksheets("VBA Zapata Aislada").Range("t5") 'Cantidad Esquina
Set AcerosColumna(2, 2) = ExcelApp.Worksheets("VBA Zapata Aislada").Range("u5") 'Diametro Esquina
Set AcerosColumna(3, 1) = ExcelApp.Worksheets("VBA Zapata Aislada").Range("v5") 'Cantidad lado a
Set AcerosColumna(3, 2) = ExcelApp.Worksheets("VBA Zapata Aislada").Range("w5") 'Diamtro lado a
Set AcerosColumna(4, 1) = ExcelApp.Worksheets("VBA Zapata Aislada").Range("x5") 'Cantidad lado b
Set AcerosColumna(4, 2) = ExcelApp.Worksheets("VBA Zapata Aislada").Range("y5") 'Diamtro lado b

Set RecSob(1) = ExcelApp.Worksheets("VBA Zapata Aislada").Range("z5") 'Recubrimiento de columna
Set RecSob(2) = ExcelApp.Worksheets("VBA Zapata Aislada").Range("aa5") 'Sobreancho de columna

    '//Dimensiones y aceros de zapatas
Set VDimensionesZapata = New ArrayList
Set VAcerosZapDiam = New ArrayList
Set VAcerosZapCant = New ArrayList
    '//Dimensiones y aceros de columna
Set VDimensionesColumna = New ArrayList
Set VAcerosColDiam = New ArrayList
Set VAcerosColCant = New ArrayList
Set VEstribSeparac = New ArrayList
    '//Lista de Recubrimiento y Sobreancho de columma
Set VRecSob = New ArrayList

'//Llenado de listas

For i = 1 To 2
    VRecSob.Add RecSob(i) 'Llenando lista de Recubrimiento y sobreancho
    VDimensionesColumna.Add DimensionesColumna(i) 'Llenando lista de dimensiones de Columna
    VEstribSeparac.Add AcerosColumna(1, i) 'Llenado de separacion y diametro de estribo
Next
For i = 1 To 3
    VDimensionesZapata.Add DimensionesZapata(i) 'Llenando lista de dimensiones de Zapata
    VAcerosZapDiam.Add AcerosZapata(i, 1) 'Llenando lista de diametro de acero de zapatas
    VAcerosZapCant.Add AcerosZapata(i, 2) 'Llenando lista de Cantidad de acero de zapatas
    VAcerosColDiam.Add AcerosColumna(i + 1, 2) 'Llenando lista diametro acero columna
    VAcerosColCant.Add AcerosColumna(i + 1, 1) 'Llenado lista cantidad de acero columna
Next

End Sub
Sub Constantes()

'Vista en planta
Dim Cte1 As Double 'Sobre Ancho de la columna
Dim Cte2 As Double 'Altura de la columna en el dibujo en corte

'Aceros Columna en elevacion
Dim rec_Zapata As Double
Dim rec_VistaPlanta As Double 'Se usa para dibujar la vista en planta de los estribos
Dim rec_Elevacion As Double 'Se usa para dibujar las vista en elevacion de los estribos

Cte1 = VRecSob(1)

If VAcerosColDiam(0) > VAcerosColDiam(1) And VAcerosColDiam(0) > VAcerosColDiam(2) Then

    Cte2 = VAcerosColDiam(0) * 35 / 10
ElseIf VAcerosColDiam(1) > VAcerosColDiam(0) And VAcerosColDiam(1) > VAcerosColDiam(2) Then

    Cte2 = VAcerosColDiam(1) * 35 / 10
ElseIf VAcerosColDiam(2) > VAcerosColDiam(1) And VAcerosColDiam(2) > VAcerosColDiam(0) Then

    Cte2 = VAcerosColDiam(2) * 35 / 10
Else
Cte2 = 15
End If

MsgBox VAcerosColDiam(0) & "," & VAcerosColDiam(1) & "," & VAcerosColDiam(2) & "," & Cte2


End Sub
Sub CalculoPuntosA()

'ELEVACION A

Dim Centro_A(1, 1, 1 To 3) As Double
Dim Elevacion_A(1 To 12, 1, 1 To 3) As Double
Dim E_AceroAs1_A(1 To 6, 1, 1 To 3) As Double
Dim E_CentrosAs1_A(1 To 2, 1, 1 To 3) As Double
Dim E_PuntoAceroAs2_A(1, 1, 1) As Double
Dim E_PuntoAceroAs3_A(1, 1, 1) As Double
Dim E_AceroColumna_A(1 To 10, 1, 1 To 3) As Double
Dim E_CentrosColumna_A(1 To 2, 1, 1 To 3) As Double
Dim E_Estribos_A(1 To 4, 1, 1 To 3) As Double

    'Columna dibujada sobre la elevacion
Dim Centro3_A(1, 1, 1 To 3) As Double
Dim E_Columna_A(1 To 4, 1, 1 To 3) As Double
Dim E_Estribo_A(1 To 8, 1, 1 To 3) As Double
Dim E_Doblez_A(1 To 2, 1, 1 To 3) As Double
Dim E_CentrosEstribo_A(1 To 4, 1, 1 To 3) As Double

'+++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++

'VISTA EN PLANTA A
    'Borde y Aceros
Dim Centro2_A(1, 1, 1 To 3) As Double
Dim VistaPlanta_A(1 To 4, 1, 1 To 3) As Double
Dim VP_AceroAs1_A(1 To 2, 1, 1 To 3) As Double
Dim VP_AceroAs2_A(1 To 2, 1, 1 To 3) As Double
Dim VP_AceroAs3_A(1 To 4, 1, 1 To 3) As Double

    'Borde sobreancho de columna
Dim VP_SobreanchoColumna_A(1 To 4, 1, 1 To 3) As Double
    'Borde Columna y Aceros
Dim VP_Columna_A(1 To 4, 1, 1 To 3) As Double
Dim VP_Estribo_A(1 To 8, 1, 1 To 3) As Double
Dim VP_Doblez_A(1 To 2, 1, 1 To 3) As Double
Dim VP_CentrosEstribo_A(1 To 4, 1, 1 To 3) As Double

'-*-*-*-*-*-*-*-*-*-*-*-*-*-*-*-*-*-*-*-*-*-*-*-*-*-*-*-*-*-*-*-*-*-*-*-*-*-*-*-*-*-*-*-*-*-*-*-*-*-*-*-*-*-*-*-*-*-*-*-*-*-*-*-*-*-*-*-*-*-*-*-*-*-*-*-*-*-*-*-*-*-*




End Sub

Sub CalculosPuntosB()
'ELEVACION B

Dim Centro_B(1, 1, 1 To 3) As Double
Dim Elevacion_B(1 To 12, 1, 1 To 3) As Double
Dim E_AceroAs1_B(1 To 6, 1, 1 To 3) As Double
Dim E_CentrosAs1_B(1 To 2, 1, 1 To 3) As Double
Dim E_PuntoAceroAs2_B(1, 1, 1) As Double
Dim E_PuntoAceroAs3_B(1, 1, 1) As Double
Dim E_AceroColumna_B(1 To 10, 1, 1 To 3) As Double
Dim E_CentrosColumna_B(1 To 2, 1, 1 To 3) As Double
Dim E_Estribos_B(1 To 4, 1, 1 To 3) As Double

    'Columna dibujada sobre la elevacion
Dim Centro3_B(1, 1, 1 To 3) As Double
Dim E_Columna_B(1 To 4, 1, 1 To 3) As Double
Dim E_Estribo_B(1 To 8, 1, 1 To 3) As Double
Dim E_Doblez_B(1 To 2, 1, 1 To 3) As Double
Dim E_CentrosEstribo_B(1 To 4, 1, 1 To 3) As Double

'+++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++

'VISTA EN PLANTA B
    'Borde y Aceros
Dim Centro2_B(1, 1, 1 To 3) As Double
Dim VistaPlanta_B(1 To 4, 1, 1 To 3) As Double
Dim VP_AceroAs1_B(1 To 2, 1, 1 To 3) As Double
Dim VP_AceroAs2_B(1 To 2, 1, 1 To 3) As Double
Dim VP_AceroAs3_B(1 To 4, 1, 1 To 3) As Double

    'Borde sobreancho de columna
Dim VP_SobreanchoColumna_B(1 To 4, 1, 1 To 3) As Double
    'Borde Columna y Aceros
Dim VP_Columna_B(1 To 4, 1, 1 To 3) As Double
Dim VP_Estribo_B(1 To 8, 1, 1 To 3) As Double
Dim VP_Doblez_B(1 To 2, 1, 1 To 3) As Double
Dim VP_CentrosEstribo_B(1 To 4, 1, 1 To 3) As Double

'+/+/+/+/+/+/+/+/+/+/+/+/+/+/+/+/+/+/+/+/+/+/+/+/+/+/+/+/+/+/+/+/+/+/+/+/+/+/+/+/+/+/+/+/+/+/+/+/+/+/+/+/+/+/+/+/+/+/+/+/+/+/+/+/+/+/+/+/+/+/+/+/+/+/+/+/+/+/+/+/+/+/

End Sub

