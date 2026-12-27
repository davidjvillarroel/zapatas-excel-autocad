Attribute VB_Name = "Módulo1"

Dim Columna_zapata As Range
Dim Columna_datos As Range
Dim Valor_Columna_zapata As String
Dim Valor_Columna_datos As String
'-----------------
'-----------------
'-----------------
Dim Range_LadoA As Range
Dim Range_LadoB As Range
Dim Range_Alturah As Range
'-----------------
Dim Range_Diametro_Acero1 As Range
Dim Range_Numero_Acero1 As Range
Dim Range_Separacion1 As Range
'-----------------
Dim Range_Diametro_Acero2 As Range
Dim Range_Numero_Acero2 As Range
Dim Range_Separacion2 As Range
'-----------------
Dim Range_Diametro_Acero3 As Range
Dim Range_Numero_Acero3 As Range
Dim Range_Separacion3 As Range
'-----------------
'-----------------
'-----------------
Dim LadoA As Double
Dim LadoB As Double
Dim Alturah As Double
'-----------------
Dim Diametro_Acero1 As Double
Dim Numero_Acero1 As Double
Dim Separacion1 As Double
'-----------------
Dim Diametro_Acero2 As Double
Dim Numero_Acero2 As Double
Dim Separacion2 As Double
'-----------------
Dim Diametro_Acero3 As Double
Dim Numero_Acero3 As Double
Dim Separacion3 As Double
Sub Celda_Inicial()
Set Columna_zapata = Sheets("Zapata aislada").Range("AL2")
Valor_Columna_zapata = Columna_zapata.Value

Set Columna_datos = Sheets("Datos").Range("a5")
Valor_Columna_datos = Columna_datos
End Sub
Sub Copiar_Resultados()
Celda_Inicial
Do Until Valor_Columna_datos = ""

    If Valor_Columna_datos = Valor_Columna_zapata Then
        Set Range_LadoA = Columna_datos.Offset(0, 7)
        Set Range_LadoB = Columna_datos.Offset(0, 8)
        Set Range_Alturah = Columna_datos.Offset(0, 9)
        LadoA = Sheets("zapata aislada").Range("i25")
        LadoB = Sheets("zapata aislada").Range("q25")
        Alturah = Sheets("zapata aislada").Range("w84")
        Range_LadoA.Value = LadoA
        Range_LadoB.Value = LadoB
        Range_Alturah.Value = Alturah
        '----------------------------------------------------
        Set Range_Diametro_Acero1 = Columna_datos.Offset(0, 10)
        Set Range_Numero_Acero1 = Columna_datos.Offset(0, 11)
        Set Range_Separacion1 = Columna_datos.Offset(0, 12)
        Diametro_Acero1 = Sheets("zapata aislada").Range("at15")
        Numero_Acero1 = Sheets("zapata aislada").Range("aw15")
        Separacion1 = Sheets("zapata aislada").Range("az15")
        Range_Diametro_Acero1.Value = Diametro_Acero1
        Range_Numero_Acero1.Value = Numero_Acero1
        Range_Separacion1.Value = Separacion1
        '----------------------------------------------------
        Set Range_Diametro_Acero2 = Columna_datos.Offset(0, 13)
        Set Range_Numero_Acero2 = Columna_datos.Offset(0, 14)
        Set Range_Separacion2 = Columna_datos.Offset(0, 15)
        Diametro_Acero2 = Sheets("zapata aislada").Range("at16")
        Numero_Acero2 = Sheets("zapata aislada").Range("aw16")
        Separacion2 = Sheets("zapata aislada").Range("az16")
        Range_Diametro_Acero2.Value = Diametro_Acero2
        Range_Numero_Acero2.Value = Numero_Acero2
        Range_Separacion2.Value = Separacion2
        '----------------------------------------------------
        Set Range_Diametro_Acero3 = Columna_datos.Offset(0, 16)
        Set Range_Numero_Acero3 = Columna_datos.Offset(0, 17)
        Set Range_Separacion3 = Columna_datos.Offset(0, 18)
        Diametro_Acero3 = Sheets("zapata aislada").Range("at17")
        Numero_Acero3 = Sheets("zapata aislada").Range("aw17")
        Separacion3 = Sheets("zapata aislada").Range("az17")
        Range_Diametro_Acero3.Value = Diametro_Acero3
        Range_Numero_Acero3.Value = Numero_Acero3
        Range_Separacion3.Value = Separacion3
        Exit Do
        Else
        Set Columna_datos = Columna_datos.Offset(1, 0)
        Valor_Columna_datos = Columna_datos.Value
     End If
Loop

End Sub
Sub Importar_Resultados()

Celda_Inicial

Do Until Valor_Columna_datos = ""

    If Valor_Columna_datos = Valor_Columna_zapata Then
        Set Range_Diametro_Acero1 = Columna_datos.Offset(0, 10)
        Set Range_Diametro_Acero2 = Columna_datos.Offset(0, 13)
        Set Range_Diametro_Acero3 = Columna_datos.Offset(0, 16)
        Sheets("zapata aislada").Range("at15").Value = Range_Diametro_Acero1
        Sheets("zapata aislada").Range("at16").Value = Range_Diametro_Acero2
        Sheets("zapata aislada").Range("at17").Value = Range_Diametro_Acero3
        Exit Do
        Else
        Set Columna_datos = Columna_datos.Offset(1, 0)
        Valor_Columna_datos = Columna_datos.Value
     End If
Loop

End Sub
