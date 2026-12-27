VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "ThisDrawing"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = True
Dim CellAs3 As Integer

'CorteA_transversal()
'Altura textoejes
Dim AltextEje As Integer


' Declaración de las variables
Dim Punto1(0 To 2) As Double
Dim Punto2(0 To 2) As Double
Dim Punto3(0 To 2) As Double
Dim Punto4(0 To 2) As Double
Dim Punto5(0 To 2) As Double
Dim Punto6(0 To 2) As Double
Dim Punto7(0 To 2) As Double
Dim Punto8(0 To 2) As Double
Dim Punto9(0 To 2) As Double
Dim Punto10(0 To 2) As Double
Dim Punto11(0 To 2) As Double
Dim Punto12(0 To 2) As Double

'Declaracion simbolo de corte
Dim Punto1_Sc(0 To 2) As Double
Dim Punto2_Sc(0 To 2) As Double
Dim Punto3_Sc(0 To 2) As Double
Dim Punto4_Sc(0 To 2) As Double
Dim Punto5_Sc(0 To 2) As Double
Dim Punto6_Sc(0 To 2) As Double
Dim Punto7_Sc(0 To 2) As Double
Dim Punto8_Sc(0 To 2) As Double

'Declaracion puntos ejes
Dim PuntoEje1(0 To 2) As Double
Dim PuntoEje2(0 To 2) As Double

' Declaracion de distancias de las acotaciones
Dim PuntoA1(0 To 2) As Double
Dim PuntoA2(0 To 2) As Double
Dim PuntoA3(0 To 2) As Double
Dim PuntoA4(0 To 2) As Double
Dim PuntoA5(0 To 2) As Double
Dim PuntoA6(0 To 2) As Double
Dim PuntoA7(0 To 2) As Double
Dim PuntoA8(0 To 2) As Double

'declaraciones de puntos falsos para acotaciones
Dim Falso1_1(0 To 2) As Double
Dim Falso1_2(0 To 2) As Double
Dim Falso1_5(0 To 2) As Double
Dim Falso1_7(0 To 2) As Double
Dim Falso1_8(0 To 2) As Double
Dim Falso1_10(0 To 2) As Double
Dim Falso2_10(0 To 2) As Double
Dim Falso1_12(0 To 2) As Double
Dim Falso3_10(0 To 2) As Double
Dim Falso2_12(0 To 2) As Double
Dim Falso1_11(0 To 2) As Double
Dim Falso2_1(0 To 2) As Double

'declaracion variable altura de texto
Dim Altx As Double
'declaracion variable rotacion de texto
Dim Rotx As Double
'declaracion tamaño de flecha
Dim Flex As Double



'declaracion de lineas
Dim Linea1 As AcadLine
Dim Linea2 As AcadLine
Dim Linea3 As AcadLine
Dim Linea4 As AcadLine
Dim Linea5 As AcadLine
Dim Linea6 As AcadLine
Dim Linea7 As AcadLine
Dim Linea8 As AcadLine
Dim Linea9 As AcadLine
Dim Linea10 As AcadLine
Dim Linea11 As AcadLine
Dim Linea12 As AcadLine

'declaracion linea simbolo de corte
Dim Linea1_Sc As AcadLine
Dim Linea2_Sc As AcadLine
Dim Linea3_Sc As AcadLine
Dim Linea4_Sc As AcadLine
Dim Linea5_Sc As AcadLine

'declaracion linea eje
Dim LineaEje1 As AcadLine


'solido
'Dim AreaSolida As AcadSolid


'declaracion de acotaciones

Dim Acot1 As AcadDimRotated
Dim Acot2 As AcadDimRotated
Dim Acot3 As AcadDimRotated
Dim Acot4 As AcadDimRotated
Dim Acot5 As AcadDimRotated
Dim Acot6 As AcadDimRotated
Dim Acot7 As AcadDimRotated
Dim Acot8 As AcadDimRotated


'Capas
'Dim Capa_Acero As AcadLayer
Dim CapaAc As String
Dim CapaCotas As String
Dim CapaSombreado As String


'creacion de circulo para eje
Dim circulo1 As AcadCircle
Dim circulo2 As AcadCircle
Dim centro1(0 To 2) As Double
Dim centro2(0 To 2) As Double

'creacion de texto

Dim textocorteA1 As AcadText
Dim textocorteA2 As AcadText
Dim PuntoTexto1(0 To 2) As Double
Dim PuntoTexto2(0 To 2) As Double
Dim textoX As String
Dim textoY As String

'creacion de sombreado---------------------------------------------------------------------
Dim hatchObj As AcadHatch
  Dim patternName As String
  Dim PatternType As Long
  Dim bAssociativity As Boolean
  
  ' Create the outer boundary for the hatch. (a circle)
  Dim outerLoop(0 To 3) As AcadEntity
  Dim center(0 To 2) As Double
  Dim radius As Double


'#####################################
Dim Rot As Double
'Dibujo de acero de refuerzo longitudinal
'1)Dibujo lineas de acero
Dim PuntoAcero1(0 To 2) As Double
Dim PuntoAcero2(0 To 2) As Double
Dim PuntoAcero4(0 To 2) As Double
Dim PuntoAcero5(0 To 2) As Double
Dim PuntoAcero7(0 To 2) As Double
Dim PuntoAcero8(0 To 2) As Double

Dim lineaAcero1 As AcadLine
Dim lineaAcero2 As AcadLine
Dim lineaAcero3 As AcadLine

'2) Dibujo del arco del acero
'arco izquierda
Dim NewarcObj1 As AcadArc
Dim CentroArc1(0 To 2) As Double
Dim RadioArc1 As Double
Dim Startangle1 As Double, Endangle1 As Double

'arco derecha
Dim NewarcObj2 As AcadArc
Dim CentroArc2(0 To 2) As Double
Dim RadioArc2 As Double
Dim Startangle2 As Double, Endangle2 As Double

'3) Dibujo de aceros As2 perfil transversal
Dim RellenoAs2 As AcadHatch
  Dim patternName2 As String
  Dim PatternType2 As Long
  Dim bAssociativity2 As Boolean
  
  ' Create the outer loop for the hatch.
  Dim CirculoAs2(0 To 0) As AcadEntity
  Dim CentroAs2(0 To 2) As Double
  Dim RadioAs2 As Double
  Dim i1 As Integer
  
'4) Dibujo aceros As3 izquierda perfil transversal
Dim RellenoAs3i As AcadHatch
  Dim patternNamei As String
  Dim PatternTypei As Long
  Dim bAssociativityi As Boolean
  
  ' Create the outer loop for the hatch.
  Dim CirculoAs3i(0 To 0) As AcadEntity
  Dim CentroAs3i(0 To 2) As Double
  Dim RadioAs3i As Double
  Dim i2 As Integer

'5) Dibujo aceros As3 derecha perfil transversal
 Dim RellenoAs3d As AcadHatch
  Dim patternNamed As String
  Dim PatternTyped As Long
  Dim bAssociativityd As Boolean
  
  ' Create the outer loop for the hatch.
  Dim CirculoAs3d(0 To 0) As AcadEntity
  Dim CentroAs3d(0 To 2) As Double
  Dim RadioAs3d As Double
  Dim i3 As Integer
'6) acero de columnas
  '6.1) aceros esquina
  Dim AceroEsq_izq1 As AcadLine
  Dim AceroEsq_izq2 As AcadLine
  Dim AceroEsq_der1 As AcadLine
  Dim AceroEsq_der2 As AcadLine
  
  Dim PuntoAceroEsqIzq1(0 To 2) As Double
  Dim PuntoAceroEsqIzq2(0 To 2) As Double
  Dim PuntoAceroEsqIzq4(0 To 2) As Double
  Dim PuntoAceroEsqIzq5(0 To 2) As Double

  Dim PuntoAceroEsqDer1(0 To 2) As Double
  Dim PuntoAceroEsqDer2(0 To 2) As Double
  Dim PuntoAceroEsqDer4(0 To 2) As Double
  Dim PuntoAceroEsqDer5(0 To 2) As Double
  '6.2) Dibujo del arco del acero de esquinas
  
'arco izquierda
Dim AceroArc_izq1 As AcadArc
Dim CentroArc_izq1(0 To 2) As Double
Dim RadioArc_izq1 As Double
Dim Startangle_izq1 As Double, Endangle_izq1 As Double

'arco derecha
Dim AceroArc_der1 As AcadArc
Dim CentroArc_der1(0 To 2) As Double
Dim RadioArc_der1 As Double
Dim Startangle_der1 As Double, Endangle_der1 As Double

  '6.3) Dibujo de aceros secundarios de la columna
  
  Dim AceroSec As AcadLine
  
  Dim PuntoAceroSec1(0 To 2) As Double
  Dim PuntoAceroSec2(0 To 2) As Double
  Dim isec As Integer
  
'6.4) Dibujo de estribos

Dim Estribos As AcadLine

Dim Puntoestrib1(0 To 2) As Double
Dim Puntoestrib2(0 To 2) As Double
Dim iestr As Integer
    

'----------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------
'----------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------
'----------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------
'----------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------
'Corte A en planta

' Declaración de las variables
Dim Punto1CA(0 To 2) As Double
Dim Punto2CA(0 To 2) As Double
Dim Punto3CA(0 To 2) As Double
Dim Punto4CA(0 To 2) As Double

Dim Punto5CA(0 To 2) As Double
Dim Punto6CA(0 To 2) As Double
Dim Punto7CA(0 To 2) As Double
Dim Punto8CA(0 To 2) As Double

Dim Punto9CA(0 To 2) As Double
Dim Punto10CA(0 To 2) As Double
Dim Punto11CA(0 To 2) As Double
Dim Punto12CA(0 To 2) As Double

Dim Punto13CA(0 To 2) As Double
Dim Punto14CA(0 To 2) As Double
Dim Punto15CA(0 To 2) As Double
Dim Punto16CA(0 To 2) As Double

Dim Punto17CA(0 To 2) As Double
Dim Punto18CA(0 To 2) As Double
Dim Punto19CA(0 To 2) As Double
Dim Punto20CA(0 To 2) As Double

Dim Punto21CA(0 To 2) As Double
Dim Punto22CA(0 To 2) As Double
Dim Punto23CA(0 To 2) As Double
Dim Punto24CA(0 To 2) As Double

'Declarando puntos sobre el corte transversal
Dim Punto9CACT(0 To 2) As Double
Dim Punto10CACT(0 To 2) As Double
Dim Punto11CACT(0 To 2) As Double
Dim Punto12CACT(0 To 2) As Double

' Declaracion de distancias de las acotaciones
Dim PuntoA1CA(0 To 2) As Double
Dim PuntoA2CA(0 To 2) As Double
Dim PuntoA3CA(0 To 2) As Double
Dim PuntoA4CA(0 To 2) As Double
Dim PuntoA5CA(0 To 2) As Double
Dim PuntoA6CA(0 To 2) As Double
Dim PuntoA7CA(0 To 2) As Double
Dim PuntoA8CA(0 To 2) As Double
Dim PuntoA9CA(0 To 2) As Double
Dim PuntoA10CA(0 To 2) As Double

Dim PuntoA5CACT(0 To 2) As Double
Dim PuntoA9CACT(0 To 2) As Double

'declaraciones de puntos falsos para acotaciones
Dim Falso1_1CA(0 To 2) As Double
Dim Falso1_2CA(0 To 2) As Double
Dim Falso1_5CA(0 To 2) As Double
Dim Falso1_7CA(0 To 2) As Double
Dim Falso1_8CA(0 To 2) As Double
Dim Falso1_10CA(0 To 2) As Double
Dim Falso2_10CA(0 To 2) As Double
Dim Falso1_12CA(0 To 2) As Double
Dim Falso3_10CA(0 To 2) As Double
Dim Falso2_12CA(0 To 2) As Double
Dim Falso1_11CA(0 To 2) As Double
Dim Falso2_1CA(0 To 2) As Double
Dim Falso5_1CA(0 To 2) As Double
Dim Falso9_1CA(0 To 2) As Double
Dim Falso10_1CA(0 To 2) As Double
Dim Falso6_1CA(0 To 2) As Double

'Acotaciones columna sobre corte transversal
'horizontal
Dim Falso9_1CACT(0 To 2) As Double
Dim Falso10_1CACT(0 To 2) As Double
'vcertical
Dim Falso2_12CACT(0 To 2) As Double
Dim Falso1_11CACT(0 To 2) As Double


'declaracion variable altura de texto
Dim AltxCA As Double
'declaracion variable rotacion de texto
'Dim Rotx As Double
'declaracion tamaño de flecha
'Dim Flex As Double



'declaracion de lineas
Dim Linea1CA As AcadLine
Dim Linea2CA As AcadLine
Dim Linea3CA As AcadLine
Dim Linea4CA As AcadLine
Dim Linea5CA As AcadLine
Dim Linea6CA As AcadLine
Dim Linea7CA As AcadLine
Dim Linea8CA As AcadLine
Dim Linea9CA As AcadLine
Dim Linea10CA As AcadLine
Dim Linea11CA As AcadLine
Dim Linea12CA As AcadLine
Dim Linea13CA As AcadLine
Dim Linea14CA As AcadLine
Dim Linea15CA As AcadLine
Dim Linea16CA As AcadLine
Dim Linea17CA As AcadLine
Dim Linea18CA As AcadLine

Dim LineaEje1CA As AcadLine
Dim LineaEje2CA As AcadLine

'declaracion de lineas
Dim Linea9CACT As AcadLine
Dim Linea10CACT As AcadLine
Dim Linea11CACT As AcadLine
Dim Linea12CACT As AcadLine

'solido
'Dim AreaSolidaCA As AcadSolid


'declaracion de acotaciones

Dim Acot1CA As AcadDimRotated
Dim Acot2CA As AcadDimRotated
Dim Acot3CA As AcadDimRotated
Dim Acot4CA As AcadDimRotated
Dim Acot5CA As AcadDimRotated
Dim Acot6CA As AcadDimRotated
Dim Acot7CA As AcadDimRotated
Dim Acot8CA As AcadDimRotated
Dim Acot9CA As AcadDimRotated
Dim Acot10CA As AcadDimRotated
Dim Acot11CA As AcadDimRotated

'Acotaciones sobre corte transversal
Dim Acot5CACT As AcadDimRotated
Dim Acot9CACT As AcadDimRotated


'Dim Rot As Double


'###############################
'creacion de circulo para eje

Dim circulo1CA As AcadCircle
Dim circulo2CA As AcadCircle
Dim circulo3CA As AcadCircle
Dim circulo4CA As AcadCircle
Dim centro1CA(0 To 2) As Double
Dim centro2CA(0 To 2) As Double
Dim centro3CA(0 To 2) As Double
Dim centro4CA(0 To 2) As Double

'creacion de texto
Dim textocorteA1CA As AcadText
Dim textocorteA2CA As AcadText
Dim textocorteB1CA As AcadText
Dim textocorteB2CA As AcadText

Dim PuntoTexto1CA(0 To 2) As Double
Dim PuntoTexto2CA(0 To 2) As Double
Dim PuntoTexto3CA(0 To 2) As Double
Dim PuntoTexto4CA(0 To 2) As Double

'Aceros As1 As2 As3

Dim lineaAcero1CA As AcadLine
Dim lineaAcero2CA As AcadLine
Dim lineaAcero3CA As AcadLine
Dim lineaAcero4CA As AcadLine

'Vista en planta acero de estribo-----------------------------------------------------------------------------------------------------
Dim puntoEstribCA1(0 To 2) As Double
Dim puntoEstribCA2(0 To 2) As Double
Dim puntoEstribCA3(0 To 2) As Double
Dim puntoEstribCA4(0 To 2) As Double
Dim puntoEstribCA5(0 To 2) As Double
Dim puntoEstribCA6(0 To 2) As Double
Dim puntoEstribCA7(0 To 2) As Double
Dim puntoEstribCA8(0 To 2) As Double
Dim puntoEstribCA9(0 To 2) As Double
Dim puntoEstribCA10(0 To 2) As Double
Dim puntoEstribCA11(0 To 2) As Double
Dim puntoEstribCA12(0 To 2) As Double

Dim puntoDobles8(0 To 2) As Double
Dim puntoDobles10(0 To 2) As Double


Dim LineaEstrib1 As AcadLine
Dim LineaEstrib2 As AcadLine
Dim LineaEstrib3 As AcadLine
Dim LineaEstrib4 As AcadLine
Dim LineaEstrib5 As AcadLine
Dim LineaEstrib6 As AcadLine
'Vista en planta acero de estribo sobre corte transversal-----------------------------------------------------------------------------------------------------
Dim puntoEstribCA1CT(0 To 2) As Double
Dim puntoEstribCA2CT(0 To 2) As Double
Dim puntoEstribCA3CT(0 To 2) As Double
Dim puntoEstribCA4CT(0 To 2) As Double
Dim puntoEstribCA5CT(0 To 2) As Double
Dim puntoEstribCA6CT(0 To 2) As Double
Dim puntoEstribCA7CT(0 To 2) As Double
Dim puntoEstribCA8CT(0 To 2) As Double
Dim puntoEstribCA9CT(0 To 2) As Double
Dim puntoEstribCA10CT(0 To 2) As Double
Dim puntoEstribCA11CT(0 To 2) As Double
Dim puntoEstribCA12CT(0 To 2) As Double
'dobles de acero estribo

Dim puntoDobles8CT(0 To 2) As Double
Dim puntoDobles10CT(0 To 2) As Double

'Lineas estribos
Dim LineaEstrib1CT As AcadLine
Dim LineaEstrib2CT As AcadLine
Dim LineaEstrib3CT As AcadLine
Dim LineaEstrib4CT As AcadLine
Dim LineaEstrib5CT As AcadLine
Dim LineaEstrib6CT As AcadLine

'arco izquierda abajo

Dim NewarcObjEstrib1 As AcadArc
Dim NewarcObjEstrib1CT As AcadArc
Dim CentroArcEstrib1(0 To 2) As Double
Dim CentroArcEstrib1CT(0 To 2) As Double
Dim RadioArcEstrib1 As Double
Dim StartangleEstrib1 As Double, EndangleEstrib1 As Double


'arco derecha abajo

Dim NewarcObjEstrib2 As AcadArc
Dim NewarcObjEstrib2CT As AcadArc
Dim CentroArcEstrib2(0 To 2) As Double
Dim CentroArcEstrib2CT(0 To 2) As Double
Dim RadioArcEstrib2 As Double
Dim StartangleEstrib2 As Double, EndangleEstrib2 As Double

'arco Derecha arriba

Dim NewarcObjEstrib3 As AcadArc
Dim NewarcObjEstrib3CT As AcadArc
Dim CentroArcEstrib3(0 To 2) As Double
Dim CentroArcEstrib3CT(0 To 2) As Double
Dim RadioArcEstrib3 As Double
Dim StartangleEstrib3 As Double, EndangleEstrib3 As Double

'arco izquierda arriba

Dim NewarcObjEstrib4 As AcadArc
Dim NewarcObjEstrib4CT As AcadArc
Dim CentroArcEstrib4(0 To 2) As Double
Dim CentroArcEstrib4CT(0 To 2) As Double
Dim RadioArcEstrib4 As Double
Dim StartangleEstrib4 As Double, EndangleEstrib4 As Double

'3) Dibujo de aceros columna corte en planta
'barras esquinas
Dim RellenoEsq1 As AcadHatch
Dim RellenoEsq2 As AcadHatch
Dim RellenoEsq3 As AcadHatch
Dim RellenoEsq4 As AcadHatch

  Dim patternNameEsq As String
  Dim PatternTypeEsq As Long
  Dim bAssociativityEsq As Boolean
  
  ' Create the outer loop for the hatch.
  Dim CirculoEsq1(0 To 0) As AcadEntity
  Dim CirculoEsq2(0 To 0) As AcadEntity
  Dim CirculoEsq3(0 To 0) As AcadEntity
  Dim CirculoEsq4(0 To 0) As AcadEntity
  
   Dim CirculoEsq1CT(0 To 0) As AcadEntity
  Dim CirculoEsq2CT(0 To 0) As AcadEntity
  Dim CirculoEsq3CT(0 To 0) As AcadEntity
  Dim CirculoEsq4CT(0 To 0) As AcadEntity

  Dim RadioEsq As Double

  'Barras derecha e izquierda---------------------------------------

 Dim RellenoSecDer As AcadHatch
 Dim patternNameSecDer As String
  Dim PatternTypeSecDer As Long
  Dim bAssociativitySecDer As Boolean

' Create the outer loop for the hatch.
  
  Dim CirculoDerizq(0 To 0) As AcadEntity
Dim CentroSecD_I(0 To 2) As Double
  Dim RadioD_I As Double
Dim iSecDerIzq As Integer
Dim iSecD_I As Integer
 Dim SeparacionBarSecD_I As Double
 Dim SeparacionSecD_I As Double
 Dim SeparacionSecD_I2 As Double
 Dim SeparacionSecD_I3 As Double
 Dim SepCA As Double
 
 
 'Barras Arriba y abajo ---------------------------------------

 Dim RellenoSecAr_Ab As AcadHatch
 Dim patternNameSecAr_Ab As String
  Dim PatternTypeSecAr_Ab As Long
  Dim bAssociativitySecAr_Ab As Boolean
  
    ' Create the outer loop for the hatch.
  Dim CirculoAr_Ab(0 To 0) As AcadEntity
Dim CentroSecAr_Ab(0 To 2) As Double
  Dim RadioAr_Ab As Double
Dim iSecAr_Ab_ejey As Integer
Dim iSecAr_Ab As Integer
 Dim SeparacionBarSecAr_Ab As Double
 Dim SeparacionSecAr_Ab As Double
 
'----------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------
'----------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------
'----------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------
'----------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------

'transversal B

'Declaracion simbolo de corte
Dim Punto1_ScB(0 To 2) As Double
Dim Punto2_ScB(0 To 2) As Double
Dim Punto3_ScB(0 To 2) As Double
Dim Punto4_ScB(0 To 2) As Double
Dim Punto5_ScB(0 To 2) As Double
Dim Punto6_ScB(0 To 2) As Double
Dim Punto7_ScB(0 To 2) As Double
Dim Punto8_ScB(0 To 2) As Double

'declaracion linea simbolo de corte
Dim Linea1_ScB As AcadLine
Dim Linea2_ScB As AcadLine
Dim Linea3_ScB As AcadLine
Dim Linea4_ScB As AcadLine
Dim Linea5_ScB As AcadLine

'----------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------
'----------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------
'----------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------
'----------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------
'----------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------

Dim CentroArcEstrib1CB(0 To 2) As Double

Dim puntoEstribCB1(0 To 2) As Double
Dim puntoEstribCB2(0 To 2) As Double
Dim puntoEstribCB3(0 To 2) As Double
Dim puntoEstribCB4(0 To 2) As Double
Dim puntoEstribCB5(0 To 2) As Double
Dim puntoEstribCB6(0 To 2) As Double
Dim puntoEstribCB7(0 To 2) As Double
Dim puntoEstribCB8(0 To 2) As Double
Dim puntoEstribCB9(0 To 2) As Double
Dim puntoEstribCB10(0 To 2) As Double
Dim puntoEstribCB11(0 To 2) As Double
Dim puntoEstribCB12(0 To 2) As Double

Dim puntoDobles8CB(0 To 2) As Double
Dim puntoDobles10CB(0 To 2) As Double


Dim LineaEstrib1CB As AcadLine
Dim LineaEstrib2CB As AcadLine
Dim LineaEstrib3CB As AcadLine
Dim LineaEstrib4CB As AcadLine
Dim LineaEstrib5CB As AcadLine
Dim LineaEstrib6CB As AcadLine


  ' Create the outer loop for the hatch.
  Dim CirculoDerizqCB(0 To 0) As AcadEntity
Dim CentroSecD_ICB(0 To 2) As Double
  Dim RadioD_ICB As Double
Dim iSecDerIzqCB As Integer
Dim iSecD_ICB As Integer
 Dim SeparacionBarSecD_ICB As Double
 Dim SeparacionSecD_ICB As Double

'----------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------
'----------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------
'----------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------
'----------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------
'----------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------
'----------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------
'----------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------

Option Explicit
Dim excelapp As Object
Function ExcelConnect()
' This function connects excel with autocad

'On Error Resume Next
'Set excelapp = GetObject("C:\ruta\al\archivo\Calculos6.4.xlsx")
Set excelapp = GetObject("C:\ruta\al\archivo\Calculos6.4.xlsx")
'Set excelapp = GetObject("C:\ruta\al\archivo\Calculos6.4.xlsx")
If Err Then
    Err.Clear
    Set excelapp = CreateObject("Excel.Application")
    excelapp.Visible = True
        If Err Then
        MsgBox Err.Description
        Exit Function
        End If
End If
'MsgBox "Now running " & excelapp.Name
End Function

Function ExcelClose() ' This function closes the connection between excel and Autocad
Set excelapp = Nothing
End Function

 
Function GetCellValue(row As Integer, column As Integer) As Double
' This function returns the value of a given cell in excel.
GetCellValue = excelapp.ActiveSheet.Cells(row, column).Value
End Function
Function GetCellValue2(row As Integer, column As Integer) As String
' This function returns the value of a given cell in excel.
GetCellValue2 = excelapp.ActiveSheet.Cells(row, column).Value
End Function


'------------------------------------------------------------------------------------------------------------------------------------------------------------------Vista en planta corte A


Public Sub CorteA_transversal()
'Altura textoejes

AltextEje = 6

'Capas
CapaCotas = "Acotaciones"
CapaAc = "Acero 8mm"
CapaSombreado = "Acotaciones"

'conectando con excel

ExcelConnect

' Inicialización de los puntos extremos
Punto1(0) = GetCellValue(2, 4): Punto1(1) = GetCellValue(3, 4): Punto1(2) = 0
Punto2(0) = GetCellValue(2, 5): Punto2(1) = GetCellValue(3, 5): Punto2(2) = 0
Punto3(0) = GetCellValue(2, 6): Punto3(1) = GetCellValue(3, 6): Punto3(2) = 0
Punto4(0) = GetCellValue(2, 7): Punto4(1) = GetCellValue(3, 7): Punto4(2) = 0
Punto5(0) = GetCellValue(2, 8): Punto5(1) = GetCellValue(3, 8): Punto5(2) = 0
Punto6(0) = GetCellValue(2, 9): Punto6(1) = GetCellValue(3, 9): Punto6(2) = 0
Punto7(0) = GetCellValue(2, 10): Punto7(1) = GetCellValue(3, 10): Punto7(2) = 0
Punto8(0) = GetCellValue(2, 11): Punto8(1) = GetCellValue(3, 11): Punto8(2) = 0
Punto9(0) = GetCellValue(2, 12): Punto9(1) = GetCellValue(3, 12): Punto9(2) = 0
Punto10(0) = GetCellValue(2, 13): Punto10(1) = GetCellValue(3, 13): Punto10(2) = 0
Punto11(0) = GetCellValue(2, 14): Punto11(1) = GetCellValue(3, 14): Punto11(2) = 0
Punto12(0) = GetCellValue(2, 15): Punto12(1) = GetCellValue(3, 15): Punto12(2) = 0

'Inicializando putnos de Simbolo de corte
Punto1_Sc(0) = GetCellValue(119, 4): Punto1_Sc(1) = GetCellValue(120, 4): Punto1_Sc(2) = 0
Punto2_Sc(0) = GetCellValue(119, 5): Punto2_Sc(1) = GetCellValue(120, 5): Punto2_Sc(2) = 0
Punto3_Sc(0) = GetCellValue(119, 6): Punto3_Sc(1) = GetCellValue(120, 6): Punto3_Sc(2) = 0
Punto4_Sc(0) = GetCellValue(119, 7): Punto4_Sc(1) = GetCellValue(120, 7): Punto4_Sc(2) = 0
Punto5_Sc(0) = GetCellValue(122, 4): Punto5_Sc(1) = GetCellValue(123, 4): Punto5_Sc(2) = 0
Punto6_Sc(0) = GetCellValue(122, 5): Punto6_Sc(1) = GetCellValue(123, 5): Punto6_Sc(2) = 0
Punto7_Sc(0) = GetCellValue(122, 6): Punto7_Sc(1) = GetCellValue(123, 6): Punto7_Sc(2) = 0
Punto8_Sc(0) = GetCellValue(122, 7): Punto8_Sc(1) = GetCellValue(123, 7): Punto8_Sc(2) = 0

'Inicializando puntos de ejes

PuntoEje1(0) = GetCellValue(2, 16): PuntoEje1(1) = GetCellValue(3, 16): PuntoEje1(2) = 0
PuntoEje2(0) = GetCellValue(2, 17): PuntoEje2(1) = GetCellValue(3, 17): PuntoEje2(2) = 0

'iniciando puntos de acotacines

PuntoA1(0) = GetCellValue(2, 16) + 5: PuntoA1(1) = -5: PuntoA1(2) = 0
PuntoA2(0) = 0: PuntoA2(1) = GetCellValue(3, 10) + 5: PuntoA2(2) = 0
PuntoA3(0) = GetCellValue(2, 16) + 5: PuntoA3(1) = GetCellValue(3, 10) + 5: PuntoA3(2) = 0
PuntoA4(0) = 0: PuntoA4(1) = GetCellValue(3, 10) + 5: PuntoA4(2) = 0
PuntoA5(0) = -10: PuntoA5(1) = 0: PuntoA5(2) = 0
PuntoA6(0) = -5: PuntoA6(1) = 0: PuntoA6(2) = 0
PuntoA7(0) = -5: PuntoA7(1) = 0: PuntoA7(2) = 0
PuntoA8(0) = -5: PuntoA8(1) = 0: PuntoA8(2) = 0

'iniciando puntos de falsos de acotaciones
'acotacion 1
Falso1_1(0) = GetCellValue(2, 4): Falso1_1(1) = GetCellValue(3, 4) - 5: Falso1_1(2) = 0
Falso1_2(0) = GetCellValue(2, 5): Falso1_2(1) = GetCellValue(3, 5) - 5: Falso1_2(2) = 0
'acotacion 2
Falso1_5(0) = GetCellValue(2, 8): Falso1_5(1) = GetCellValue(3, 10) + 5: Falso1_5(2) = 0
Falso1_7(0) = GetCellValue(2, 10): Falso1_7(1) = GetCellValue(3, 10) + 5: Falso1_7(2) = 0
Falso1_8(0) = GetCellValue(2, 11): Falso1_8(1) = GetCellValue(3, 11) + 5: Falso1_8(2) = 0
Falso1_10(0) = GetCellValue(2, 13): Falso1_10(1) = GetCellValue(3, 11) + 5: Falso1_10(2) = 0
'acotacion 3
Falso2_10(0) = GetCellValue(2, 14) - 10: Falso2_10(1) = GetCellValue(3, 13): Falso2_10(2) = 0
Falso1_12(0) = GetCellValue(2, 15) - 10: Falso1_12(1) = GetCellValue(3, 15): Falso1_12(2) = 0
'acotacion4
Falso3_10(0) = GetCellValue(2, 14) - 5: Falso3_10(1) = GetCellValue(3, 13): Falso3_10(2) = 0
Falso2_12(0) = GetCellValue(2, 15) - 5: Falso2_12(1) = GetCellValue(3, 15): Falso2_12(2) = 0
Falso1_11(0) = GetCellValue(2, 14) - 5: Falso1_11(1) = GetCellValue(3, 14): Falso1_11(2) = 0
Falso2_1(0) = GetCellValue(2, 4) - 5: Falso2_1(1) = GetCellValue(3, 4): Falso2_1(2) = 0


' Creación de la líneas zapata
'Set Linea1 = ThisDrawing.ModelSpace.AddLine(Punto1, Punto2)
'Set Linea2 = ThisDrawing.ModelSpace.AddLine(Punto2, Punto3)
Set Linea3 = ThisDrawing.ModelSpace.AddLine(Punto3, Punto4)
Set Linea4 = ThisDrawing.ModelSpace.AddLine(Punto4, Punto5)
Set Linea5 = ThisDrawing.ModelSpace.AddLine(Punto5, Punto6)
Set Linea6 = ThisDrawing.ModelSpace.AddLine(Punto6, Punto7)
Set Linea7 = ThisDrawing.ModelSpace.AddLine(Punto8, Punto9)
Set Linea8 = ThisDrawing.ModelSpace.AddLine(Punto9, Punto10)
Set Linea9 = ThisDrawing.ModelSpace.AddLine(Punto10, Punto11)
Set Linea10 = ThisDrawing.ModelSpace.AddLine(Punto11, Punto12)
'Set Linea11 = ThisDrawing.ModelSpace.AddLine(Punto12, Punto1)
'Set Linea12 = ThisDrawing.ModelSpace.AddLine(Punto12, Punto3)

'Creacion de linea de eje
Set LineaEje1 = ThisDrawing.ModelSpace.AddLine(PuntoEje1, PuntoEje2)
LineaEje1.Layer = "ejes"

'creacion de linea de corte

Set Linea1_Sc = ThisDrawing.ModelSpace.AddLine(Punto1_Sc, Punto3_Sc)
Set Linea2_Sc = ThisDrawing.ModelSpace.AddLine(Punto3_Sc, Punto4_Sc)
Set Linea3_Sc = ThisDrawing.ModelSpace.AddLine(Punto4_Sc, Punto5_Sc)
Set Linea4_Sc = ThisDrawing.ModelSpace.AddLine(Punto5_Sc, Punto6_Sc)
Set Linea5_Sc = ThisDrawing.ModelSpace.AddLine(Punto6_Sc, Punto8_Sc)

Linea1_Sc.Layer = "Simbolo_Corte"
Linea2_Sc.Layer = "Simbolo_Corte"
Linea3_Sc.Layer = "Simbolo_Corte"
Linea4_Sc.Layer = "Simbolo_Corte"
Linea5_Sc.Layer = "Simbolo_Corte"


'creacion de circulo para eje


centro1(0) = GetCellValue(2, 16): centro1(1) = GetCellValue(3, 16) + 5: centro1(2) = 0
centro2(0) = GetCellValue(2, 17): centro2(1) = GetCellValue(3, 17) - 5: centro2(2) = 0

Set circulo1 = ThisDrawing.ModelSpace.AddCircle(centro1, 5)
Set circulo2 = ThisDrawing.ModelSpace.AddCircle(centro2, 5)


'creacion de texto

PuntoTexto1(0) = GetCellValue(2, 18): PuntoTexto1(1) = GetCellValue(3, 18): PuntoTexto1(2) = 0
PuntoTexto2(0) = GetCellValue(2, 19): PuntoTexto2(1) = GetCellValue(3, 19): PuntoTexto2(2) = 0


textoX = GetCellValue2(1, 3)
textoY = GetCellValue2(35, 2)

Set textocorteA1 = ThisDrawing.ModelSpace.AddText(textoY, PuntoTexto1, AltextEje)
Set textocorteA2 = ThisDrawing.ModelSpace.AddText(textoY, PuntoTexto2, AltextEje)


'creacion de sombreado---------------------------------------------------------------------

  ' Define the hatch
  patternName = "Gravel"
  PatternType = 0
  bAssociativity = True

  ' Create the associative Hatch object
  Set hatchObj = ThisDrawing.ModelSpace.AddHatch(PatternType, patternName, bAssociativity)

    ' Create the outer boundary for the hatch. (a circle)

  center(0) = 3: center(1) = 3: center(2) = 0
  radius = 1
  Set outerLoop(0) = ThisDrawing.ModelSpace.AddLine(Punto1, Punto2)
  Set outerLoop(1) = ThisDrawing.ModelSpace.AddLine(Punto2, Punto3)
  Set outerLoop(2) = ThisDrawing.ModelSpace.AddLine(Punto12, Punto1)
  Set outerLoop(3) = ThisDrawing.ModelSpace.AddLine(Punto12, Punto3)


  ' Append the outer boundary to the hatch
  ' object, and display the hatch
  hatchObj.AppendOuterLoop (outerLoop)
  hatchObj.Layer = CapaSombreado
  hatchObj.Evaluate
  hatchObj.PatternScale = 10
  
  ThisDrawing.Regen True


Rot = 90
'creacion de cotas---------------------------------------------------------------------
Set Acot1 = ThisDrawing.ModelSpace.AddDimRotated(Falso1_1, Falso1_2, PuntoA1, 0)
'Set Acot2 = ThisDrawing.ModelSpace.AddDimRotated(Falso1_7, Falso1_5, PuntoA2, 0)
Set Acot3 = ThisDrawing.ModelSpace.AddDimRotated(Falso1_7, Falso1_8, PuntoA3, 0)
'Set Acot4 = ThisDrawing.ModelSpace.AddDimRotated(Falso1_8, Falso1_10, PuntoA4, 0)
Set Acot5 = ThisDrawing.ModelSpace.AddDimRotated(Falso2_10, Falso1_12, PuntoA5, Rot * 3.141592 / 180)
Set Acot6 = ThisDrawing.ModelSpace.AddDimRotated(Falso3_10, Falso1_11, PuntoA6, Rot * 3.141592 / 180)
Set Acot7 = ThisDrawing.ModelSpace.AddDimRotated(Falso1_11, Falso2_12, PuntoA7, Rot * 3.141592 / 180)
Set Acot8 = ThisDrawing.ModelSpace.AddDimRotated(Falso2_12, Falso2_1, PuntoA8, Rot * 3.141592 / 180)

Acot1.TextPosition = PuntoA1
Acot3.TextPosition = PuntoA3


'altura de texto de acotaciones
Altx = 1
Acot1.TextHeight = Altx
'Acot2.TextHeight = Altx
Acot3.TextHeight = Altx
'Acot4.TextHeight = Altx
Acot5.TextHeight = Altx
Acot6.TextHeight = Altx
Acot7.TextHeight = Altx
Acot8.TextHeight = Altx

'rotacion de texto
Rotx = Rot * 3.141592 / 180
Acot5.TextRotation = Rotx
Acot6.TextRotation = Rotx
Acot7.TextRotation = Rotx
Acot8.TextRotation = Rotx

'tamaño de flecha
Flex = 0.5

Acot1.ArrowheadSize = Flex
'Acot2.ArrowheadSize = Flex
Acot3.ArrowheadSize = Flex
'Acot4.ArrowheadSize = Flex
Acot5.ArrowheadSize = Flex
Acot6.ArrowheadSize = Flex
Acot7.ArrowheadSize = Flex
Acot8.ArrowheadSize = Flex

Acot1.Layer = "acotaciones"
'Acot2.Layer = "acotaciones"
Acot3.Layer = "acotaciones"
'Acot4.Layer = "acotaciones"
Acot5.Layer = "acotaciones"
Acot6.Layer = "acotaciones"
Acot7.Layer = "acotaciones"
Acot8.Layer = "acotaciones"

'fin de perfil transversal zapata ***************************************


'Dibujo de acero de refuerzo longitudinal
'1)Dibujo lineas de acero
PuntoAcero1(0) = GetCellValue(5, 4): PuntoAcero1(1) = GetCellValue(6, 4): PuntoAcero1(2) = 0
PuntoAcero2(0) = GetCellValue(5, 5): PuntoAcero2(1) = GetCellValue(6, 5): PuntoAcero2(2) = 0
PuntoAcero4(0) = GetCellValue(5, 7): PuntoAcero4(1) = GetCellValue(6, 7): PuntoAcero4(2) = 0
PuntoAcero5(0) = GetCellValue(5, 8): PuntoAcero5(1) = GetCellValue(6, 8): PuntoAcero5(2) = 0
PuntoAcero7(0) = GetCellValue(5, 10): PuntoAcero7(1) = GetCellValue(6, 10): PuntoAcero7(2) = 0
PuntoAcero8(0) = GetCellValue(5, 11): PuntoAcero8(1) = GetCellValue(6, 11): PuntoAcero8(2) = 0

Set lineaAcero1 = ThisDrawing.ModelSpace.AddLine(PuntoAcero1, PuntoAcero2)
Set lineaAcero2 = ThisDrawing.ModelSpace.AddLine(PuntoAcero4, PuntoAcero5)
Set lineaAcero3 = ThisDrawing.ModelSpace.AddLine(PuntoAcero7, PuntoAcero8)

'Capa de acero
lineaAcero1.Layer = CapaAc
lineaAcero2.Layer = CapaAc
lineaAcero3.Layer = CapaAc

'2) Dibujo del arco del acero
'arco izquierda
CentroArc1(0) = GetCellValue(5, 6): CentroArc1(1) = GetCellValue(6, 6): CentroArc1(2) = 0
RadioArc1 = GetCellValue(6, 4) - GetCellValue(6, 5)
Startangle1 = 180 * 3.141592 / 180
Endangle1 = 270 * 3.141592 / 180

Set NewarcObj1 = ThisDrawing.ModelSpace.AddArc(CentroArc1, RadioArc1, Startangle1, Endangle1)

NewarcObj1.Layer = CapaAc

NewarcObj1.Update


'arco derecha

CentroArc1(0) = GetCellValue(5, 9): CentroArc1(1) = GetCellValue(6, 9): CentroArc1(2) = 0
RadioArc2 = GetCellValue(6, 4) - GetCellValue(6, 5)
Startangle2 = 270 * 3.141592 / 180
Endangle2 = 360 * 3.141592 / 180

Set NewarcObj2 = ThisDrawing.ModelSpace.AddArc(CentroArc1, RadioArc2, Startangle2, Endangle2)

NewarcObj2.Layer = CapaAc

NewarcObj2.Update

'3) Dibujo de aceros As2 perfil transversal

  ' Define the hatch
  patternName2 = "SOLID"
  PatternType2 = 0
  bAssociativity2 = True

  ' Create the associative Hatch object
  Set RellenoAs2 = ThisDrawing.ModelSpace.AddHatch(PatternType2, patternName2, bAssociativity2)
  
  ' Create the outer loop for the hatch.
  i1 = 1
    
  For i1 = 1 To GetCellValue(8, 1)
  
  CentroAs2(0) = GetCellValue(8, i1 + 3): CentroAs2(1) = GetCellValue(9, i1 + 3): CentroAs2(2) = 0
  RadioAs2 = 3 * GetCellValue(8, 2) / 2
  
  Set CirculoAs2(0) = ThisDrawing.ModelSpace.AddCircle(CentroAs2, RadioAs2)
  RellenoAs2.AppendOuterLoop (CirculoAs2)
  RellenoAs2.Evaluate
  Next
  
CellAs3 = GetCellValue(11, 1)

'4) Dibujo aceros As3 izquierda perfil transversal
  ' Define the hatch
  patternNamei = "SOLID"
  PatternTypei = 0
  bAssociativityi = True

  ' Create the associative Hatch object
  Set RellenoAs3i = ThisDrawing.ModelSpace.AddHatch(PatternTypei, patternNamei, bAssociativityi)
  
  ' Create the outer loop for the hatch.
  i2 = 1
    
  For i2 = 1 To GetCellValue(11, 1)
  
  CentroAs3i(0) = GetCellValue(11, i2 + 3): CentroAs3i(1) = GetCellValue(12, i2 + 3): CentroAs3i(2) = 0
  RadioAs3i = 3 * GetCellValue(11, 2) / 2
  
  Set CirculoAs3i(0) = ThisDrawing.ModelSpace.AddCircle(CentroAs3i, RadioAs3i)
  RellenoAs3i.AppendOuterLoop (CirculoAs3i)
  RellenoAs3i.Evaluate
  If CellAs3 = 0 Then
  RellenoAs3i.Delete
  End If
  Next
  
'5) Dibujo aceros As3 derecha perfil transversal

  ' Define the hatch
  patternNamed = "SOLID"
  PatternTyped = 0
  bAssociativityd = True

  ' Create the associative Hatch object
  Set RellenoAs3d = ThisDrawing.ModelSpace.AddHatch(PatternTyped, patternNamed, bAssociativityd)

  ' Create the outer loop for the hatch.
  i3 = 1
  
  For i3 = 1 To GetCellValue(11, 1)
  
  CentroAs3d(0) = GetCellValue(14, i3 + 3): CentroAs3d(1) = GetCellValue(15, i3 + 3): CentroAs3d(2) = 0
  RadioAs3d = 3 * GetCellValue(11, 2) / 2
  
  Set CirculoAs3d(0) = ThisDrawing.ModelSpace.AddCircle(CentroAs3d, RadioAs3d)
  RellenoAs3d.AppendOuterLoop (CirculoAs3d)
  RellenoAs3d.Evaluate
   If CellAs3 = 0 Then
  RellenoAs3d.Delete
  End If
  Next

'6) acero de columnas
  '6.1) aceros esquina
  PuntoAceroEsqIzq1(0) = GetCellValue(17, 4): PuntoAceroEsqIzq1(1) = GetCellValue(18, 4): PuntoAceroEsqIzq1(2) = 0
  PuntoAceroEsqIzq2(0) = GetCellValue(17, 5): PuntoAceroEsqIzq2(1) = GetCellValue(18, 5): PuntoAceroEsqIzq2(2) = 0
  PuntoAceroEsqIzq4(0) = GetCellValue(17, 7): PuntoAceroEsqIzq4(1) = GetCellValue(18, 7): PuntoAceroEsqIzq4(2) = 0
  PuntoAceroEsqIzq5(0) = GetCellValue(17, 8): PuntoAceroEsqIzq5(1) = GetCellValue(18, 8): PuntoAceroEsqIzq5(2) = 0
  
  PuntoAceroEsqDer1(0) = GetCellValue(20, 4): PuntoAceroEsqDer1(1) = GetCellValue(21, 4): PuntoAceroEsqDer1(2) = 0
  PuntoAceroEsqDer2(0) = GetCellValue(20, 5): PuntoAceroEsqDer2(1) = GetCellValue(21, 5): PuntoAceroEsqDer2(2) = 0
  PuntoAceroEsqDer4(0) = GetCellValue(20, 7): PuntoAceroEsqDer4(1) = GetCellValue(21, 7): PuntoAceroEsqDer4(2) = 0
  PuntoAceroEsqDer5(0) = GetCellValue(20, 8): PuntoAceroEsqDer5(1) = GetCellValue(21, 8): PuntoAceroEsqDer5(2) = 0

  Set AceroEsq_izq1 = ThisDrawing.ModelSpace.AddLine(PuntoAceroEsqIzq1, PuntoAceroEsqIzq2)
  Set AceroEsq_izq2 = ThisDrawing.ModelSpace.AddLine(PuntoAceroEsqIzq4, PuntoAceroEsqIzq5)
  
  Set AceroEsq_der1 = ThisDrawing.ModelSpace.AddLine(PuntoAceroEsqDer1, PuntoAceroEsqDer2)
  Set AceroEsq_der2 = ThisDrawing.ModelSpace.AddLine(PuntoAceroEsqDer4, PuntoAceroEsqDer5)
  
  AceroEsq_izq1.Layer = CapaAc
  AceroEsq_izq2.Layer = CapaAc
  AceroEsq_der1.Layer = CapaAc
  AceroEsq_der2.Layer = CapaAc

  '6.2) Dibujo del arco del acero de esquinas
  
'arco izquierda
CentroArc_izq1(0) = GetCellValue(17, 6): CentroArc_izq1(1) = GetCellValue(18, 6): CentroArc_izq1(2) = 0
RadioArc_izq1 = GetCellValue(6, 4) - GetCellValue(6, 5)
Startangle_izq1 = 270 * 3.141592 / 180
Endangle_izq1 = 360 * 3.141592 / 180

Set AceroArc_izq1 = ThisDrawing.ModelSpace.AddArc(CentroArc_izq1, RadioArc_izq1, Startangle_izq1, Endangle_izq1)
AceroArc_izq1.Layer = CapaAc
AceroArc_izq1.Update

'arco derecha
CentroArc_der1(0) = GetCellValue(20, 6): CentroArc_der1(1) = GetCellValue(21, 6): CentroArc_der1(2) = 0
RadioArc_der1 = GetCellValue(6, 4) - GetCellValue(6, 5)
Startangle_der1 = 180 * 3.141592 / 180
Endangle_der1 = 270 * 3.141592 / 180

Set AceroArc_der1 = ThisDrawing.ModelSpace.AddArc(CentroArc_der1, RadioArc_der1, Startangle_der1, Endangle_der1)
AceroArc_der1.Layer = CapaAc
AceroArc_der1.Update
    
  '6.3) Dibujo de aceros secundarios de la columna
For isec = 1 To GetCellValue(23, 1)

PuntoAceroSec1(0) = GetCellValue(23, isec + 3): PuntoAceroSec1(1) = GetCellValue(24, isec + 3): PuntoAceroSec1(2) = 0
PuntoAceroSec2(0) = GetCellValue(25, isec + 3): PuntoAceroSec2(1) = GetCellValue(26, isec + 3): PuntoAceroSec2(2) = 0

  Set AceroSec = ThisDrawing.ModelSpace.AddLine(PuntoAceroSec1, PuntoAceroSec2)

    AceroSec.Layer = CapaAc

Next


'6.4) Dibujo de estribos
For iestr = 1 To GetCellValue(29, 4)

Puntoestrib1(0) = GetCellValue(29, iestr + 3): Puntoestrib1(1) = GetCellValue(30, iestr + 3): Puntoestrib1(2) = 0
Puntoestrib2(0) = GetCellValue(31, iestr + 3): Puntoestrib2(1) = GetCellValue(32, iestr + 3): Puntoestrib2(2) = 0

  Set Estribos = ThisDrawing.ModelSpace.AddLine(Puntoestrib1, Puntoestrib2)
     Estribos.Layer = CapaAc
Next

Call CorteA_Planta
End Sub

'----------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------
'----------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------
'----------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------
'----------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------


Public Sub CorteA_Planta()


'conectando con excel
ExcelConnect

' Inicialización de los puntos extremos
Punto1CA(0) = GetCellValue(72, 4): Punto1CA(1) = GetCellValue(73, 4): Punto1CA(2) = 0
Punto2CA(0) = GetCellValue(72, 5): Punto2CA(1) = GetCellValue(73, 5): Punto2CA(2) = 0
Punto3CA(0) = GetCellValue(72, 6): Punto3CA(1) = GetCellValue(73, 6): Punto3CA(2) = 0
Punto4CA(0) = GetCellValue(72, 7): Punto4CA(1) = GetCellValue(73, 7): Punto4CA(2) = 0

Punto5CA(0) = GetCellValue(75, 4): Punto5CA(1) = GetCellValue(76, 4): Punto5CA(2) = 0
Punto6CA(0) = GetCellValue(75, 5): Punto6CA(1) = GetCellValue(76, 5): Punto6CA(2) = 0
Punto7CA(0) = GetCellValue(75, 6): Punto7CA(1) = GetCellValue(76, 6): Punto7CA(2) = 0
Punto8CA(0) = GetCellValue(75, 7): Punto8CA(1) = GetCellValue(76, 7): Punto8CA(2) = 0

Punto9CA(0) = GetCellValue(78, 4): Punto9CA(1) = GetCellValue(79, 4): Punto9CA(2) = 0
Punto10CA(0) = GetCellValue(78, 5): Punto10CA(1) = GetCellValue(79, 5): Punto10CA(2) = 0
Punto11CA(0) = GetCellValue(78, 6): Punto11CA(1) = GetCellValue(79, 6): Punto11CA(2) = 0
Punto12CA(0) = GetCellValue(78, 7): Punto12CA(1) = GetCellValue(79, 7): Punto12CA(2) = 0

Punto13CA(0) = GetCellValue(81, 4): Punto13CA(1) = GetCellValue(82, 4): Punto13CA(2) = 0
Punto14CA(0) = GetCellValue(81, 5): Punto14CA(1) = GetCellValue(82, 5): Punto14CA(2) = 0
Punto15CA(0) = GetCellValue(84, 4): Punto15CA(1) = GetCellValue(85, 4): Punto15CA(2) = 0
Punto16CA(0) = GetCellValue(84, 5): Punto16CA(1) = GetCellValue(85, 5): Punto16CA(2) = 0

Punto17CA(0) = GetCellValue(87, 4): Punto17CA(1) = GetCellValue(88, 4): Punto17CA(2) = 0
Punto18CA(0) = GetCellValue(87, 5): Punto18CA(1) = GetCellValue(88, 5): Punto18CA(2) = 0
Punto19CA(0) = GetCellValue(87, 6): Punto19CA(1) = GetCellValue(88, 6): Punto19CA(2) = 0
Punto20CA(0) = GetCellValue(87, 7): Punto20CA(1) = GetCellValue(88, 7): Punto20CA(2) = 0

Punto21CA(0) = GetCellValue(72, 10): Punto21CA(1) = GetCellValue(73, 10): Punto21CA(2) = 0
Punto22CA(0) = GetCellValue(72, 11): Punto22CA(1) = GetCellValue(73, 11): Punto22CA(2) = 0
Punto23CA(0) = GetCellValue(72, 12): Punto23CA(1) = GetCellValue(73, 12): Punto23CA(2) = 0
Punto24CA(0) = GetCellValue(72, 13): Punto24CA(1) = GetCellValue(73, 13): Punto24CA(2) = 0

    'Dibujo sobre el corte transversal
Punto9CACT(0) = GetCellValue(135, 4): Punto9CACT(1) = GetCellValue(136, 4): Punto9CACT(2) = 0
Punto10CACT(0) = GetCellValue(135, 5): Punto10CACT(1) = GetCellValue(136, 5): Punto10CACT(2) = 0
Punto11CACT(0) = GetCellValue(135, 6): Punto11CACT(1) = GetCellValue(136, 6): Punto11CACT(2) = 0
Punto12CACT(0) = GetCellValue(135, 7): Punto12CACT(1) = GetCellValue(136, 7): Punto12CACT(2) = 0

'iniciando puntos de acotacines

PuntoA1CA(0) = GetCellValue(2, 16) + 5: PuntoA1CA(1) = GetCellValue(73, 4) - 5: PuntoA1CA(2) = 0
PuntoA2CA(0) = 0: PuntoA2CA(1) = GetCellValue(73, 4) - 5: PuntoA2CA(2) = 0
PuntoA3CA(0) = GetCellValue(2, 16) + 5: PuntoA3CA(1) = GetCellValue(73, 4) - 10: PuntoA3CA(2) = 0

PuntoA4CA(0) = GetCellValue(2, 16) - 5: PuntoA4CA(1) = GetCellValue(76, 4) - 8: PuntoA4CA(2) = 0
PuntoA5CA(0) = GetCellValue(2, 16) + 5: PuntoA5CA(1) = GetCellValue(76, 4) - 5: PuntoA5CA(2) = 0
PuntoA6CA(0) = 0: PuntoA6CA(1) = GetCellValue(76, 4) - 5: PuntoA6CA(2) = 0

PuntoA7CA(0) = -5: PuntoA7CA(1) = GetCellValue(73, 12) + 5: PuntoA7CA(2) = 0

PuntoA8CA(0) = GetCellValue(75, 7) - 8: PuntoA8CA(1) = GetCellValue(73, 12) - 5: PuntoA8CA(2) = 0
PuntoA9CA(0) = GetCellValue(75, 7) - 5: PuntoA9CA(1) = GetCellValue(73, 12) + 5: PuntoA9CA(2) = 0
PuntoA10CA(0) = GetCellValue(75, 7) - 5: PuntoA10CA(1) = 0: PuntoA10CA(2) = 0

'Posicion texto cotas sobre corte transversal
PuntoA5CACT(0) = GetCellValue(2, 16) + 5: PuntoA5CACT(1) = GetCellValue(136, 6) + 5: PuntoA5CACT(2) = 0
PuntoA9CACT(0) = GetCellValue(75, 7): PuntoA9CACT(1) = GetCellValue(136, 10): PuntoA9CACT(2) = 0

'iniciando puntos de falsos de acotaciones
'acotacion lado A
Falso1_1CA(0) = GetCellValue(72, 4): Falso1_1CA(1) = GetCellValue(73, 4) - 10: Falso1_1CA(2) = 0
Falso1_2CA(0) = GetCellValue(72, 5): Falso1_2CA(1) = GetCellValue(73, 5) - 10: Falso1_2CA(2) = 0
'acotacion lado B
Falso1_5CA(0) = GetCellValue(72, 4) - 5: Falso1_5CA(1) = GetCellValue(73, 4): Falso1_5CA(2) = 0
Falso1_7CA(0) = GetCellValue(72, 7) - 5: Falso1_7CA(1) = GetCellValue(73, 7): Falso1_7CA(2) = 0
'acotacion as3izq
Falso1_8CA(0) = GetCellValue(72, 4): Falso1_8CA(1) = GetCellValue(73, 4) - 5: Falso1_8CA(2) = 0
Falso1_10CA(0) = GetCellValue(72, 4) + GetCellValue(86, 9): Falso1_10CA(1) = GetCellValue(73, 4) - 5: Falso1_10CA(2) = 0
'acotacion as3der
Falso2_10CA(0) = GetCellValue(72, 5): Falso2_10CA(1) = GetCellValue(73, 5) - 5: Falso2_10CA(2) = 0
Falso1_12CA(0) = GetCellValue(72, 5) - GetCellValue(86, 9): Falso1_12CA(1) = GetCellValue(73, 5) - 5: Falso1_12CA(2) = 0
'acotacion columna vertical
Falso3_10CA(0) = GetCellValue(75, 7) - 8: Falso3_10CA(1) = GetCellValue(76, 7): Falso3_10CA(2) = 0
Falso2_12CA(0) = GetCellValue(75, 7) - 5: Falso2_12CA(1) = GetCellValue(79, 7): Falso2_12CA(2) = 0
Falso1_11CA(0) = GetCellValue(75, 7) - 5: Falso1_11CA(1) = GetCellValue(79, 4): Falso1_11CA(2) = 0
Falso2_1CA(0) = GetCellValue(75, 7) - 8: Falso2_1CA(1) = GetCellValue(76, 4): Falso2_1CA(2) = 0
'acotacion columna horizontal
Falso5_1CA(0) = GetCellValue(75, 4): Falso5_1CA(1) = GetCellValue(76, 4) - 8: Falso5_1CA(2) = 0
Falso9_1CA(0) = GetCellValue(78, 4): Falso9_1CA(1) = GetCellValue(76, 4) - 5: Falso9_1CA(2) = 0
Falso10_1CA(0) = GetCellValue(78, 5): Falso10_1CA(1) = GetCellValue(76, 4) - 5: Falso10_1CA(2) = 0
Falso6_1CA(0) = GetCellValue(75, 5): Falso6_1CA(1) = GetCellValue(76, 4) - 8: Falso6_1CA(2) = 0

'Acotacion columna sobre corte transversal
'horizontal
Falso9_1CACT(0) = GetCellValue(135, 6): Falso9_1CACT(1) = GetCellValue(136, 6) + 5: Falso9_1CACT(2) = 0
Falso10_1CACT(0) = GetCellValue(135, 7): Falso10_1CACT(1) = GetCellValue(136, 7) + 5: Falso10_1CACT(2) = 0
'vertical
Falso2_12CACT(0) = GetCellValue(135, 7) - 5: Falso2_12CACT(1) = GetCellValue(136, 7): Falso2_12CACT(2) = 0
Falso1_11CACT(0) = GetCellValue(135, 7) - 5: Falso1_11CACT(1) = GetCellValue(136, 4): Falso1_11CACT(2) = 0


' Creación de la líneas zapata
Set Linea1CA = ThisDrawing.ModelSpace.AddLine(Punto1CA, Punto2CA)
Set Linea2CA = ThisDrawing.ModelSpace.AddLine(Punto2CA, Punto3CA)
Set Linea3CA = ThisDrawing.ModelSpace.AddLine(Punto3CA, Punto4CA)
Set Linea4CA = ThisDrawing.ModelSpace.AddLine(Punto4CA, Punto1CA)

Set Linea5CA = ThisDrawing.ModelSpace.AddLine(Punto5CA, Punto6CA)
Set Linea6CA = ThisDrawing.ModelSpace.AddLine(Punto6CA, Punto7CA)
Set Linea7CA = ThisDrawing.ModelSpace.AddLine(Punto7CA, Punto8CA)
Set Linea8CA = ThisDrawing.ModelSpace.AddLine(Punto8CA, Punto5CA)

Set Linea9CA = ThisDrawing.ModelSpace.AddLine(Punto9CA, Punto10CA)
Set Linea10CA = ThisDrawing.ModelSpace.AddLine(Punto10CA, Punto11CA)
Set Linea11CA = ThisDrawing.ModelSpace.AddLine(Punto11CA, Punto12CA)
Set Linea12CA = ThisDrawing.ModelSpace.AddLine(Punto12CA, Punto9CA)

Set Linea13CA = ThisDrawing.ModelSpace.AddLine(Punto17CA, Punto18CA)
Set Linea14CA = ThisDrawing.ModelSpace.AddLine(Punto19CA, Punto20CA)
Set Linea15CA = ThisDrawing.ModelSpace.AddLine(Punto1CA, Punto5CA)
Set Linea16CA = ThisDrawing.ModelSpace.AddLine(Punto2CA, Punto6CA)
Set Linea17CA = ThisDrawing.ModelSpace.AddLine(Punto3CA, Punto7CA)
Set Linea18CA = ThisDrawing.ModelSpace.AddLine(Punto4CA, Punto8CA)



Set LineaEje1CA = ThisDrawing.ModelSpace.AddLine(Punto21CA, Punto22CA)
Set LineaEje2CA = ThisDrawing.ModelSpace.AddLine(Punto23CA, Punto24CA)

LineaEje1CA.Layer = "ejes"
LineaEje2CA.Layer = "ejes"

    'Dibujo sobre el corte transversal
Set Linea9CACT = ThisDrawing.ModelSpace.AddLine(Punto9CACT, Punto10CACT)
Set Linea10CACT = ThisDrawing.ModelSpace.AddLine(Punto10CACT, Punto11CACT)
Set Linea11CACT = ThisDrawing.ModelSpace.AddLine(Punto11CACT, Punto12CACT)
Set Linea12CACT = ThisDrawing.ModelSpace.AddLine(Punto12CACT, Punto9CACT)

'creacion de circulo para eje
centro1CA(0) = GetCellValue(72, 10): centro1CA(1) = GetCellValue(73, 10) + 5: centro1CA(2) = 0
centro2CA(0) = GetCellValue(72, 11): centro2CA(1) = GetCellValue(73, 11) - 5: centro2CA(2) = 0
centro3CA(0) = GetCellValue(72, 12) - 5: centro3CA(1) = GetCellValue(73, 12): centro3CA(2) = 0
centro4CA(0) = GetCellValue(72, 13) + 5: centro4CA(1) = GetCellValue(73, 13): centro4CA(2) = 0

Set circulo1CA = ThisDrawing.ModelSpace.AddCircle(centro1CA, 5)
Set circulo2CA = ThisDrawing.ModelSpace.AddCircle(centro2CA, 5)
Set circulo3CA = ThisDrawing.ModelSpace.AddCircle(centro3CA, 5)
Set circulo4CA = ThisDrawing.ModelSpace.AddCircle(centro4CA, 5)

'creacion de texto
PuntoTexto1CA(0) = GetCellValue(72, 14): PuntoTexto1CA(1) = GetCellValue(73, 14): PuntoTexto1CA(2) = 0
PuntoTexto2CA(0) = GetCellValue(72, 15): PuntoTexto2CA(1) = GetCellValue(73, 15): PuntoTexto2CA(2) = 0
PuntoTexto3CA(0) = GetCellValue(72, 16): PuntoTexto3CA(1) = GetCellValue(73, 16): PuntoTexto3CA(2) = 0
PuntoTexto4CA(0) = GetCellValue(72, 17): PuntoTexto4CA(1) = GetCellValue(73, 17): PuntoTexto4CA(2) = 0



Set textocorteA1CA = ThisDrawing.ModelSpace.AddText(textoY, PuntoTexto1CA, AltextEje)
Set textocorteA2CA = ThisDrawing.ModelSpace.AddText(textoY, PuntoTexto2CA, AltextEje)
Set textocorteB1CA = ThisDrawing.ModelSpace.AddText(textoX, PuntoTexto3CA, AltextEje)
Set textocorteB2CA = ThisDrawing.ModelSpace.AddText(textoX, PuntoTexto4CA, AltextEje)

'#####################################################DESDE AQUI ############################################NO HAY ESTO
'creacion de sombreado---------------------------------------------------------------------
'Dim hatchObj As AcadHatch
 ' Dim patternName As String
  'Dim PatternType As Long
  'Dim bAssociativity As Boolean

  ' Define the hatch
 ' patternName = "Gravel"
  'PatternType = 0
  'bAssociativity = True

  ' Create the associative Hatch object
  'Set hatchObj = ThisDrawing.ModelSpace.AddHatch(PatternType, patternName, bAssociativity)

  ' Create the outer boundary for the hatch. (a circle)
 ' Dim outerLoop(0 To 3) As AcadEntity
  'Dim center(0 To 2) As Double
 ' Dim radius As Double
'  center(0) = 3: center(1) = 3: center(2) = 0
'  radius = 1
'  Set outerLoop(0) = ThisDrawing.ModelSpace.AddLine(Punto1, Punto2)
'  Set outerLoop(1) = ThisDrawing.ModelSpace.AddLine(Punto2, Punto3)
'  Set outerLoop(2) = ThisDrawing.ModelSpace.AddLine(Punto12, Punto1)
''  Set outerLoop(3) = ThisDrawing.ModelSpace.AddLine(Punto12, Punto3)


  ' Append the outer boundary to the hatch
  ' object, and display the hatch
 ' hatchObj.AppendOuterLoop (outerLoop)
 ' hatchObj.Evaluate
 ' hatchObj.PatternScale = 10
 '
 ' ThisDrawing.Regen True
'##################################################HASTA  AQUI############################################## NO HAY ESTO

Rot = 90
'creacion de cotas---------------------------------------------------------------------
Set Acot1CA = ThisDrawing.ModelSpace.AddDimRotated(Falso1_8CA, Falso1_10CA, PuntoA1CA, 0)
Set Acot2CA = ThisDrawing.ModelSpace.AddDimRotated(Falso2_10CA, Falso1_12CA, PuntoA2CA, 0)
Set Acot3CA = ThisDrawing.ModelSpace.AddDimRotated(Falso1_1CA, Falso1_2CA, PuntoA3CA, 0)

Set Acot4CA = ThisDrawing.ModelSpace.AddDimRotated(Falso5_1CA, Falso6_1CA, PuntoA4CA, 0)
'Set Acot4CA = ThisDrawing.ModelSpace.AddDimRotated(Falso9_1CA, Falso5_1CA, PuntoA4CA, 0)
Set Acot5CA = ThisDrawing.ModelSpace.AddDimRotated(Falso9_1CA, Falso10_1CA, PuntoA5CA, 0)
'Set Acot6CA = ThisDrawing.ModelSpace.AddDimRotated(Falso10_1CA, Falso6_1CA, PuntoA6CA, 0)

Set Acot7CA = ThisDrawing.ModelSpace.AddDimRotated(Falso1_5CA, Falso1_7CA, PuntoA7CA, Rot * 3.141592 / 180)

Set Acot8CA = ThisDrawing.ModelSpace.AddDimRotated(Falso2_1CA, Falso3_10CA, PuntoA8CA, Rot * 3.141592 / 180)
'Set Acot8CA = ThisDrawing.ModelSpace.AddDimRotated(Falso2_12CA, Falso3_10CA, PuntoA8CA, Rot * 3.141592 / 180)
Set Acot9CA = ThisDrawing.ModelSpace.AddDimRotated(Falso2_12CA, Falso1_11CA, PuntoA9CA, Rot * 3.141592 / 180)
'Set Acot10CA = ThisDrawing.ModelSpace.AddDimRotated(Falso2_1CA, Falso1_11CA, PuntoA10CA, Rot * 3.141592 / 180)

Set Acot11CA = ThisDrawing.ModelSpace.AddDimRotated(Falso1_10CA, Falso1_12CA, PuntoA1CA, 0)

'Acotaciones sobre el corte transversal

Set Acot5CACT = ThisDrawing.ModelSpace.AddDimRotated(Falso9_1CACT, Falso10_1CACT, PuntoA5CACT, 0)
Set Acot9CACT = ThisDrawing.ModelSpace.AddDimRotated(Falso2_12CACT, Falso1_11CACT, PuntoA9CACT, Rot * 3.141592 / 180)

Acot3CA.TextPosition = PuntoA3CA
Acot11CA.TextPosition = PuntoA1CA
Acot7CA.TextPosition = PuntoA7CA
Acot5CA.TextPosition = PuntoA5CA
Acot9CA.TextPosition = PuntoA9CA
Acot4CA.TextPosition = PuntoA4CA
Acot8CA.TextPosition = PuntoA8CA

Acot5CACT.TextPosition = PuntoA5CACT
Acot9CACT.TextPosition = PuntoA9CACT


'altura de texto de acotaciones
'Dim Altx As Integer

Altx = 1
Acot1CA.TextHeight = Altx
Acot2CA.TextHeight = Altx
Acot3CA.TextHeight = Altx
Acot4CA.TextHeight = Altx
Acot5CA.TextHeight = Altx
'Acot6CA.TextHeight = Altx
Acot7CA.TextHeight = Altx
Acot8CA.TextHeight = Altx
Acot9CA.TextHeight = Altx
'Acot10CA.TextHeight = Altx
Acot11CA.TextHeight = Altx


Acot5CACT.TextHeight = Altx
Acot9CACT.TextHeight = Altx

'rotacion de texto
'Dim Rotx As Double

Rotx = Rot * 3.141592 / 180
Acot7CA.TextRotation = Rotx

Acot8CA.TextRotation = Rotx
Acot9CA.TextRotation = Rotx
Acot9CACT.TextRotation = Rotx
'Acot10CA.TextRotation = Rotx * 0
'Acot4CA.TextRotation = Rotx * 0
'Acot6CA.TextRotation = Rotx

'tamaño de flecha
'Dim Flex As Double

Flex = 0.5

Acot1CA.ArrowheadSize = Flex
Acot2CA.ArrowheadSize = Flex
Acot3CA.ArrowheadSize = Flex
Acot4CA.ArrowheadSize = Flex
Acot5CA.ArrowheadSize = Flex
'Acot6CA.ArrowheadSize = Flex
Acot7CA.ArrowheadSize = Flex
Acot8CA.ArrowheadSize = Flex
Acot9CA.ArrowheadSize = Flex
'Acot10CA.ArrowheadSize = Flex
Acot11CA.ArrowheadSize = Flex
Acot5CACT.ArrowheadSize = Flex
Acot9CACT.ArrowheadSize = Flex



Acot1CA.Layer = "acotaciones"
Acot2CA.Layer = "acotaciones"
Acot3CA.Layer = "acotaciones"
Acot4CA.Layer = "acotaciones"
Acot5CA.Layer = "acotaciones"
'Acot6CA.Layer = "acotaciones"
Acot7CA.Layer = "acotaciones"
Acot8CA.Layer = "acotaciones"
Acot9CA.Layer = "acotaciones"
'Acot10CA.Layer = "acotaciones"
Acot11CA.Layer = "acotaciones"

Acot5CACT.Layer = "acotaciones"
Acot9CACT.Layer = "acotaciones"


If CellAs3 = 0 Then
Acot1CA.Delete
Acot2CA.Delete
Acot3CA.Delete
End If
'Acot6CA.Delete

'fin de perfil transversal zapata ***************************************
'Dibujo de acero de refuerzo longitudinal
'1)Dibujo lineas de acero
'Dim PuntoAcero13CA(0 To 2) As Double
'Dim PuntoAcero14CA(0 To 2) As Double
'Dim PuntoAcero15CA(0 To 2) As Double
'Dim PuntoAcero16CA(0 To 2) As Double
'Dim PuntoAcero17CA(0 To 2) As Double
'Dim PuntoAcero18CA(0 To 2) As Double


'iniciando puntos acero

'PuntoAcero1(0) = GetCellValue(5, 4): PuntoAcero1(1) = GetCellValue(6, 4): PuntoAcero1(2) = 0
'PuntoAcero2(0) = GetCellValue(5, 5): PuntoAcero2(1) = GetCellValue(6, 5): PuntoAcero2(2) = 0
'PuntoAcero4(0) = GetCellValue(5, 7): PuntoAcero4(1) = GetCellValue(6, 7): PuntoAcero4(2) = 0
'PuntoAcero5(0) = GetCellValue(5, 8): PuntoAcero5(1) = GetCellValue(6, 8): PuntoAcero5(2) = 0
'PuntoAcero7(0) = GetCellValue(5, 10): PuntoAcero7(1) = GetCellValue(6, 10): PuntoAcero7(2) = 0
'PuntoAcero8(0) = GetCellValue(5, 11): PuntoAcero8(1) = GetCellValue(6, 11): PuntoAcero8(2) = 0

'iniciando lineas de acero

'Aceros As1 As2 As3

Set lineaAcero1CA = ThisDrawing.ModelSpace.AddLine(Punto13CA, Punto14CA)
Set lineaAcero2CA = ThisDrawing.ModelSpace.AddLine(Punto15CA, Punto16CA)

Set lineaAcero3CA = ThisDrawing.ModelSpace.AddLine(Punto17CA, Punto18CA)
Set lineaAcero4CA = ThisDrawing.ModelSpace.AddLine(Punto19CA, Punto20CA)



lineaAcero1CA.Layer = CapaAc
lineaAcero2CA.Layer = CapaAc
lineaAcero3CA.Layer = CapaAc
lineaAcero4CA.Layer = CapaAc

If CellAs3 = 0 Then
lineaAcero3CA.Delete
lineaAcero4CA.Delete
End If

'Vista en planta acero de estribo-----------------------------------------------------------------------------------------------------
'Vista en planta acero de estribo sobre corte transversal-----------------------------------------------------------------------------------------------------
'dobles de acero estribo
'Lineas estribos

'iniciando puntos

Punto9CA(0) = GetCellValue(78, 4): Punto9CA(1) = GetCellValue(79, 4): Punto9CA(2) = 0
Punto10CA(0) = GetCellValue(78, 5): Punto10CA(1) = GetCellValue(79, 5): Punto10CA(2) = 0
Punto11CA(0) = GetCellValue(78, 6): Punto11CA(1) = GetCellValue(79, 6): Punto11CA(2) = 0
Punto12CA(0) = GetCellValue(78, 7): Punto12CA(1) = GetCellValue(79, 7): Punto12CA(2) = 0

'Iniciando puntos de estribo

puntoEstribCA1(0) = GetCellValue(78, 4) + 4 + GetCellValue(76, 9) + 1: puntoEstribCA1(1) = GetCellValue(79, 4) + 4: puntoEstribCA1(2) = 0
puntoEstribCA11(0) = GetCellValue(78, 4) + 4: puntoEstribCA11(1) = GetCellValue(79, 4) + 4 + GetCellValue(76, 9) + 1: puntoEstribCA11(2) = 0
puntoEstribCA12(0) = GetCellValue(78, 4) + 4 + GetCellValue(76, 9) + 1: puntoEstribCA12(1) = GetCellValue(79, 4) + 4 + GetCellValue(76, 9) + 1: puntoEstribCA12(2) = 0

puntoEstribCA2(0) = GetCellValue(78, 5) - 4 - GetCellValue(76, 9) - 1: puntoEstribCA2(1) = GetCellValue(79, 5) + 4: puntoEstribCA2(2) = 0
puntoEstribCA3(0) = GetCellValue(78, 5) - 4 - GetCellValue(76, 9) - 1: puntoEstribCA3(1) = GetCellValue(79, 5) + 4 + GetCellValue(76, 9) + 1: puntoEstribCA3(2) = 0
puntoEstribCA4(0) = GetCellValue(78, 5) - 4: puntoEstribCA4(1) = GetCellValue(79, 5) + 4 + GetCellValue(76, 9) + 1: puntoEstribCA4(2) = 0

puntoEstribCA5(0) = GetCellValue(78, 6) - 4: puntoEstribCA5(1) = GetCellValue(79, 6) - 4 - GetCellValue(76, 9) - 1: puntoEstribCA5(2) = 0
puntoEstribCA6(0) = GetCellValue(78, 6) - 4 - GetCellValue(76, 9) - 1: puntoEstribCA6(1) = GetCellValue(79, 6) - 4 - GetCellValue(76, 9) - 1: puntoEstribCA6(2) = 0
puntoEstribCA7(0) = GetCellValue(78, 6) - 4 - GetCellValue(76, 9) - 1: puntoEstribCA7(1) = GetCellValue(79, 6) - 4: puntoEstribCA7(2) = 0

puntoEstribCA8(0) = GetCellValue(78, 7) + 4 + GetCellValue(76, 9) + 1: puntoEstribCA8(1) = GetCellValue(79, 7) - 4: puntoEstribCA8(2) = 0
puntoEstribCA9(0) = GetCellValue(78, 7) + 4 + GetCellValue(76, 9) + 1: puntoEstribCA9(1) = GetCellValue(79, 7) - 4 - GetCellValue(76, 9) - 1: puntoEstribCA9(2) = 0
puntoEstribCA10(0) = GetCellValue(78, 7) + 4: puntoEstribCA10(1) = GetCellValue(79, 7) - 4 - GetCellValue(76, 9) - 1: puntoEstribCA10(2) = 0

puntoDobles8(0) = GetCellValue(78, 7) + 4 + GetCellValue(76, 9) + 1 + GetCellValue(72, 9): puntoDobles8(1) = GetCellValue(79, 7) - 4 - GetCellValue(72, 9): puntoDobles8(2) = 0
puntoDobles10(0) = GetCellValue(78, 7) + 4 + GetCellValue(72, 9): puntoDobles10(1) = GetCellValue(79, 7) - 4 - GetCellValue(76, 9) - 1 - GetCellValue(72, 9): puntoDobles10(2) = 0

'Iniciando puntos de estribo sobre el corte transversal

puntoEstribCA1CT(0) = GetCellValue(135, 4) + 4 + GetCellValue(76, 9) + 1: puntoEstribCA1CT(1) = GetCellValue(136, 4) + 4: puntoEstribCA1CT(2) = 0
puntoEstribCA11CT(0) = GetCellValue(135, 4) + 4: puntoEstribCA11CT(1) = GetCellValue(136, 4) + 4 + GetCellValue(76, 9) + 1: puntoEstribCA11CT(2) = 0
puntoEstribCA12CT(0) = GetCellValue(135, 4) + 4 + GetCellValue(76, 9) + 1: puntoEstribCA12CT(1) = GetCellValue(136, 4) + 4 + GetCellValue(76, 9) + 1: puntoEstribCA12CT(2) = 0

puntoEstribCA2CT(0) = GetCellValue(135, 5) - 4 - GetCellValue(76, 9) - 1: puntoEstribCA2CT(1) = GetCellValue(136, 5) + 4: puntoEstribCA2CT(2) = 0
puntoEstribCA3CT(0) = GetCellValue(135, 5) - 4 - GetCellValue(76, 9) - 1: puntoEstribCA3CT(1) = GetCellValue(136, 5) + 4 + GetCellValue(76, 9) + 1: puntoEstribCA3CT(2) = 0
puntoEstribCA4CT(0) = GetCellValue(135, 5) - 4: puntoEstribCA4CT(1) = GetCellValue(136, 5) + 4 + GetCellValue(76, 9) + 1: puntoEstribCA4CT(2) = 0

puntoEstribCA5CT(0) = GetCellValue(135, 6) - 4: puntoEstribCA5CT(1) = GetCellValue(136, 6) - 4 - GetCellValue(76, 9) - 1: puntoEstribCA5CT(2) = 0
puntoEstribCA6CT(0) = GetCellValue(135, 6) - 4 - GetCellValue(76, 9) - 1: puntoEstribCA6CT(1) = GetCellValue(136, 6) - 4 - GetCellValue(76, 9) - 1: puntoEstribCA6CT(2) = 0
puntoEstribCA7CT(0) = GetCellValue(135, 6) - 4 - GetCellValue(76, 9) - 1: puntoEstribCA7CT(1) = GetCellValue(136, 6) - 4: puntoEstribCA7CT(2) = 0

puntoEstribCA8CT(0) = GetCellValue(135, 7) + 4 + GetCellValue(76, 9) + 1: puntoEstribCA8CT(1) = GetCellValue(136, 7) - 4: puntoEstribCA8CT(2) = 0
puntoEstribCA9CT(0) = GetCellValue(135, 7) + 4 + GetCellValue(76, 9) + 1: puntoEstribCA9CT(1) = GetCellValue(136, 7) - 4 - GetCellValue(76, 9) - 1: puntoEstribCA9CT(2) = 0
puntoEstribCA10CT(0) = GetCellValue(135, 7) + 4: puntoEstribCA10CT(1) = GetCellValue(136, 7) - 4 - GetCellValue(76, 9) - 1: puntoEstribCA10CT(2) = 0

puntoDobles8CT(0) = GetCellValue(135, 7) + 4 + GetCellValue(76, 9) + 1 + GetCellValue(72, 9): puntoDobles8CT(1) = GetCellValue(136, 7) - 4 - GetCellValue(72, 9): puntoDobles8CT(2) = 0
puntoDobles10CT(0) = GetCellValue(135, 7) + 4 + GetCellValue(72, 9): puntoDobles10CT(1) = GetCellValue(136, 7) - 4 - GetCellValue(76, 9) - 1 - GetCellValue(72, 9): puntoDobles10CT(2) = 0

'1) Dibujo deestribo
    'Lineas estribo

Set LineaEstrib1 = ThisDrawing.ModelSpace.AddLine(puntoEstribCA1, puntoEstribCA2)
Set LineaEstrib2 = ThisDrawing.ModelSpace.AddLine(puntoEstribCA4, puntoEstribCA5)
Set LineaEstrib3 = ThisDrawing.ModelSpace.AddLine(puntoEstribCA7, puntoEstribCA8)
Set LineaEstrib4 = ThisDrawing.ModelSpace.AddLine(puntoEstribCA10, puntoEstribCA11)

LineaEstrib1.Layer = CapaAc
LineaEstrib2.Layer = CapaAc
LineaEstrib3.Layer = CapaAc
LineaEstrib4.Layer = CapaAc

     'Dobles de estribo
Set LineaEstrib5 = ThisDrawing.ModelSpace.AddLine(puntoEstribCA8, puntoDobles8)
Set LineaEstrib6 = ThisDrawing.ModelSpace.AddLine(puntoEstribCA10, puntoDobles10)

LineaEstrib5.Layer = CapaAc
LineaEstrib6.Layer = CapaAc

    'Lineas estribo sobre corte transversal
    
Set LineaEstrib1CT = ThisDrawing.ModelSpace.AddLine(puntoEstribCA1CT, puntoEstribCA2CT)
Set LineaEstrib2CT = ThisDrawing.ModelSpace.AddLine(puntoEstribCA4CT, puntoEstribCA5CT)
Set LineaEstrib3CT = ThisDrawing.ModelSpace.AddLine(puntoEstribCA7CT, puntoEstribCA8CT)
Set LineaEstrib4CT = ThisDrawing.ModelSpace.AddLine(puntoEstribCA10CT, puntoEstribCA11CT)

LineaEstrib1CT.Layer = CapaAc
LineaEstrib2CT.Layer = CapaAc
LineaEstrib3CT.Layer = CapaAc
LineaEstrib4CT.Layer = CapaAc

     'Dobles de estribo
Set LineaEstrib5CT = ThisDrawing.ModelSpace.AddLine(puntoEstribCA8CT, puntoDobles8CT)
Set LineaEstrib6CT = ThisDrawing.ModelSpace.AddLine(puntoEstribCA10CT, puntoDobles10CT)

LineaEstrib5CT.Layer = CapaAc
LineaEstrib6CT.Layer = CapaAc
    
'2) Dibujo del arco del acero

'arco izquierda abajo
RadioArcEstrib1 = GetCellValue(76, 9) + 1
CentroArcEstrib1(0) = GetCellValue(78, 4) + 4 + RadioArcEstrib1: CentroArcEstrib1(1) = GetCellValue(79, 4) + 4 + RadioArcEstrib1: CentroArcEstrib1(2) = 0
StartangleEstrib1 = 180 * 3.141592 / 180
EndangleEstrib1 = 270 * 3.141592 / 180

Set NewarcObjEstrib1 = ThisDrawing.ModelSpace.AddArc(CentroArcEstrib1, RadioArcEstrib1, StartangleEstrib1, EndangleEstrib1)
NewarcObjEstrib1.Layer = CapaAc
NewarcObjEstrib1.Update

    'Dibujo arriba del corte transversal
CentroArcEstrib1CT(0) = GetCellValue(135, 4) + 4 + RadioArcEstrib1: CentroArcEstrib1CT(1) = GetCellValue(136, 4) + 4 + RadioArcEstrib1: CentroArcEstrib1CT(2) = 0
Set NewarcObjEstrib1CT = ThisDrawing.ModelSpace.AddArc(CentroArcEstrib1CT, RadioArcEstrib1, StartangleEstrib1, EndangleEstrib1)
NewarcObjEstrib1CT.Layer = CapaAc


'arco derecha abajo
CentroArcEstrib2(0) = GetCellValue(78, 5) - 4 - RadioArcEstrib1: CentroArcEstrib2(1) = GetCellValue(79, 5) + 4 + RadioArcEstrib1: CentroArcEstrib2(2) = 0

RadioArcEstrib2 = RadioArcEstrib1
StartangleEstrib2 = 270 * 3.141592 / 180
EndangleEstrib2 = 360 * 3.141592 / 180

Set NewarcObjEstrib2 = ThisDrawing.ModelSpace.AddArc(CentroArcEstrib2, RadioArcEstrib2, StartangleEstrib2, EndangleEstrib2)
NewarcObjEstrib2.Layer = CapaAc
NewarcObjEstrib2.Update
'Dibujo arriba del corte transversal
CentroArcEstrib2CT(0) = GetCellValue(135, 5) - 4 - RadioArcEstrib1: CentroArcEstrib2CT(1) = GetCellValue(136, 5) + 4 + RadioArcEstrib1: CentroArcEstrib2CT(2) = 0
Set NewarcObjEstrib2CT = ThisDrawing.ModelSpace.AddArc(CentroArcEstrib2CT, RadioArcEstrib2, StartangleEstrib2, EndangleEstrib2)
NewarcObjEstrib2CT.Layer = CapaAc

'arco Derecha arriba
CentroArcEstrib3(0) = GetCellValue(78, 6) - 4 - RadioArcEstrib1: CentroArcEstrib3(1) = GetCellValue(79, 6) - 4 - RadioArcEstrib1: CentroArcEstrib3(2) = 0
RadioArcEstrib3 = RadioArcEstrib1
StartangleEstrib3 = 0 * 3.141592 / 180
EndangleEstrib3 = 90 * 3.141592 / 180

Set NewarcObjEstrib3 = ThisDrawing.ModelSpace.AddArc(CentroArcEstrib3, RadioArcEstrib3, StartangleEstrib3, EndangleEstrib3)
NewarcObjEstrib3.Layer = CapaAc
NewarcObjEstrib3.Update

    'Dibujo arriba del corte transversal
CentroArcEstrib3CT(0) = GetCellValue(135, 6) - 4 - RadioArcEstrib1: CentroArcEstrib3CT(1) = GetCellValue(136, 6) - 4 - RadioArcEstrib1: CentroArcEstrib3CT(2) = 0
Set NewarcObjEstrib3CT = ThisDrawing.ModelSpace.AddArc(CentroArcEstrib3CT, RadioArcEstrib3, StartangleEstrib3, EndangleEstrib3)
NewarcObjEstrib3CT.Layer = CapaAc

'arco izquierda arriba

CentroArcEstrib4(0) = GetCellValue(78, 7) + 4 + RadioArcEstrib1: CentroArcEstrib4(1) = GetCellValue(79, 7) - 4 - RadioArcEstrib1: CentroArcEstrib4(2) = 0
RadioArcEstrib4 = RadioArcEstrib1
StartangleEstrib4 = 90 * 3.141592 / 180
EndangleEstrib4 = 180 * 3.141592 / 180

Set NewarcObjEstrib4 = ThisDrawing.ModelSpace.AddArc(CentroArcEstrib4, RadioArcEstrib4, StartangleEstrib4, EndangleEstrib4)
NewarcObjEstrib4.Layer = CapaAc
NewarcObjEstrib4.Update

    'Dibujo arriba del corte transversal
CentroArcEstrib4CT(0) = GetCellValue(135, 7) + 4 + RadioArcEstrib1: CentroArcEstrib4CT(1) = GetCellValue(136, 7) - 4 - RadioArcEstrib1: CentroArcEstrib4CT(2) = 0
Set NewarcObjEstrib4CT = ThisDrawing.ModelSpace.AddArc(CentroArcEstrib4CT, RadioArcEstrib4, StartangleEstrib4, EndangleEstrib4)
NewarcObjEstrib4CT.Layer = CapaAc


'3) Dibujo de aceros columna corte en planta
'barras esquinas
  ' Define the hatch
  patternNameEsq = "SOLID"
  PatternTypeEsq = 0
  bAssociativityEsq = True

  ' Create the associative Hatch object
  Set RellenoEsq1 = ThisDrawing.ModelSpace.AddHatch(PatternTypeEsq, patternNameEsq, bAssociativityEsq)
  Set RellenoEsq2 = ThisDrawing.ModelSpace.AddHatch(PatternTypeEsq, patternNameEsq, bAssociativityEsq)
  Set RellenoEsq3 = ThisDrawing.ModelSpace.AddHatch(PatternTypeEsq, patternNameEsq, bAssociativityEsq)
  Set RellenoEsq4 = ThisDrawing.ModelSpace.AddHatch(PatternTypeEsq, patternNameEsq, bAssociativityEsq)

  ' Create the outer loop for the hatch.
   RadioEsq = GetCellValue(76, 9)
     
  Set CirculoEsq1(0) = ThisDrawing.ModelSpace.AddCircle(CentroArcEstrib1, RadioEsq)
  Set CirculoEsq2(0) = ThisDrawing.ModelSpace.AddCircle(CentroArcEstrib2, RadioEsq)
  Set CirculoEsq3(0) = ThisDrawing.ModelSpace.AddCircle(CentroArcEstrib3, RadioEsq)
  Set CirculoEsq4(0) = ThisDrawing.ModelSpace.AddCircle(CentroArcEstrib4, RadioEsq)

RellenoEsq1.AppendOuterLoop (CirculoEsq1)
RellenoEsq2.AppendOuterLoop (CirculoEsq2)
RellenoEsq3.AppendOuterLoop (CirculoEsq3)
RellenoEsq4.AppendOuterLoop (CirculoEsq4)

RellenoEsq1.Evaluate
RellenoEsq2.Evaluate
RellenoEsq3.Evaluate
RellenoEsq4.Evaluate

    'DIBUJO SOBRE CORTE TRANSVERSAL
  Set CirculoEsq1CT(0) = ThisDrawing.ModelSpace.AddCircle(CentroArcEstrib1CT, RadioEsq)
  Set CirculoEsq2CT(0) = ThisDrawing.ModelSpace.AddCircle(CentroArcEstrib2CT, RadioEsq)
  Set CirculoEsq3CT(0) = ThisDrawing.ModelSpace.AddCircle(CentroArcEstrib3CT, RadioEsq)
  Set CirculoEsq4CT(0) = ThisDrawing.ModelSpace.AddCircle(CentroArcEstrib4CT, RadioEsq)

RellenoEsq1.AppendOuterLoop (CirculoEsq1CT)
RellenoEsq2.AppendOuterLoop (CirculoEsq2CT)
RellenoEsq3.AppendOuterLoop (CirculoEsq3CT)
RellenoEsq4.AppendOuterLoop (CirculoEsq4CT)


  'Barras derecha e izquierda---------------------------------------

  ' Define the hatch
  patternNameSecDer = "SOLID"
  PatternTypeSecDer = 0
  bAssociativitySecDer = True

  ' Create the associative Hatch object

  Set RellenoSecDer = ThisDrawing.ModelSpace.AddHatch(PatternTypeSecDer, patternNameSecDer, bAssociativitySecDer)

   
   ' Create the outer loop for the hatch.

iSecDerIzq = 0
iSecD_I = 1
SeparacionBarSecD_I = GetCellValue(169, 6)


SepCA = 4 + RadioEsq + 1

SeparacionSecD_I = (GetCellValue(78, 6) - SepCA) - (GetCellValue(78, 7) + SepCA)


 
For iSecDerIzq = 0 To 1

    For iSecD_I = 1 To GetCellValue(59, 1)

        CentroSecD_I(0) = GetCellValue(78, 7) + SepCA + (iSecDerIzq) * SeparacionSecD_I: CentroSecD_I(1) = GetCellValue(79, 7) - SepCA - iSecD_I * SeparacionBarSecD_I: CentroSecD_I(2) = 0
         RadioD_I = GetCellValue(76, 10)
         Set CirculoDerizq(0) = ThisDrawing.ModelSpace.AddCircle(CentroSecD_I, RadioD_I)
  
         RellenoSecDer.AppendOuterLoop (CirculoDerizq)

         RellenoSecDer.Evaluate


    Next
Next
     
'Dibujo de acero de columna sobre corte transversal

For iSecDerIzq = 0 To 1

    For iSecD_I = 1 To GetCellValue(59, 1)

        CentroSecD_I(0) = GetCellValue(135, 7) + SepCA + (iSecDerIzq) * SeparacionSecD_I: CentroSecD_I(1) = GetCellValue(136, 7) - SepCA - iSecD_I * SeparacionBarSecD_I: CentroSecD_I(2) = 0
         RadioD_I = GetCellValue(76, 10)
         Set CirculoDerizq(0) = ThisDrawing.ModelSpace.AddCircle(CentroSecD_I, RadioD_I)
  
         RellenoSecDer.AppendOuterLoop (CirculoDerizq)

         RellenoSecDer.Evaluate


    Next
Next

 
 'Barras Arriba y abajo ---------------------------------------

  ' Define the hatch
  patternNameSecAr_Ab = "SOLID"
  PatternTypeSecAr_Ab = 0
  bAssociativitySecAr_Ab = True

  ' Create the associative Hatch object

  Set RellenoSecAr_Ab = ThisDrawing.ModelSpace.AddHatch(PatternTypeSecAr_Ab, patternNameSecAr_Ab, bAssociativitySecAr_Ab)


  ' Create the outer loop for the hatch.

iSecAr_Ab_ejey = 0
iSecAr_Ab = 1
SeparacionBarSecAr_Ab = GetCellValue(168, 6)



SeparacionSecAr_Ab = (GetCellValue(79, 7) - SepCA) - (GetCellValue(79, 4) + SepCA)

   
For iSecAr_Ab_ejey = 0 To 1

    For iSecAr_Ab = 1 To GetCellValue(23, 1)

        CentroSecAr_Ab(0) = GetCellValue(78, 7) + SepCA + iSecAr_Ab * SeparacionBarSecAr_Ab: CentroSecAr_Ab(1) = GetCellValue(79, 7) - SepCA - (iSecAr_Ab_ejey) * SeparacionSecAr_Ab: CentroSecAr_Ab(2) = 0
          RadioAr_Ab = GetCellValue(76, 10)

        Set CirculoAr_Ab(0) = ThisDrawing.ModelSpace.AddCircle(CentroSecAr_Ab, RadioAr_Ab)
  
            RellenoSecAr_Ab.AppendOuterLoop (CirculoAr_Ab)

            RellenoSecAr_Ab.Evaluate

    Next
Next

'Dibujo de aceros arriba del corte transversal

For iSecAr_Ab_ejey = 0 To 1

    For iSecAr_Ab = 1 To GetCellValue(23, 1)

        CentroSecAr_Ab(0) = GetCellValue(135, 7) + SepCA + iSecAr_Ab * SeparacionBarSecAr_Ab: CentroSecAr_Ab(1) = GetCellValue(136, 7) - SepCA - (iSecAr_Ab_ejey) * SeparacionSecAr_Ab: CentroSecAr_Ab(2) = 0
          RadioAr_Ab = GetCellValue(76, 10)

        Set CirculoAr_Ab(0) = ThisDrawing.ModelSpace.AddCircle(CentroSecAr_Ab, RadioAr_Ab)
  
            RellenoSecAr_Ab.AppendOuterLoop (CirculoAr_Ab)

            RellenoSecAr_Ab.Evaluate

    Next
Next

Call CorteB_Transversal

End Sub

'----------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------
'----------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------
'----------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------
'----------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------

Public Sub CorteB_Transversal()

' Declaración de las variables
Dim Punto1B(0 To 2) As Double
Dim Punto2B(0 To 2) As Double
Dim Punto3B(0 To 2) As Double
Dim Punto4B(0 To 2) As Double
Dim Punto5B(0 To 2) As Double
Dim Punto6B(0 To 2) As Double
Dim Punto7B(0 To 2) As Double
Dim Punto8B(0 To 2) As Double
Dim Punto9B(0 To 2) As Double
Dim Punto10B(0 To 2) As Double
Dim Punto11B(0 To 2) As Double
Dim Punto12B(0 To 2) As Double

Dim PuntoEje1B(0 To 2) As Double
Dim PuntoEje2B(0 To 2) As Double

' Declaracion de distancias de las acotaciones
Dim PuntoB1(0 To 2) As Double
Dim PuntoB2(0 To 2) As Double
Dim PuntoB3(0 To 2) As Double
Dim PuntoB4(0 To 2) As Double
Dim PuntoB5(0 To 2) As Double
Dim PuntoB6(0 To 2) As Double
Dim PuntoB7(0 To 2) As Double
Dim PuntoB8(0 To 2) As Double
'declaraciones de puntos falsos para acotaciones
Dim Falso1_1B(0 To 2) As Double
Dim Falso1_2B(0 To 2) As Double
Dim Falso1_5B(0 To 2) As Double
Dim Falso1_7B(0 To 2) As Double
Dim Falso1_8B(0 To 2) As Double
Dim Falso1_10B(0 To 2) As Double
Dim Falso2_10B(0 To 2) As Double
Dim Falso1_12B(0 To 2) As Double
Dim Falso3_10B(0 To 2) As Double
Dim Falso2_12B(0 To 2) As Double
Dim Falso1_11B(0 To 2) As Double
Dim Falso2_1B(0 To 2) As Double



'declaracion variable altura de texto
'Dim Altx As Double
'declaracion variable rotacion de texto
'Dim Rotx As Double
'declaracion tamaño de flecha
'Dim Flex As Double

'Dim Rot As Double


'declaracion de lineas
Dim Linea1B As AcadLine
Dim Linea2B As AcadLine
Dim Linea3B As AcadLine
Dim Linea4B As AcadLine
Dim Linea5B As AcadLine
Dim Linea6B As AcadLine
Dim Linea7B As AcadLine
Dim Linea8B As AcadLine
Dim Linea9B As AcadLine
Dim Linea10B As AcadLine
Dim Linea11B As AcadLine
Dim Linea12B As AcadLine

Dim LineaEje1B As AcadLine
'solido
'Dim AreaSolida As AcadSolid


'declaracion de acotaciones

Dim Acot1B As AcadDimRotated
Dim Acot2B As AcadDimRotated
Dim Acot3B As AcadDimRotated
Dim Acot4B As AcadDimRotated
Dim Acot5B As AcadDimRotated
Dim Acot6B As AcadDimRotated
Dim Acot7B As AcadDimRotated
Dim Acot8B As AcadDimRotated

'conectando con excel
ExcelConnect

' Inicialización de los puntos extremos

'getcellvalue(row,colum)
Punto1B(0) = GetCellValue(38, 4): Punto1B(1) = GetCellValue(39, 4): Punto1B(2) = 0
Punto2B(0) = GetCellValue(38, 5): Punto2B(1) = GetCellValue(39, 5): Punto2B(2) = 0
Punto3B(0) = GetCellValue(38, 6): Punto3B(1) = GetCellValue(39, 6): Punto3B(2) = 0
Punto4B(0) = GetCellValue(38, 7): Punto4B(1) = GetCellValue(39, 7): Punto4B(2) = 0
Punto5B(0) = GetCellValue(38, 8): Punto5B(1) = GetCellValue(39, 8): Punto5B(2) = 0
Punto6B(0) = GetCellValue(38, 9): Punto6B(1) = GetCellValue(39, 9): Punto6B(2) = 0
Punto7B(0) = GetCellValue(38, 10): Punto7B(1) = GetCellValue(39, 10): Punto7B(2) = 0
Punto8B(0) = GetCellValue(38, 11): Punto8B(1) = GetCellValue(39, 11): Punto8B(2) = 0
Punto9B(0) = GetCellValue(38, 12): Punto9B(1) = GetCellValue(39, 12): Punto9B(2) = 0
Punto10B(0) = GetCellValue(38, 13): Punto10B(1) = GetCellValue(39, 13): Punto10B(2) = 0
Punto11B(0) = GetCellValue(38, 14): Punto11B(1) = GetCellValue(39, 14): Punto11B(2) = 0
Punto12B(0) = GetCellValue(38, 15): Punto12B(1) = GetCellValue(39, 15): Punto12B(2) = 0

PuntoEje1B(0) = GetCellValue(38, 16): PuntoEje1B(1) = GetCellValue(39, 16): PuntoEje1B(2) = 0
PuntoEje2B(0) = GetCellValue(38, 17): PuntoEje2B(1) = GetCellValue(39, 17): PuntoEje2B(2) = 0


'iniciando puntos de acotacines EN DESUSO
'EN DESUSO
PuntoB1(0) = GetCellValue(38, 16) + 5: PuntoB1(1) = -5: PuntoB1(2) = 0
PuntoB2(0) = 0: PuntoB2(1) = GetCellValue(39, 10) + 5: PuntoB2(2) = 0
PuntoB3(0) = GetCellValue(38, 16) + 5: PuntoB3(1) = GetCellValue(39, 10) + 5: PuntoB3(2) = 0
PuntoB4(0) = 0: PuntoB4(1) = GetCellValue(39, 10) + 5: PuntoB4(2) = 0
PuntoB5(0) = GetCellValue(38, 4) - 10: PuntoB5(1) = 0: PuntoB5(2) = 0
PuntoB6(0) = GetCellValue(38, 4) - 5: PuntoB6(1) = 0: PuntoB6(2) = 0
PuntoB7(0) = GetCellValue(38, 4) - 5: PuntoB7(1) = 0: PuntoB7(2) = 0
PuntoB8(0) = GetCellValue(38, 4) - 5: PuntoB8(1) = 0: PuntoB8(2) = 0

'Inicializando putnos de Simbolo de corte
Punto1_ScB(0) = GetCellValue(127, 4): Punto1_ScB(1) = GetCellValue(128, 4): Punto1_ScB(2) = 0
Punto2_ScB(0) = GetCellValue(127, 5): Punto2_ScB(1) = GetCellValue(128, 5): Punto2_ScB(2) = 0
Punto3_ScB(0) = GetCellValue(127, 6): Punto3_ScB(1) = GetCellValue(128, 6): Punto3_ScB(2) = 0
Punto4_ScB(0) = GetCellValue(127, 7): Punto4_ScB(1) = GetCellValue(128, 7): Punto4_ScB(2) = 0
Punto5_ScB(0) = GetCellValue(130, 4): Punto5_ScB(1) = GetCellValue(131, 4): Punto5_ScB(2) = 0
Punto6_ScB(0) = GetCellValue(130, 5): Punto6_ScB(1) = GetCellValue(131, 5): Punto6_ScB(2) = 0
Punto7_ScB(0) = GetCellValue(130, 6): Punto7_ScB(1) = GetCellValue(131, 6): Punto7_ScB(2) = 0
Punto8_ScB(0) = GetCellValue(130, 7): Punto8_ScB(1) = GetCellValue(131, 7): Punto8_ScB(2) = 0

'iniciando puntos de falsos de acotaciones
'acotacion 1
Falso1_1B(0) = GetCellValue(38, 4): Falso1_1B(1) = GetCellValue(39, 4) - 5: Falso1_1B(2) = 0
Falso1_2B(0) = GetCellValue(38, 5): Falso1_2B(1) = GetCellValue(39, 5) - 5: Falso1_2B(2) = 0
'acotacion 2
Falso1_5B(0) = GetCellValue(38, 8): Falso1_5B(1) = GetCellValue(39, 10) + 5: Falso1_5B(2) = 0
Falso1_7B(0) = GetCellValue(38, 10): Falso1_7B(1) = GetCellValue(39, 10) + 5: Falso1_7B(2) = 0
Falso1_8B(0) = GetCellValue(38, 11): Falso1_8B(1) = GetCellValue(39, 11) + 5: Falso1_8B(2) = 0
Falso1_10B(0) = GetCellValue(38, 13): Falso1_10B(1) = GetCellValue(39, 11) + 5: Falso1_10B(2) = 0
'acotacion 3
Falso2_10B(0) = GetCellValue(38, 14) - 10: Falso2_10B(1) = GetCellValue(39, 13): Falso2_10B(2) = 0
Falso1_12B(0) = GetCellValue(38, 15) - 10: Falso1_12B(1) = GetCellValue(39, 15): Falso1_12B(2) = 0
'acotacion4
Falso3_10B(0) = GetCellValue(38, 14) - 5: Falso3_10B(1) = GetCellValue(39, 13): Falso3_10B(2) = 0
Falso2_12B(0) = GetCellValue(38, 15) - 5: Falso2_12B(1) = GetCellValue(39, 15): Falso2_12B(2) = 0
Falso1_11B(0) = GetCellValue(38, 14) - 5: Falso1_11B(1) = GetCellValue(39, 14): Falso1_11B(2) = 0
Falso2_1B(0) = GetCellValue(38, 4) - 5: Falso2_1B(1) = GetCellValue(39, 4): Falso2_1B(2) = 0


' Creación de la líneas zapata
'Set Linea1 = ThisDrawing.ModelSpace.AddLine(Punto1, Punto2)
'Set Linea2 = ThisDrawing.ModelSpace.AddLine(Punto2, Punto3)
Set Linea3B = ThisDrawing.ModelSpace.AddLine(Punto3B, Punto4B)
Set Linea4B = ThisDrawing.ModelSpace.AddLine(Punto4B, Punto5B)
Set Linea5B = ThisDrawing.ModelSpace.AddLine(Punto5B, Punto6B)
Set Linea6B = ThisDrawing.ModelSpace.AddLine(Punto6B, Punto7B)
Set Linea7B = ThisDrawing.ModelSpace.AddLine(Punto8B, Punto9B)
Set Linea8B = ThisDrawing.ModelSpace.AddLine(Punto9B, Punto10B)
Set Linea9B = ThisDrawing.ModelSpace.AddLine(Punto10B, Punto11B)
Set Linea10B = ThisDrawing.ModelSpace.AddLine(Punto11B, Punto12B)
'Set Linea11 = ThisDrawing.ModelSpace.AddLine(Punto12, Punto1)
'Set Linea12 = ThisDrawing.ModelSpace.AddLine(Punto12, Punto3)

Set LineaEje1B = ThisDrawing.ModelSpace.AddLine(PuntoEje1B, PuntoEje2B)
LineaEje1B.Layer = "ejes"

'creacion de linea de corte

Set Linea1_ScB = ThisDrawing.ModelSpace.AddLine(Punto1_ScB, Punto3_ScB)
Set Linea2_ScB = ThisDrawing.ModelSpace.AddLine(Punto3_ScB, Punto4_ScB)
Set Linea3_ScB = ThisDrawing.ModelSpace.AddLine(Punto4_ScB, Punto5_ScB)
Set Linea4_ScB = ThisDrawing.ModelSpace.AddLine(Punto5_ScB, Punto6_ScB)
Set Linea5_ScB = ThisDrawing.ModelSpace.AddLine(Punto6_ScB, Punto8_ScB)

Linea1_ScB.Layer = "Simbolo_Corte"
Linea2_ScB.Layer = "Simbolo_Corte"
Linea3_ScB.Layer = "Simbolo_Corte"
Linea4_ScB.Layer = "Simbolo_Corte"
Linea5_ScB.Layer = "Simbolo_Corte"

'creacion de circulo para eje

Dim circulo1B As AcadCircle
Dim circulo2B As AcadCircle
Dim centro1B(0 To 2) As Double
Dim centro2B(0 To 2) As Double

centro1B(0) = GetCellValue(38, 16): centro1B(1) = GetCellValue(39, 16) + 5: centro1B(2) = 0
centro2B(0) = GetCellValue(38, 17): centro2B(1) = GetCellValue(39, 17) - 5: centro2B(2) = 0

Set circulo1B = ThisDrawing.ModelSpace.AddCircle(centro1B, 5)
Set circulo2B = ThisDrawing.ModelSpace.AddCircle(centro2B, 5)

'creacion de texto
Dim textocorteA1B As AcadText
Dim textocorteA2B As AcadText
Dim PuntoTexto1B(0 To 2) As Double
Dim PuntoTexto2B(0 To 2) As Double

PuntoTexto1B(0) = GetCellValue(38, 18): PuntoTexto1B(1) = GetCellValue(39, 18): PuntoTexto1B(2) = 0
PuntoTexto2B(0) = GetCellValue(38, 19): PuntoTexto2B(1) = GetCellValue(39, 19): PuntoTexto2B(2) = 0

Set textocorteA1B = ThisDrawing.ModelSpace.AddText(textoX, PuntoTexto1B, AltextEje)
Set textocorteA2B = ThisDrawing.ModelSpace.AddText(textoX, PuntoTexto2B, AltextEje)

'creacion de sombreado---------------------------------------------------------------------
Dim hatchObjB As AcadHatch
  Dim patternNameB As String
  Dim PatternTypeB As Long
  Dim bAssociativityB As Boolean

  ' Define the hatch
  patternNameB = "Gravel"
  PatternTypeB = 0
  bAssociativityB = True

  ' Create the associative Hatch object
  Set hatchObjB = ThisDrawing.ModelSpace.AddHatch(PatternTypeB, patternNameB, bAssociativityB)

  ' Create the outer boundary for the hatch. (a circle)
  Dim outerLoopB(0 To 3) As AcadEntity
  Dim centerB(0 To 2) As Double
  Dim radiusB As Double
  centerB(0) = 3: centerB(1) = 3: centerB(2) = 0
  radiusB = 1
  Set outerLoopB(0) = ThisDrawing.ModelSpace.AddLine(Punto1B, Punto2B)
  Set outerLoopB(1) = ThisDrawing.ModelSpace.AddLine(Punto2B, Punto3B)
  Set outerLoopB(2) = ThisDrawing.ModelSpace.AddLine(Punto12B, Punto1B)
  Set outerLoopB(3) = ThisDrawing.ModelSpace.AddLine(Punto12B, Punto3B)


  ' Append the outer boundary to the hatch
  ' object, and display the hatch
  hatchObjB.AppendOuterLoop (outerLoopB)
  hatchObjB.Layer = CapaSombreado
  hatchObjB.Evaluate
  hatchObjB.PatternScale = 10
  
  ThisDrawing.Regen True



Rot = 90

'creacion de cotas---------------------------------------------------------------------
Set Acot1B = ThisDrawing.ModelSpace.AddDimRotated(Falso1_1B, Falso1_2B, PuntoB1, 0)
'Set Acot2B = ThisDrawing.ModelSpace.AddDimRotated(Falso1_7B, Falso1_5B, PuntoB2, 0)
Set Acot3B = ThisDrawing.ModelSpace.AddDimRotated(Falso1_7B, Falso1_8B, PuntoB3, 0)
'Set Acot4B = ThisDrawing.ModelSpace.AddDimRotated(Falso1_8B, Falso1_10B, PuntoB4, 0)
Set Acot5B = ThisDrawing.ModelSpace.AddDimRotated(Falso2_10B, Falso1_12B, PuntoB5, Rot * 3.141592 / 180)
Set Acot6B = ThisDrawing.ModelSpace.AddDimRotated(Falso3_10B, Falso1_11B, PuntoB6, Rot * 3.141592 / 180)
Set Acot7B = ThisDrawing.ModelSpace.AddDimRotated(Falso1_11B, Falso2_12B, PuntoB7, Rot * 3.141592 / 180)
Set Acot8B = ThisDrawing.ModelSpace.AddDimRotated(Falso2_12B, Falso2_1B, PuntoB8, Rot * 3.141592 / 180)

Acot1B.TextPosition = PuntoB1
Acot3B.TextPosition = PuntoB3

'altura de texto de acotaciones
Altx = 1

Acot1B.TextHeight = Altx
'Acot2B.TextHeight = Altx
Acot3B.TextHeight = Altx
'Acot4B.TextHeight = Altx
Acot5B.TextHeight = Altx
Acot6B.TextHeight = Altx
Acot7B.TextHeight = Altx
Acot8B.TextHeight = Altx

'rotacion de texto
Rotx = Rot * 3.141592 / 180
Acot5B.TextRotation = Rotx
Acot6B.TextRotation = Rotx
Acot7B.TextRotation = Rotx
Acot8B.TextRotation = Rotx

'tamaño de flecha
Flex = 0.5

Acot1B.ArrowheadSize = Flex
'Acot2B.ArrowheadSize = Flex
Acot3B.ArrowheadSize = Flex
'Acot4B.ArrowheadSize = Flex
Acot5B.ArrowheadSize = Flex
Acot6B.ArrowheadSize = Flex
Acot7B.ArrowheadSize = Flex
Acot8B.ArrowheadSize = Flex

Acot1B.Layer = "acotaciones"
'Acot2B.Layer = "acotaciones"
Acot3B.Layer = "acotaciones"
'Acot4B.Layer = "acotaciones"
Acot5B.Layer = "acotaciones"
Acot6B.Layer = "acotaciones"
Acot7B.Layer = "acotaciones"
Acot8B.Layer = "acotaciones"

'fin de perfil transversal zapata ***************************************
'Dibujo de acero de refuerzo longitudinal
'1)Dibujo lineas de acero
Dim PuntoAcero1B(0 To 2) As Double
Dim PuntoAcero2B(0 To 2) As Double
Dim PuntoAcero4B(0 To 2) As Double
Dim PuntoAcero5B(0 To 2) As Double
Dim PuntoAcero7B(0 To 2) As Double
Dim PuntoAcero8B(0 To 2) As Double

Dim lineaAcero1B As AcadLine
Dim lineaAcero2B As AcadLine
Dim lineaAcero3B As AcadLine



PuntoAcero1B(0) = GetCellValue(41, 4): PuntoAcero1B(1) = GetCellValue(42, 4): PuntoAcero1B(2) = 0
PuntoAcero2B(0) = GetCellValue(41, 5): PuntoAcero2B(1) = GetCellValue(42, 5): PuntoAcero2B(2) = 0
PuntoAcero4B(0) = GetCellValue(41, 7): PuntoAcero4B(1) = GetCellValue(42, 7): PuntoAcero4B(2) = 0
PuntoAcero5B(0) = GetCellValue(41, 8): PuntoAcero5B(1) = GetCellValue(42, 8): PuntoAcero5B(2) = 0
PuntoAcero7B(0) = GetCellValue(41, 10): PuntoAcero7B(1) = GetCellValue(42, 10): PuntoAcero7B(2) = 0
PuntoAcero8B(0) = GetCellValue(41, 11): PuntoAcero8B(1) = GetCellValue(42, 11): PuntoAcero8B(2) = 0

Set lineaAcero1B = ThisDrawing.ModelSpace.AddLine(PuntoAcero1B, PuntoAcero2B)
Set lineaAcero2B = ThisDrawing.ModelSpace.AddLine(PuntoAcero4B, PuntoAcero5B)
Set lineaAcero3B = ThisDrawing.ModelSpace.AddLine(PuntoAcero7B, PuntoAcero8B)

lineaAcero1B.Layer = CapaAc
lineaAcero2B.Layer = CapaAc
lineaAcero3B.Layer = CapaAc



'2) Dibujo del arco del acero
'arco izquierda
Dim NewarcObj1B As AcadArc
Dim CentroArc1B(0 To 2) As Double
Dim RadioArc1B As Double
Dim Startangle1B As Double, Endangle1B As Double

CentroArc1B(0) = GetCellValue(41, 6): CentroArc1B(1) = GetCellValue(42, 6): CentroArc1B(2) = 0
RadioArc1B = GetCellValue(42, 4) - GetCellValue(42, 5)
Startangle1B = 180 * 3.141592 / 180
Endangle1B = 270 * 3.141592 / 180

Set NewarcObj1B = ThisDrawing.ModelSpace.AddArc(CentroArc1B, RadioArc1B, Startangle1B, Endangle1B)
NewarcObj1B.Layer = CapaAc
NewarcObj1B.Update

'arco derecha
Dim NewarcObj2B As AcadArc
Dim CentroArc2B(0 To 2) As Double
Dim RadioArc2B As Double
Dim Startangle2B As Double, Endangle2B As Double

CentroArc1B(0) = GetCellValue(41, 9): CentroArc1B(1) = GetCellValue(42, 9): CentroArc1B(2) = 0
RadioArc2B = GetCellValue(42, 4) - GetCellValue(42, 5)
Startangle2B = 270 * 3.141592 / 180
Endangle2B = 360 * 3.141592 / 180

Set NewarcObj2B = ThisDrawing.ModelSpace.AddArc(CentroArc1B, RadioArc2B, Startangle2B, Endangle2B)
NewarcObj2B.Layer = CapaAc
NewarcObj2B.Update

'3) Dibujo de aceros As2 perfil transversal
Dim RellenoAs2B As AcadHatch
  Dim patternName2B As String
  Dim PatternType2B As Long
  Dim bAssociativity2B As Boolean

  ' Define the hatch
  patternName2B = "SOLID"
  PatternType2B = 0
  bAssociativity2B = True

  ' Create the associative Hatch object
  Set RellenoAs2B = ThisDrawing.ModelSpace.AddHatch(PatternType2B, patternName2B, bAssociativity2B)

  ' Create the outer loop for the hatch.
  Dim CirculoAs2B(0 To 0) As AcadEntity
  Dim CentroAs2B(0 To 2) As Double
  Dim RadioAs2B As Double
  Dim i1B As Integer
  i1B = 1
    
  For i1B = 1 To GetCellValue(44, 1)
  
  CentroAs2B(0) = GetCellValue(44, i1B + 3): CentroAs2B(1) = GetCellValue(45, i1B + 3): CentroAs2B(2) = 0
  RadioAs2B = 3 * GetCellValue(44, 2) / 2
  
  Set CirculoAs2B(0) = ThisDrawing.ModelSpace.AddCircle(CentroAs2B, RadioAs2B)
  RellenoAs2B.AppendOuterLoop (CirculoAs2B)
  RellenoAs2B.Evaluate
  Next
  
'######################################################################################
    '4) Dibujo aceros As3 izquierda perfil transversal
'Dim RellenoAs3iB As AcadHatch
 ' Dim patternNameiB As String
  'Dim PatternTypeiB As Long
  'Dim bAssociativityiB As Boolean

  ' Define the hatch
'  patternNameiB = "SOLID"
 ' PatternTypeiB = 0
  'bAssociativityiB = True

  ' Create the associative Hatch object
'  Set RellenoAs3iB = ThisDrawing.ModelSpace.AddHatch(PatternTypeiB, patternNameiB, bAssociativityiB)

  ' Create the outer loop for the hatch.
'  Dim CirculoAs3iB(0 To 0) As AcadEntity
 ' Dim CentroAs3iB(0 To 2) As Double
  'Dim RadioAs3iB As Double
  'Dim i2B As Integer
  'i2B = 1
    
 ' For i2B = 1 To GetCellValue(11, 1)
  
  'CentroAs3iB(0) = GetCellValue(11, i2B + 3): CentroAs3iB(1) = GetCellValue(12, i2B+ 3): CentroAs3iB(2) = 0
  'RadioAs3iB = 3 * GetCellValue(11, 2) / 2
  
  'Set CirculoAs3iB(0) = ThisDrawing.ModelSpace.AddCircle(CentroAs3iB, RadioAs3iB)
  'RellenoAs3iB.AppendOuterLoop (CirculoAs3iB)
  'RellenoAs3iB.Evaluate
  'Next
 ' ########################################DESDE AQUI################################################# NO HAY EN ESTE CORTE

'5) Dibujo aceros As3 derecha perfil transversal
 'Dim RellenoAs3d As AcadHatch
 ' Dim patternNamed As String
 ' Dim PatternTyped As Long
 ' Dim bAssociativityd As Boolean

  ' Define the hatch
'  patternNamed = "SOLID"
 ' PatternTyped = 0
  'bAssociativityd = True

  ' Create the associative Hatch object
'  Set RellenoAs3d = ThisDrawing.ModelSpace.AddHatch(PatternTyped, patternNamed, bAssociativityd)

  ' Create the outer loop for the hatch.
'  Dim CirculoAs3d(0 To 0) As AcadEntity
 ' Dim CentroAs3d(0 To 2) As Double
 ' Dim RadioAs3d As Double
  'Dim i3 As Integer
 ' i3 = 1
  
  'For i3 = 1 To GetCellValue(11, 1)
  
  'CentroAs3d(0) = GetCellValue(14, i3 + 3): CentroAs3d(1) = GetCellValue(15, i3 + 3): CentroAs3d(2) = 0
 ' RadioAs3d = 3 * GetCellValue(11, 2) / 2
  
 ' Set CirculoAs3d(0) = ThisDrawing.ModelSpace.AddCircle(CentroAs3d, RadioAs3d)
 ' RellenoAs3d.AppendOuterLoop (CirculoAs3d)
 ' RellenoAs3d.Evaluate
 ' Next
'########################################HASTA AQUI################################################## NO HAY EN ESTE CORTE
  '6) acero de columnas
  '6.1) aceros esquina
  Dim AceroEsq_izq1B As AcadLine
  Dim AceroEsq_izq2B As AcadLine
  Dim AceroEsq_der1B As AcadLine
  Dim AceroEsq_der2B As AcadLine
  
  Dim PuntoAceroEsqIzq1B(0 To 2) As Double
  Dim PuntoAceroEsqIzq2B(0 To 2) As Double
  Dim PuntoAceroEsqIzq4B(0 To 2) As Double
  Dim PuntoAceroEsqIzq5B(0 To 2) As Double

  Dim PuntoAceroEsqDer1B(0 To 2) As Double
  Dim PuntoAceroEsqDer2B(0 To 2) As Double
  Dim PuntoAceroEsqDer4B(0 To 2) As Double
  Dim PuntoAceroEsqDer5B(0 To 2) As Double

  PuntoAceroEsqIzq1B(0) = GetCellValue(53, 4): PuntoAceroEsqIzq1B(1) = GetCellValue(54, 4): PuntoAceroEsqIzq1B(2) = 0
  PuntoAceroEsqIzq2B(0) = GetCellValue(53, 5): PuntoAceroEsqIzq2B(1) = GetCellValue(54, 5): PuntoAceroEsqIzq2B(2) = 0
  PuntoAceroEsqIzq4B(0) = GetCellValue(53, 7): PuntoAceroEsqIzq4B(1) = GetCellValue(54, 7): PuntoAceroEsqIzq4B(2) = 0
  PuntoAceroEsqIzq5B(0) = GetCellValue(53, 8): PuntoAceroEsqIzq5B(1) = GetCellValue(54, 8): PuntoAceroEsqIzq5B(2) = 0
  
  PuntoAceroEsqDer1B(0) = GetCellValue(56, 4): PuntoAceroEsqDer1B(1) = GetCellValue(57, 4): PuntoAceroEsqDer1B(2) = 0
  PuntoAceroEsqDer2B(0) = GetCellValue(56, 5): PuntoAceroEsqDer2B(1) = GetCellValue(57, 5): PuntoAceroEsqDer2B(2) = 0
  PuntoAceroEsqDer4B(0) = GetCellValue(56, 7): PuntoAceroEsqDer4B(1) = GetCellValue(57, 7): PuntoAceroEsqDer4B(2) = 0
  PuntoAceroEsqDer5B(0) = GetCellValue(56, 8): PuntoAceroEsqDer5B(1) = GetCellValue(57, 8): PuntoAceroEsqDer5B(2) = 0

  Set AceroEsq_izq1B = ThisDrawing.ModelSpace.AddLine(PuntoAceroEsqIzq1B, PuntoAceroEsqIzq2B)
  Set AceroEsq_izq2B = ThisDrawing.ModelSpace.AddLine(PuntoAceroEsqIzq4B, PuntoAceroEsqIzq5B)
  
  Set AceroEsq_der1B = ThisDrawing.ModelSpace.AddLine(PuntoAceroEsqDer1B, PuntoAceroEsqDer2B)
  Set AceroEsq_der2B = ThisDrawing.ModelSpace.AddLine(PuntoAceroEsqDer4B, PuntoAceroEsqDer5B)
  
    AceroEsq_izq1B.Layer = CapaAc
    AceroEsq_izq2B.Layer = CapaAc
    AceroEsq_der1B.Layer = CapaAc
    AceroEsq_der2B.Layer = CapaAc
 
  '6.2) Dibujo del arco del acero de esquinas
  
'arco izquierda
Dim AceroArc_izq1B As AcadArc
Dim CentroArc_izq1B(0 To 2) As Double
Dim RadioArc_izq1B As Double
Dim Startangle_izq1B As Double, Endangle_izq1B As Double

CentroArc_izq1B(0) = GetCellValue(53, 6): CentroArc_izq1B(1) = GetCellValue(54, 6): CentroArc_izq1B(2) = 0
RadioArc_izq1B = GetCellValue(42, 4) - GetCellValue(42, 5)
Startangle_izq1B = 270 * 3.141592 / 180
Endangle_izq1B = 360 * 3.141592 / 180

Set AceroArc_izq1B = ThisDrawing.ModelSpace.AddArc(CentroArc_izq1B, RadioArc_izq1B, Startangle_izq1B, Endangle_izq1B)
AceroArc_izq1B.Layer = CapaAc
AceroArc_izq1B.Update

'arco derecha
Dim AceroArc_der1B As AcadArc
Dim CentroArc_der1B(0 To 2) As Double
Dim RadioArc_der1B As Double
Dim Startangle_der1B As Double, Endangle_der1B As Double

CentroArc_der1B(0) = GetCellValue(56, 6): CentroArc_der1B(1) = GetCellValue(57, 6): CentroArc_der1B(2) = 0
RadioArc_der1B = GetCellValue(42, 4) - GetCellValue(42, 5)
Startangle_der1B = 180 * 3.141592 / 180
Endangle_der1B = 270 * 3.141592 / 180

Set AceroArc_der1B = ThisDrawing.ModelSpace.AddArc(CentroArc_der1B, RadioArc_der1B, Startangle_der1B, Endangle_der1B)
AceroArc_der1B.Layer = CapaAc
AceroArc_der1B.Update
  
  '6.3) Dibujo de aceros secundarios de la columna
  
  Dim AceroSecB As AcadLine
  
  Dim PuntoAceroSec1B(0 To 2) As Double
  Dim PuntoAceroSec2B(0 To 2) As Double
  Dim isecB As Integer
  
  
For isecB = 1 To GetCellValue(59, 1)

PuntoAceroSec1B(0) = GetCellValue(59, isecB + 3): PuntoAceroSec1B(1) = GetCellValue(60, isecB + 3): PuntoAceroSec1B(2) = 0
PuntoAceroSec2B(0) = GetCellValue(61, isecB + 3): PuntoAceroSec2B(1) = GetCellValue(62, isecB + 3): PuntoAceroSec2B(2) = 0

  Set AceroSecB = ThisDrawing.ModelSpace.AddLine(PuntoAceroSec1B, PuntoAceroSec2B)
AceroSecB.Layer = CapaAc
Next

'6.4) Dibujo de estribos

Dim EstribosB As AcadLine

Dim Puntoestrib1B(0 To 2) As Double
Dim Puntoestrib2B(0 To 2) As Double
Dim iestrB As Integer

For iestrB = 1 To GetCellValue(65, 4)

Puntoestrib1B(0) = GetCellValue(65, iestrB + 3): Puntoestrib1B(1) = GetCellValue(66, iestrB + 3): Puntoestrib1B(2) = 0
Puntoestrib2B(0) = GetCellValue(67, iestrB + 3): Puntoestrib2B(1) = GetCellValue(68, iestrB + 3): Puntoestrib2B(2) = 0

  Set EstribosB = ThisDrawing.ModelSpace.AddLine(Puntoestrib1B, Puntoestrib2B)
EstribosB.Layer = CapaAc
Next

Call CorteB_Planta

End Sub

'------------------------------------------------------------------------------------------------------------------------------------------
'------------------------------------------------------------------------------------------------------------------------------------------
'------------------------------------------------------------------------------------------------------------------------------------------
'------------------------------------------------------------------------------------------------------------------------------------------

Public Sub CorteB_Planta()


' Declaración de las variables
Dim Punto1CB(0 To 2) As Double
Dim Punto2CB(0 To 2) As Double
Dim Punto3CB(0 To 2) As Double
Dim Punto4CB(0 To 2) As Double

Dim Punto5CB(0 To 2) As Double
Dim Punto6CB(0 To 2) As Double
Dim Punto7CB(0 To 2) As Double
Dim Punto8CB(0 To 2) As Double

Dim Punto9CB(0 To 2) As Double
Dim Punto10CB(0 To 2) As Double
Dim Punto11CB(0 To 2) As Double
Dim Punto12CB(0 To 2) As Double

Dim Punto13CB(0 To 2) As Double
Dim Punto14CB(0 To 2) As Double
Dim Punto15CB(0 To 2) As Double
Dim Punto16CB(0 To 2) As Double

Dim Punto17CB(0 To 2) As Double
Dim Punto18CB(0 To 2) As Double
Dim Punto19CB(0 To 2) As Double
Dim Punto20CB(0 To 2) As Double

Dim Punto21CB(0 To 2) As Double
Dim Punto22CB(0 To 2) As Double
Dim Punto23CB(0 To 2) As Double
Dim Punto24CB(0 To 2) As Double

' Declaracion de distancias de las acotaciones
Dim PuntoA1CB(0 To 2) As Double
Dim PuntoA2CB(0 To 2) As Double
Dim PuntoA3CB(0 To 2) As Double
Dim PuntoA4CB(0 To 2) As Double
Dim PuntoA5CB(0 To 2) As Double
Dim PuntoA6CB(0 To 2) As Double
Dim PuntoA7CB(0 To 2) As Double
Dim PuntoA8CB(0 To 2) As Double
Dim PuntoA9CB(0 To 2) As Double
Dim PuntoA10CB(0 To 2) As Double

'declaraciones de puntos falsos para acotaciones
Dim Falso1_1CB(0 To 2) As Double
Dim Falso1_2CB(0 To 2) As Double
Dim Falso1_5CB(0 To 2) As Double
Dim Falso1_7CB(0 To 2) As Double
Dim Falso1_8CB(0 To 2) As Double
Dim Falso1_10CB(0 To 2) As Double
Dim Falso2_10CB(0 To 2) As Double
Dim Falso1_12CB(0 To 2) As Double
Dim Falso3_10CB(0 To 2) As Double
Dim Falso2_12CB(0 To 2) As Double
Dim Falso1_11CB(0 To 2) As Double
Dim Falso2_1CB(0 To 2) As Double
Dim Falso5_1CB(0 To 2) As Double
Dim Falso9_1CB(0 To 2) As Double
Dim Falso10_1CB(0 To 2) As Double
Dim Falso6_1CB(0 To 2) As Double

'declaracion variable altura de texto
Dim AltxCB As Double
'declaracion variable rotacion de texto
'Dim Rotx As Double
'declaracion tamaño de flecha
'Dim Flex As Double



'declaracion de lineas
Dim Linea1CB As AcadLine
Dim Linea2CB As AcadLine
Dim Linea3CB As AcadLine
Dim Linea4CB As AcadLine
Dim Linea5CB As AcadLine
Dim Linea6CB As AcadLine
Dim Linea7CB As AcadLine
Dim Linea8CB As AcadLine
Dim Linea9CB As AcadLine
Dim Linea10CB As AcadLine
Dim Linea11CB As AcadLine
Dim Linea12CB As AcadLine
Dim Linea13CB As AcadLine
Dim Linea14CB As AcadLine
Dim Linea15CB As AcadLine
Dim Linea16CB As AcadLine
Dim Linea17CB As AcadLine
Dim Linea18CB As AcadLine
Dim LineaEje1CB As AcadLine
Dim LineaEje2CB As AcadLine

'solido
'Dim AreaSolidaCB As AcadSolid


'declaracion de acotaciones

Dim Acot1CB As AcadDimRotated
Dim Acot2CB As AcadDimRotated
Dim Acot3CB As AcadDimRotated
Dim Acot4CB As AcadDimRotated
Dim Acot5CB As AcadDimRotated
Dim Acot6CB As AcadDimRotated
Dim Acot7CB As AcadDimRotated
Dim Acot8CB As AcadDimRotated
Dim Acot9CB As AcadDimRotated
Dim Acot10CB As AcadDimRotated
Dim Acot11CB As AcadDimRotated

'conectando con excel
ExcelConnect

' Inicialización de los puntos extremos
Punto1CB(0) = GetCellValue(92, 4): Punto1CB(1) = GetCellValue(93, 4): Punto1CB(2) = 0
Punto2CB(0) = GetCellValue(92, 5): Punto2CB(1) = GetCellValue(93, 5): Punto2CB(2) = 0
Punto3CB(0) = GetCellValue(92, 6): Punto3CB(1) = GetCellValue(93, 6): Punto3CB(2) = 0
Punto4CB(0) = GetCellValue(92, 7): Punto4CB(1) = GetCellValue(93, 7): Punto4CB(2) = 0

Punto5CB(0) = GetCellValue(95, 4): Punto5CB(1) = GetCellValue(96, 4): Punto5CB(2) = 0
Punto6CB(0) = GetCellValue(95, 5): Punto6CB(1) = GetCellValue(96, 5): Punto6CB(2) = 0
Punto7CB(0) = GetCellValue(95, 6): Punto7CB(1) = GetCellValue(96, 6): Punto7CB(2) = 0
Punto8CB(0) = GetCellValue(95, 7): Punto8CB(1) = GetCellValue(96, 7): Punto8CB(2) = 0

Punto9CB(0) = GetCellValue(98, 4): Punto9CB(1) = GetCellValue(99, 4): Punto9CB(2) = 0
Punto10CB(0) = GetCellValue(98, 5): Punto10CB(1) = GetCellValue(99, 5): Punto10CB(2) = 0
Punto11CB(0) = GetCellValue(98, 6): Punto11CB(1) = GetCellValue(99, 6): Punto11CB(2) = 0
Punto12CB(0) = GetCellValue(98, 7): Punto12CB(1) = GetCellValue(99, 7): Punto12CB(2) = 0

Punto13CB(0) = GetCellValue(101, 4): Punto13CB(1) = GetCellValue(102, 4): Punto13CB(2) = 0
Punto14CB(0) = GetCellValue(101, 5): Punto14CB(1) = GetCellValue(102, 5): Punto14CB(2) = 0
Punto15CB(0) = GetCellValue(104, 4): Punto15CB(1) = GetCellValue(105, 4): Punto15CB(2) = 0
Punto16CB(0) = GetCellValue(104, 5): Punto16CB(1) = GetCellValue(105, 5): Punto16CB(2) = 0

Punto17CB(0) = GetCellValue(107, 4): Punto17CB(1) = GetCellValue(108, 4): Punto17CB(2) = 0
Punto18CB(0) = GetCellValue(107, 5): Punto18CB(1) = GetCellValue(108, 5): Punto18CB(2) = 0
Punto19CB(0) = GetCellValue(107, 6): Punto19CB(1) = GetCellValue(108, 6): Punto19CB(2) = 0
Punto20CB(0) = GetCellValue(107, 7): Punto20CB(1) = GetCellValue(108, 7): Punto20CB(2) = 0


'Inicializacion de los puntos ejes

Punto21CB(0) = GetCellValue(92, 10): Punto21CB(1) = GetCellValue(93, 10): Punto21CB(2) = 0
Punto22CB(0) = GetCellValue(92, 11): Punto22CB(1) = GetCellValue(93, 11): Punto22CB(2) = 0
Punto23CB(0) = GetCellValue(92, 12): Punto23CB(1) = GetCellValue(93, 12): Punto23CB(2) = 0
Punto24CB(0) = GetCellValue(92, 13): Punto24CB(1) = GetCellValue(93, 13): Punto24CB(2) = 0


'iniciando puntos de acotacines

PuntoA1CB(0) = GetCellValue(92, 6) - 5: PuntoA1CB(1) = GetCellValue(93, 12) + 5: PuntoA1CB(2) = 0
PuntoA2CB(0) = GetCellValue(92, 6) - 5: PuntoA2CB(1) = 0: PuntoA2CB(2) = 0
PuntoA3CB(0) = GetCellValue(92, 6) - 10: PuntoA3CB(1) = GetCellValue(93, 12) + 5: PuntoA3CB(2) = 0

PuntoA4CB(0) = GetCellValue(95, 6) - 8: PuntoA4CB(1) = GetCellValue(93, 12) - 5: PuntoA4CB(2) = 0
PuntoA5CB(0) = GetCellValue(95, 6) - 5: PuntoA5CB(1) = GetCellValue(93, 12) + 5: PuntoA5CB(2) = 0
PuntoA6CB(0) = GetCellValue(95, 6) - 5: PuntoA6CB(1) = 0: PuntoA6CB(2) = 0

PuntoA7CB(0) = GetCellValue(92, 11) + 5: PuntoA7CB(1) = GetCellValue(93, 7) - 5: PuntoA7CB(2) = 0

PuntoA8CB(0) = GetCellValue(92, 11) - 5: PuntoA8CB(1) = GetCellValue(96, 7) - 8: PuntoA8CB(2) = 0
PuntoA9CB(0) = GetCellValue(92, 11) + 5: PuntoA9CB(1) = GetCellValue(96, 7) - 5: PuntoA9CB(2) = 0
PuntoA10CB(0) = 0: PuntoA10CB(1) = GetCellValue(96, 7) - 5: PuntoA10CB(2) = 0




'iniciando puntos de falsos de acotaciones
'acotacion lado A
Falso1_1CB(0) = GetCellValue(92, 6) - 10: Falso1_1CB(1) = GetCellValue(93, 6): Falso1_1CB(2) = 0
Falso1_2CB(0) = GetCellValue(92, 7) - 10: Falso1_2CB(1) = GetCellValue(93, 7): Falso1_2CB(2) = 0
'acotacion lado B
Falso1_5CB(0) = GetCellValue(92, 4): Falso1_5CB(1) = GetCellValue(93, 4) - 5: Falso1_5CB(2) = 0
Falso1_7CB(0) = GetCellValue(92, 7):  Falso1_7CB(1) = GetCellValue(93, 7) - 5: Falso1_7CB(2) = 0
'acotacion as3izq
Falso1_8CB(0) = GetCellValue(92, 6) - 5: Falso1_8CB(1) = GetCellValue(93, 6): Falso1_8CB(2) = 0
Falso1_10CB(0) = GetCellValue(92, 6) - 5: Falso1_10CB(1) = GetCellValue(93, 6) - GetCellValue(86, 9): Falso1_10CB(2) = 0
'acotacion as3der
Falso2_10CB(0) = GetCellValue(92, 7) - 5: Falso2_10CB(1) = GetCellValue(93, 7): Falso2_10CB(2) = 0
Falso1_12CB(0) = GetCellValue(92, 7) - 5: Falso1_12CB(1) = GetCellValue(93, 7) + GetCellValue(86, 9): Falso1_12CB(2) = 0
'acotacion columna vertical
Falso3_10CB(0) = GetCellValue(95, 7): Falso3_10CB(1) = GetCellValue(96, 7) - 8: Falso3_10CB(2) = 0
Falso2_12CB(0) = GetCellValue(98, 7): Falso2_12CB(1) = GetCellValue(96, 7) - 5: Falso2_12CB(2) = 0
Falso1_11CB(0) = GetCellValue(98, 4): Falso1_11CB(1) = GetCellValue(96, 7) - 5: Falso1_11CB(2) = 0
Falso2_1CB(0) = GetCellValue(95, 4): Falso2_1CB(1) = GetCellValue(96, 7) - 8: Falso2_1CB(2) = 0
'acotacion columna horizontal
Falso5_1CB(0) = GetCellValue(95, 6) - 8: Falso5_1CB(1) = GetCellValue(96, 6): Falso5_1CB(2) = 0
Falso9_1CB(0) = GetCellValue(95, 6) - 5: Falso9_1CB(1) = GetCellValue(99, 6): Falso9_1CB(2) = 0
Falso10_1CB(0) = GetCellValue(95, 6) - 5: Falso10_1CB(1) = GetCellValue(99, 7): Falso10_1CB(2) = 0
Falso6_1CB(0) = GetCellValue(95, 6) - 8: Falso6_1CB(1) = GetCellValue(96, 7): Falso6_1CB(2) = 0

' Creación de la líneas zapata
Set Linea1CB = ThisDrawing.ModelSpace.AddLine(Punto1CB, Punto2CB)
Set Linea2CB = ThisDrawing.ModelSpace.AddLine(Punto2CB, Punto3CB)
Set Linea3CB = ThisDrawing.ModelSpace.AddLine(Punto3CB, Punto4CB)
Set Linea4CB = ThisDrawing.ModelSpace.AddLine(Punto4CB, Punto1CB)

Set Linea5CB = ThisDrawing.ModelSpace.AddLine(Punto5CB, Punto6CB)
Set Linea6CB = ThisDrawing.ModelSpace.AddLine(Punto6CB, Punto7CB)
Set Linea7CB = ThisDrawing.ModelSpace.AddLine(Punto7CB, Punto8CB)
Set Linea8CB = ThisDrawing.ModelSpace.AddLine(Punto8CB, Punto5CB)

Set Linea9CB = ThisDrawing.ModelSpace.AddLine(Punto9CB, Punto10CB)
Set Linea10CB = ThisDrawing.ModelSpace.AddLine(Punto10CB, Punto11CB)
Set Linea11CB = ThisDrawing.ModelSpace.AddLine(Punto11CB, Punto12CB)
Set Linea12CB = ThisDrawing.ModelSpace.AddLine(Punto12CB, Punto9CB)

Set Linea13CB = ThisDrawing.ModelSpace.AddLine(Punto17CB, Punto18CB)
Set Linea14CB = ThisDrawing.ModelSpace.AddLine(Punto19CB, Punto20CB)
Set Linea15CB = ThisDrawing.ModelSpace.AddLine(Punto1CB, Punto5CB)
Set Linea16CB = ThisDrawing.ModelSpace.AddLine(Punto2CB, Punto6CB)
Set Linea17CB = ThisDrawing.ModelSpace.AddLine(Punto3CB, Punto7CB)
Set Linea18CB = ThisDrawing.ModelSpace.AddLine(Punto4CB, Punto8CB)


'LINEAS EJES


Set LineaEje1CB = ThisDrawing.ModelSpace.AddLine(Punto21CB, Punto22CB)
Set LineaEje2CB = ThisDrawing.ModelSpace.AddLine(Punto23CB, Punto24CB)
LineaEje1CB.Layer = "ejes"
LineaEje2CB.Layer = "ejes"

'creacion de circulo para eje

Dim circulo1CB As AcadCircle
Dim circulo2CB As AcadCircle
Dim circulo3CB As AcadCircle
Dim circulo4CB As AcadCircle
Dim centro1CB(0 To 2) As Double
Dim centro2CB(0 To 2) As Double
Dim centro3CB(0 To 2) As Double
Dim centro4CB(0 To 2) As Double

centro1CB(0) = GetCellValue(92, 10): centro1CB(1) = GetCellValue(93, 10) + 5: centro1CB(2) = 0
centro2CB(0) = GetCellValue(92, 11): centro2CB(1) = GetCellValue(93, 11) - 5: centro2CB(2) = 0
centro3CB(0) = GetCellValue(92, 12) - 5: centro3CB(1) = GetCellValue(93, 12): centro3CB(2) = 0
centro4CB(0) = GetCellValue(92, 13) + 5: centro4CB(1) = GetCellValue(93, 13): centro4CB(2) = 0

Set circulo1CB = ThisDrawing.ModelSpace.AddCircle(centro1CB, 5)
Set circulo2CB = ThisDrawing.ModelSpace.AddCircle(centro2CB, 5)
Set circulo3CB = ThisDrawing.ModelSpace.AddCircle(centro3CB, 5)
Set circulo4CB = ThisDrawing.ModelSpace.AddCircle(centro4CB, 5)

'creacion de texto
Dim textocorteA1CB As AcadText
Dim textocorteA2CB As AcadText
Dim textocorteB1CB As AcadText
Dim textocorteB2CB As AcadText

Dim PuntoTexto1CB(0 To 2) As Double
Dim PuntoTexto2CB(0 To 2) As Double
Dim PuntoTexto3CB(0 To 2) As Double
Dim PuntoTexto4CB(0 To 2) As Double

PuntoTexto1CB(0) = GetCellValue(92, 14): PuntoTexto1CB(1) = GetCellValue(93, 14): PuntoTexto1CB(2) = 0
PuntoTexto2CB(0) = GetCellValue(92, 15): PuntoTexto2CB(1) = GetCellValue(93, 15): PuntoTexto2CB(2) = 0
PuntoTexto3CB(0) = GetCellValue(92, 16): PuntoTexto3CB(1) = GetCellValue(93, 16): PuntoTexto3CB(2) = 0
PuntoTexto4CB(0) = GetCellValue(92, 17): PuntoTexto4CB(1) = GetCellValue(93, 17): PuntoTexto4CB(2) = 0



Set textocorteA1CB = ThisDrawing.ModelSpace.AddText(textoX, PuntoTexto1CB, AltextEje)
Set textocorteA2CB = ThisDrawing.ModelSpace.AddText(textoX, PuntoTexto2CB, AltextEje)
Set textocorteB1CB = ThisDrawing.ModelSpace.AddText(textoY, PuntoTexto3CB, AltextEje)
Set textocorteB2CB = ThisDrawing.ModelSpace.AddText(textoY, PuntoTexto4CB, AltextEje)

'#####################################################DESDE AQUI ############################################NO HAY ESTO
'creacion de sombreado---------------------------------------------------------------------
'Dim hatchObj As AcadHatch
 ' Dim patternName As String
  'Dim PatternType As Long
  'Dim bAssociativity As Boolean

  ' Define the hatch
  'patternName = "Gravel"
 ' PatternType = 0
 ' bAssociativity = True

  ' Create the associative Hatch object
  'Set hatchObj = ThisDrawing.ModelSpace.AddHatch(PatternType, patternName, bAssociativity)

  ' Create the outer boundary for the hatch. (a circle)
  'Dim outerLoop(0 To 3) As AcadEntity
  'Dim center(0 To 2) As Double
  'Dim radius As Double
  'center(0) = 3: center(1) = 3: center(2) = 0
  'radius = 1
  'Set outerLoop(0) = ThisDrawing.ModelSpace.AddLine(Punto1CB, Punto2CB)
  'Set outerLoop(1) = ThisDrawing.ModelSpace.AddLine(Punto2CB, Punto3CB)
  'Set outerLoop(2) = ThisDrawing.ModelSpace.AddLine(Punto12CB, Punto1CB)
  ''Set outerLoop(3) = ThisDrawing.ModelSpace.AddLine(Punto12CB, Punto3CB)


  ' Append the outer boundary to the hatch
  ' object, and display the hatch
  'hatchObj.AppendOuterLoop (outerLoop)
  'hatchObj.Evaluate
  'hatchObj.PatternScale = 10
  
 ' ThisDrawing.Regen True
'##################################################HASTA  AQUI############################################## NO HAY ESTO
'Dim Rot As Double
Rot = 90
'creacion de cotas---------------------------------------------------------------------
Set Acot1CB = ThisDrawing.ModelSpace.AddDimRotated(Falso1_8CB, Falso1_10CB, PuntoA1CB, Rot * 3.141592 / 180)
Set Acot2CB = ThisDrawing.ModelSpace.AddDimRotated(Falso2_10CB, Falso1_12CB, PuntoA2CB, Rot * 3.141592 / 180)
Set Acot3CB = ThisDrawing.ModelSpace.AddDimRotated(Falso1_1CB, Falso1_2CB, PuntoA3CB, Rot * 3.141592 / 180)

Set Acot4CB = ThisDrawing.ModelSpace.AddDimRotated(Falso5_1CB, Falso6_1CB, PuntoA4CB, Rot * 3.141592 / 180)
'Set Acot4CB = ThisDrawing.ModelSpace.AddDimRotated(Falso5_1CB, Falso9_1CB, PuntoA4CB, Rot * 3.141592 / 180)
Set Acot5CB = ThisDrawing.ModelSpace.AddDimRotated(Falso9_1CB, Falso10_1CB, PuntoA5CB, Rot * 3.141592 / 180)
'Set Acot6CB = ThisDrawing.ModelSpace.AddDimRotated(Falso10_1CB, Falso6_1CB, PuntoA6CB, Rot * 3.141592 / 180)

Set Acot7CB = ThisDrawing.ModelSpace.AddDimRotated(Falso1_5CB, Falso1_7CB, PuntoA7CB, 0)

Set Acot8CB = ThisDrawing.ModelSpace.AddDimRotated(Falso2_1CB, Falso3_10CB, PuntoA8CB, 0)
'Set Acot8CB = ThisDrawing.ModelSpace.AddDimRotated(Falso2_12CB, Falso3_10CB, PuntoA8CB, 0)
Set Acot9CB = ThisDrawing.ModelSpace.AddDimRotated(Falso2_12CB, Falso1_11CB, PuntoA9CB, 0)
'Set Acot10CB = ThisDrawing.ModelSpace.AddDimRotated(Falso1_11CB, Falso2_1CB, PuntoA10CB, 0)

Set Acot11CB = ThisDrawing.ModelSpace.AddDimRotated(Falso1_10CB, Falso1_12CB, PuntoA1CB, Rot * 3.141592 / 180)

Acot3CB.TextPosition = PuntoA3CB
Acot11CB.TextPosition = PuntoA1CB

Acot4CB.TextPosition = PuntoA4CB
Acot5CB.TextPosition = PuntoA5CB

Acot8CB.TextPosition = PuntoA8CB
Acot9CB.TextPosition = PuntoA9CB

Acot7CB.TextPosition = PuntoA7CB

'altura de texto de acotaciones
'Dim Altx As Integer

Altx = 1
Acot1CB.TextHeight = Altx
Acot2CB.TextHeight = Altx
Acot3CB.TextHeight = Altx
Acot4CB.TextHeight = Altx
Acot5CB.TextHeight = Altx
'Acot6CB.TextHeight = Altx
Acot7CB.TextHeight = Altx
Acot8CB.TextHeight = Altx
Acot9CB.TextHeight = Altx
'Acot10CB.TextHeight = Altx
Acot11CB.TextHeight = Altx

'rotacion de texto
Rotx = Rot * 3.141592 / 180
Acot1CB.TextRotation = Rotx
Acot2CB.TextRotation = Rotx
Acot3CB.TextRotation = Rotx
Acot11CB.TextRotation = Rotx
Acot4CB.TextRotation = Rotx
Acot5CB.TextRotation = Rotx

'tamaño de flecha
Flex = 0.5

Acot1CB.ArrowheadSize = Flex
Acot2CB.ArrowheadSize = Flex
Acot3CB.ArrowheadSize = Flex
Acot4CB.ArrowheadSize = Flex
Acot5CB.ArrowheadSize = Flex
'Acot6CB.ArrowheadSize = Flex
Acot7CB.ArrowheadSize = Flex
Acot8CB.ArrowheadSize = Flex
Acot9CB.ArrowheadSize = Flex
'Acot10CB.ArrowheadSize = Flex
Acot11CB.ArrowheadSize = Flex


Acot1CB.Layer = "acotaciones"
Acot2CB.Layer = "acotaciones"
Acot3CB.Layer = "acotaciones"
Acot4CB.Layer = "acotaciones"
Acot5CB.Layer = "acotaciones"
'Acot6CB.Layer = "acotaciones"
Acot7CB.Layer = "acotaciones"
Acot8CB.Layer = "acotaciones"
Acot9CB.Layer = "acotaciones"
'Acot10CB.Layer = "acotaciones"
Acot11CB.Layer = "acotaciones"

If CellAs3 = 0 Then
Acot1CB.Delete
Acot2CB.Delete
Acot3CB.Delete
End If

'fin de perfil transversal zapata ***************************************
'Dibujo de acero de refuerzo longitudinal
'1)Dibujo lineas de acero
'Dim PuntoAcero13CA(0 To 2) As Double
'Dim PuntoAcero14CA(0 To 2) As Double
'Dim PuntoAcero15CA(0 To 2) As Double
'Dim PuntoAcero16CA(0 To 2) As Double
'Dim PuntoAcero17CA(0 To 2) As Double
'Dim PuntoAcero18CA(0 To 2) As Double

Dim lineaAcero1CB As AcadLine
Dim lineaAcero2CB As AcadLine
Dim lineaAcero3CB As AcadLine
Dim lineaAcero4CB As AcadLine

'iniciando puntos acero

'PuntoAcero1(0) = GetCellValue(5, 4): PuntoAcero1(1) = GetCellValue(6, 4): PuntoAcero1(2) = 0
'PuntoAcero2(0) = GetCellValue(5, 5): PuntoAcero2(1) = GetCellValue(6, 5): PuntoAcero2(2) = 0
'PuntoAcero4(0) = GetCellValue(5, 7): PuntoAcero4(1) = GetCellValue(6, 7): PuntoAcero4(2) = 0
'PuntoAcero5(0) = GetCellValue(5, 8): PuntoAcero5(1) = GetCellValue(6, 8): PuntoAcero5(2) = 0
'PuntoAcero7(0) = GetCellValue(5, 10): PuntoAcero7(1) = GetCellValue(6, 10): PuntoAcero7(2) = 0
'PuntoAcero8(0) = GetCellValue(5, 11): PuntoAcero8(1) = GetCellValue(6, 11): PuntoAcero8(2) = 0

'iniciando lineas de acero
Set lineaAcero1CB = ThisDrawing.ModelSpace.AddLine(Punto13CB, Punto14CB)
Set lineaAcero2CB = ThisDrawing.ModelSpace.AddLine(Punto15CB, Punto16CB)
Set lineaAcero3CB = ThisDrawing.ModelSpace.AddLine(Punto17CB, Punto18CB)
Set lineaAcero4CB = ThisDrawing.ModelSpace.AddLine(Punto19CB, Punto20CB)

lineaAcero1CB.Layer = CapaAc
lineaAcero2CB.Layer = CapaAc
lineaAcero3CB.Layer = CapaAc
lineaAcero4CB.Layer = CapaAc

If CellAs3 = 0 Then
 lineaAcero3CB.Delete
 lineaAcero4CB.Delete
End If

'Vista en planta acero de estribo-----------------------------------------------------------------------------------------------------
Dim puntoEstribCB1(0 To 2) As Double
Dim puntoEstribCB2(0 To 2) As Double
Dim puntoEstribCB3(0 To 2) As Double
Dim puntoEstribCB4(0 To 2) As Double
Dim puntoEstribCB5(0 To 2) As Double
Dim puntoEstribCB6(0 To 2) As Double
Dim puntoEstribCB7(0 To 2) As Double
Dim puntoEstribCB8(0 To 2) As Double
Dim puntoEstribCB9(0 To 2) As Double
Dim puntoEstribCB10(0 To 2) As Double
Dim puntoEstribCB11(0 To 2) As Double
Dim puntoEstribCB12(0 To 2) As Double

Dim puntoDobles8CB(0 To 2) As Double
Dim puntoDobles10CB(0 To 2) As Double


Dim LineaEstrib1CB As AcadLine
Dim LineaEstrib2CB As AcadLine
Dim LineaEstrib3CB As AcadLine
Dim LineaEstrib4CB As AcadLine
Dim LineaEstrib5CB As AcadLine
Dim LineaEstrib6CB As AcadLine

'iniciando puntos

Punto9CB(0) = GetCellValue(98, 4): Punto9CB(1) = GetCellValue(99, 4): Punto9CB(2) = 0
Punto10CB(0) = GetCellValue(98, 5): Punto10CB(1) = GetCellValue(99, 5): Punto10CB(2) = 0
Punto11CB(0) = GetCellValue(98, 6): Punto11CB(1) = GetCellValue(99, 6): Punto11CB(2) = 0
Punto12CB(0) = GetCellValue(98, 7): Punto12CB(1) = GetCellValue(99, 7): Punto12CB(2) = 0

'Iniciando puntos de estribo
Dim separ1 As Double

separ1 = 4 + GetCellValue(76, 9) + 1

puntoEstribCB1(0) = GetCellValue(98, 4) - separ1: puntoEstribCB1(1) = GetCellValue(99, 4) + 4: puntoEstribCB1(2) = 0
puntoEstribCB11(0) = GetCellValue(98, 4) - 4: puntoEstribCB11(1) = GetCellValue(99, 4) + separ1: puntoEstribCB11(2) = 0
puntoEstribCB12(0) = GetCellValue(98, 4) - separ1: puntoEstribCB12(1) = GetCellValue(99, 4) + separ1: puntoEstribCB12(2) = 0

puntoEstribCB2(0) = GetCellValue(98, 5) - separ1: puntoEstribCB2(1) = GetCellValue(99, 5) - 4: puntoEstribCB2(2) = 0
puntoEstribCB3(0) = GetCellValue(98, 5) - separ1: puntoEstribCB3(1) = GetCellValue(99, 5) - separ1: puntoEstribCB3(2) = 0
puntoEstribCB4(0) = GetCellValue(98, 5) - 4: puntoEstribCB4(1) = GetCellValue(99, 5) - separ1: puntoEstribCB4(2) = 0

puntoEstribCB5(0) = GetCellValue(98, 6) + 4: puntoEstribCB5(1) = GetCellValue(99, 6) - separ1: puntoEstribCB5(2) = 0
puntoEstribCB6(0) = GetCellValue(98, 6) + separ1: puntoEstribCB6(1) = GetCellValue(99, 6) - separ1: puntoEstribCB6(2) = 0
puntoEstribCB7(0) = GetCellValue(98, 6) + separ1: puntoEstribCB7(1) = GetCellValue(99, 6) - 4: puntoEstribCB7(2) = 0

puntoEstribCB8(0) = GetCellValue(98, 7) + separ1: puntoEstribCB8(1) = GetCellValue(99, 7) + 4: puntoEstribCB8(2) = 0
puntoEstribCB9(0) = GetCellValue(98, 7) + separ1: puntoEstribCB9(1) = GetCellValue(99, 7) + separ1: puntoEstribCB9(2) = 0
puntoEstribCB10(0) = GetCellValue(98, 7) + 4: puntoEstribCB10(1) = GetCellValue(99, 7) + separ1: puntoEstribCB10(2) = 0

puntoDobles8CB(0) = GetCellValue(98, 7) + separ1 + GetCellValue(72, 9): puntoDobles8CB(1) = GetCellValue(99, 7) + 4 + GetCellValue(72, 9): puntoDobles8CB(2) = 0
puntoDobles10CB(0) = GetCellValue(98, 7) + 4 + GetCellValue(72, 9): puntoDobles10CB(1) = GetCellValue(99, 7) + separ1 + GetCellValue(72, 9): puntoDobles10CB(2) = 0


'1) Dibujo deestribo
    'Lineas estribo

Set LineaEstrib1CB = ThisDrawing.ModelSpace.AddLine(puntoEstribCB11, puntoEstribCB4)
Set LineaEstrib2CB = ThisDrawing.ModelSpace.AddLine(puntoEstribCB10, puntoEstribCB5)
Set LineaEstrib3CB = ThisDrawing.ModelSpace.AddLine(puntoEstribCB1, puntoEstribCB8)
Set LineaEstrib4CB = ThisDrawing.ModelSpace.AddLine(puntoEstribCB2, puntoEstribCB7)

LineaEstrib1CB.Layer = CapaAc
LineaEstrib2CB.Layer = CapaAc
LineaEstrib3CB.Layer = CapaAc
LineaEstrib4CB.Layer = CapaAc

     'Dobles de estribo
Set LineaEstrib5CB = ThisDrawing.ModelSpace.AddLine(puntoEstribCB8, puntoDobles8CB)
Set LineaEstrib6CB = ThisDrawing.ModelSpace.AddLine(puntoEstribCB10, puntoDobles10CB)
LineaEstrib5CB.Layer = CapaAc
LineaEstrib6CB.Layer = CapaAc

'2) Dibujo del arco del acero

'arco izquierda abajo

Dim NewarcObjEstrib1CB As AcadArc
Dim CentroArcEstrib1CB(0 To 2) As Double
Dim RadioArcEstrib1CB As Double
Dim StartangleEstrib1CB As Double, EndangleEstrib1CB As Double

RadioArcEstrib1CB = GetCellValue(76, 9) + 1
CentroArcEstrib1CB(0) = GetCellValue(98, 4) - 4 - RadioArcEstrib1CB: CentroArcEstrib1CB(1) = GetCellValue(99, 4) + 4 + RadioArcEstrib1CB: CentroArcEstrib1CB(2) = 0
StartangleEstrib1CB = 270 * 3.141592 / 180
EndangleEstrib1CB = 360 * 3.141592 / 180

Set NewarcObjEstrib1CB = ThisDrawing.ModelSpace.AddArc(CentroArcEstrib1CB, RadioArcEstrib1CB, StartangleEstrib1CB, EndangleEstrib1CB)
NewarcObjEstrib1CB.Layer = CapaAc
NewarcObjEstrib1CB.Update

'arco izquierda arriba

Dim NewarcObjEstrib2CB As AcadArc
Dim CentroArcEstrib2CB(0 To 2) As Double
Dim RadioArcEstrib2CB As Double
Dim StartangleEstrib2CB As Double, EndangleEstrib2CB As Double


CentroArcEstrib2CB(0) = GetCellValue(98, 5) - 4 - RadioArcEstrib1CB: CentroArcEstrib2CB(1) = GetCellValue(99, 5) - 4 - RadioArcEstrib1CB: CentroArcEstrib2CB(2) = 0
RadioArcEstrib2CB = RadioArcEstrib1CB
StartangleEstrib2CB = 0 * 3.141592 / 180
EndangleEstrib2CB = 90 * 3.141592 / 180

Set NewarcObjEstrib2CB = ThisDrawing.ModelSpace.AddArc(CentroArcEstrib2CB, RadioArcEstrib2CB, StartangleEstrib2CB, EndangleEstrib2CB)
NewarcObjEstrib2CB.Layer = CapaAc
NewarcObjEstrib2CB.Update

'arco Derecha arriba

Dim NewarcObjEstrib3CB As AcadArc
Dim CentroArcEstrib3CB(0 To 2) As Double
Dim RadioArcEstrib3CB As Double
Dim StartangleEstrib3CB As Double, EndangleEstrib3CB As Double


CentroArcEstrib3CB(0) = GetCellValue(98, 6) + 4 + RadioArcEstrib1CB: CentroArcEstrib3CB(1) = GetCellValue(99, 6) - 4 - RadioArcEstrib1CB: CentroArcEstrib3CB(2) = 0
RadioArcEstrib3CB = RadioArcEstrib1CB
StartangleEstrib3CB = 90 * 3.141592 / 180
EndangleEstrib3CB = 180 * 3.141592 / 180

Set NewarcObjEstrib3CB = ThisDrawing.ModelSpace.AddArc(CentroArcEstrib3CB, RadioArcEstrib3CB, StartangleEstrib3CB, EndangleEstrib3CB)
NewarcObjEstrib3CB.Layer = CapaAc
NewarcObjEstrib3CB.Update

'arco Derecha Abajo

Dim NewarcObjEstrib4CB As AcadArc
Dim CentroArcEstrib4CB(0 To 2) As Double
Dim RadioArcEstrib4CB As Double
Dim StartangleEstrib4CB As Double, EndangleEstrib4CB As Double


CentroArcEstrib4CB(0) = GetCellValue(98, 7) + 4 + RadioArcEstrib1CB: CentroArcEstrib4CB(1) = GetCellValue(99, 7) + 4 + RadioArcEstrib1CB: CentroArcEstrib4CB(2) = 0
RadioArcEstrib4CB = RadioArcEstrib1CB
StartangleEstrib4CB = 180 * 3.141592 / 180
EndangleEstrib4CB = 270 * 3.141592 / 180

Set NewarcObjEstrib4CB = ThisDrawing.ModelSpace.AddArc(CentroArcEstrib4CB, RadioArcEstrib4CB, StartangleEstrib4CB, EndangleEstrib4CB)
NewarcObjEstrib4CB.Layer = CapaAc
NewarcObjEstrib4CB.Update


'3) Dibujo de aceros columna corte en planta
'barras esquinas
Dim RellenoEsq1CB As AcadHatch
Dim RellenoEsq2CB As AcadHatch
Dim RellenoEsq3CB As AcadHatch
Dim RellenoEsq4CB As AcadHatch

  Dim patternNameEsqCB As String
  Dim PatternTypeEsqCB As Long
  Dim bAssociativityEsqCB As Boolean

  ' Define the hatch
  patternNameEsqCB = "SOLID"
  PatternTypeEsqCB = 0
  bAssociativityEsqCB = True

  ' Create the associative Hatch object
  Set RellenoEsq1CB = ThisDrawing.ModelSpace.AddHatch(PatternTypeEsqCB, patternNameEsqCB, bAssociativityEsqCB)
  Set RellenoEsq2CB = ThisDrawing.ModelSpace.AddHatch(PatternTypeEsqCB, patternNameEsqCB, bAssociativityEsqCB)
  Set RellenoEsq3CB = ThisDrawing.ModelSpace.AddHatch(PatternTypeEsqCB, patternNameEsqCB, bAssociativityEsqCB)
  Set RellenoEsq4CB = ThisDrawing.ModelSpace.AddHatch(PatternTypeEsqCB, patternNameEsqCB, bAssociativityEsqCB)

  ' Create the outer loop for the hatch.
  Dim CirculoEsq1CB(0 To 0) As AcadEntity
  Dim CirculoEsq2CB(0 To 0) As AcadEntity
  Dim CirculoEsq3CB(0 To 0) As AcadEntity
  Dim CirculoEsq4CB(0 To 0) As AcadEntity

  Dim RadioEsqCB As Double
  
   RadioEsqCB = GetCellValue(76, 9)
  
  Set CirculoEsq1CB(0) = ThisDrawing.ModelSpace.AddCircle(CentroArcEstrib1CB, RadioEsqCB)
  Set CirculoEsq2CB(0) = ThisDrawing.ModelSpace.AddCircle(CentroArcEstrib2CB, RadioEsqCB)
  Set CirculoEsq3CB(0) = ThisDrawing.ModelSpace.AddCircle(CentroArcEstrib3CB, RadioEsqCB)
  Set CirculoEsq4CB(0) = ThisDrawing.ModelSpace.AddCircle(CentroArcEstrib4CB, RadioEsqCB)

RellenoEsq1CB.AppendOuterLoop (CirculoEsq1CB)
RellenoEsq2CB.AppendOuterLoop (CirculoEsq2CB)
RellenoEsq3CB.AppendOuterLoop (CirculoEsq3CB)
RellenoEsq4CB.AppendOuterLoop (CirculoEsq4CB)

RellenoEsq1CB.Evaluate
RellenoEsq2CB.Evaluate
RellenoEsq3CB.Evaluate
RellenoEsq4CB.Evaluate
 'Barras derecha e izquierda---------------------------------------

 Dim RellenoSecDerCB As AcadHatch
 Dim patternNameSecDerCB As String
  Dim PatternTypeSecDerCB As Long
  Dim bAssociativitySecDerCB As Boolean

  ' Define the hatch
  patternNameSecDerCB = "SOLID"
  PatternTypeSecDerCB = 0
  bAssociativitySecDerCB = True

  ' Create the associative Hatch object

  Set RellenoSecDerCB = ThisDrawing.ModelSpace.AddHatch(PatternTypeSecDerCB, patternNameSecDerCB, bAssociativitySecDerCB)

  ' Create the outer loop for the hatch.
  Dim CirculoDerizqCB(0 To 0) As AcadEntity
Dim CentroSecD_ICB(0 To 2) As Double
  Dim RadioD_ICB As Double
Dim iSecDerIzqCB As Integer
Dim iSecD_ICB As Integer
 Dim SeparacionBarSecD_ICB As Double
 Dim SeparacionSecD_ICB As Double

iSecDerIzqCB = 0
iSecD_ICB = 1
SeparacionBarSecD_ICB = GetCellValue(168, 6)
Dim SepCB As Double

SepCB = 4 + RadioEsqCB + 1

SeparacionSecD_ICB = (GetCellValue(98, 4) - SepCB) - (GetCellValue(98, 7) + SepCB)


   
 
For iSecDerIzqCB = 0 To 1

    For iSecD_ICB = 1 To GetCellValue(23, 1)

        CentroSecD_ICB(0) = GetCellValue(98, 6) + SepCB + (iSecDerIzqCB * SeparacionSecD_ICB): CentroSecD_ICB(1) = GetCellValue(99, 6) - SepCB - (iSecD_ICB * SeparacionBarSecD_ICB): CentroSecD_ICB(2) = 0
        RadioD_ICB = GetCellValue(76, 10)
        Set CirculoDerizqCB(0) = ThisDrawing.ModelSpace.AddCircle(CentroSecD_ICB, RadioD_ICB)
  
        RellenoSecDerCB.AppendOuterLoop (CirculoDerizqCB)

        RellenoSecDerCB.Evaluate

    Next
Next


'Barras Arriba y abajo ---------------------------------------

 Dim RellenoSecAr_AbCB As AcadHatch
 Dim patternNameSecAr_AbCB As String
  Dim PatternTypeSecAr_AbCB As Long
  Dim bAssociativitySecAr_AbCB As Boolean

  ' Define the hatch
  patternNameSecAr_AbCB = "SOLID"
  PatternTypeSecAr_AbCB = 0
  bAssociativitySecAr_AbCB = True

  ' Create the associative Hatch object

  Set RellenoSecAr_AbCB = ThisDrawing.ModelSpace.AddHatch(PatternTypeSecAr_AbCB, patternNameSecAr_AbCB, bAssociativitySecAr_AbCB)

  ' Create the outer loop for the hatch.
  Dim CirculoAr_AbCB(0 To 0) As AcadEntity
Dim CentroSecAr_AbCB(0 To 2) As Double
  Dim RadioAr_AbCB As Double
Dim iSecAr_Ab_ejeyCB As Integer
Dim iSecAr_AbCB As Integer
 Dim SeparacionBarSecAr_AbCB As Double
 Dim SeparacionSecAr_AbCB As Double

iSecAr_Ab_ejeyCB = 0
iSecAr_AbCB = 1
SeparacionBarSecAr_AbCB = GetCellValue(169, 6)
SeparacionSecAr_AbCB = (GetCellValue(99, 6) - SepCB) - (GetCellValue(99, 7) + SepCB)

   
 
 
For iSecAr_Ab_ejeyCB = 0 To 1

    For iSecAr_AbCB = 1 To GetCellValue(59, 1)

        CentroSecAr_AbCB(0) = GetCellValue(98, 6) + SepCB + (iSecAr_AbCB * SeparacionBarSecAr_AbCB): CentroSecAr_AbCB(1) = GetCellValue(99, 6) - SepCB - (iSecAr_Ab_ejeyCB * SeparacionSecAr_AbCB): CentroSecAr_AbCB(2) = 0
        RadioAr_AbCB = GetCellValue(76, 10)
        Set CirculoAr_AbCB(0) = ThisDrawing.ModelSpace.AddCircle(CentroSecAr_AbCB, RadioAr_AbCB)
  
        RellenoSecAr_AbCB.AppendOuterLoop (CirculoAr_AbCB)

        RellenoSecAr_AbCB.Evaluate

   Next
Next



'-------------------------------------------------------------------------------BUG del programa
Dim ObjSS As AcadSelectionSet

With ThisDrawing.Utility


Set ObjSS = ThisDrawing.SelectionSets.Add("TestSelectSS1")

Dim puntoborrar1(0 To 2) As Double
Dim puntoborrar2(0 To 2) As Double



Dim mode As Integer


mode = acSelectionSetWindow
'mode = acSelectionSetCrossing
'mode = acSelectionSetFence
puntoborrar1(0) = -2.5: puntoborrar2(1) = 2.5: puntoborrar1(2) = 0
puntoborrar2(0) = 2.5: puntoborrar2(1) = -2.5: puntoborrar2(2) = 0


'ObjSS.Select acSelectionSetFence, puntoborrar1, puntoborrar2
ObjSS.Select mode, puntoborrar2, puntoborrar1


ObjSS.Highlight True


End With

ThisDrawing.SelectionSets.Item("TestSelectSS1").Erase
ThisDrawing.SelectionSets.Item("TestSelectSS1").Delete

Set Linea1 = ThisDrawing.ModelSpace.AddLine(Punto1, Punto2)

'-------------#################---------------------######################
Dim ObjSS2 As AcadSelectionSet


With ThisDrawing.Utility

Set ObjSS2 = ThisDrawing.SelectionSets.Add("TestSelectSS2")

Dim puntoborrar3(0 To 2) As Double
Dim puntoborrar4(0 To 2) As Double

'mode = acSelectionSetCrossing
'mode = acSelectionSetFence

puntoborrar3(0) = -2.5: puntoborrar3(1) = 50: puntoborrar3(2) = 0
puntoborrar4(0) = 2.5: puntoborrar4(1) = 1: puntoborrar4(2) = 0

'ObjSS.Select acSelectionSetFence, puntoborrar1, puntoborrar2

ObjSS2.Select mode, puntoborrar4, puntoborrar3


ObjSS2.Highlight True

End With

ThisDrawing.SelectionSets.Item("TestSelectSS2").Erase
ThisDrawing.SelectionSets.Item("TestSelectSS2").Delete

Set Linea10 = ThisDrawing.ModelSpace.AddLine(Punto11, Punto12)
'----------------------------------------------------------------------------------fin del bug

Call directrices_en_planta

End Sub

Sub directrices_en_planta()
'corte A planta ------------------------------#########################################

Dim dblPointsCA(5) As Double
Dim dblPoints2CA(5) As Double
Dim dblPoints3CA(5) As Double
Dim dblPoints4CA(5) As Double
Dim dblPoints5CA(5) As Double
Dim dblPoints6CA(5) As Double
Dim dblPoints7CA(5) As Double


Dim Punto1PA(0 To 2) As Double
Dim Punto2PA(0 To 2) As Double

Dim Punto1_2CA(0 To 2) As Double
Dim Punto2_2CA(0 To 2) As Double

Dim Punto1_3CA(0 To 2) As Double
Dim Punto2_3CA(0 To 2) As Double

Dim Punto1_4CA(0 To 2) As Double
Dim Punto2_4CA(0 To 2) As Double

Dim Punto1_5CA(0 To 2) As Double
Dim Punto2_5CA(0 To 2) As Double

Dim Punto1_6CA(0 To 2) As Double
Dim Punto2_6CA(0 To 2) As Double

Dim Punto1_7CA(0 To 2) As Double
Dim Punto2_7CA(0 To 2) As Double

Dim objAcadLeaderCA As AcadLeader
Dim objAcadLeader2CA As AcadLeader
Dim objAcadLeader3CA As AcadLeader
Dim objAcadLeader4CA As AcadLeader
Dim objAcadLeader5CA As AcadLeader
Dim objAcadLeader6CA As AcadLeader
Dim objAcadLeader7CA As AcadLeader

Dim objAcadMtextCA As AcadMText
Dim objAcadMtext2CA As AcadMText
Dim objAcadMtext3CA As AcadMText
Dim objAcadMtext4CA As AcadMText
Dim objAcadMtext5CA As AcadMText
Dim objAcadMtext6CA As AcadMText
Dim objAcadMtext7CA As AcadMText

Dim intLeaderType As Integer
Dim intI As Integer

Dim strMtext As String
Dim strMtext2 As String
Dim strMtext3 As String
Dim strMtext5 As String
Dim strMtext6 As String
Dim strMtext7 As String

ExcelConnect


For iSecAr_Ab_ejey = 0 To 0

    For iSecAr_Ab = 1 To GetCellValue(23, 1)

        CentroSecAr_Ab(0) = GetCellValue(135, 7) + SepCA + iSecAr_Ab * SeparacionBarSecAr_Ab: CentroSecAr_Ab(1) = GetCellValue(136, 7) - SepCA - (iSecAr_Ab_ejey) * SeparacionSecAr_Ab: CentroSecAr_Ab(2) = 0
          
    Next
Next




intLeaderType = acLineWithArrow

Punto1PA(0) = GetCellValue(81, 4): Punto1PA(1) = GetCellValue(82, 4): Punto1PA(2) = 0
Punto2PA(0) = GetCellValue(81, 4) + 5: Punto2PA(1) = GetCellValue(73, 6) + 15: Punto2PA(2) = 0

Punto1_2CA(0) = GetCellValue(84, 5): Punto1_2CA(1) = GetCellValue(85, 5): Punto1_2CA(2) = 0
Punto2_2CA(0) = GetCellValue(84, 5) + 5: Punto2_2CA(1) = GetCellValue(73, 6) + 15: Punto2_2CA(2) = 0

Punto1_3CA(0) = GetCellValue(87, 5): Punto1_3CA(1) = GetCellValue(88, 5): Punto1_3CA(2) = 0
Punto2_3CA(0) = GetCellValue(87, 5) - 5: Punto2_3CA(1) = GetCellValue(73, 6) + 15: Punto2_3CA(2) = 0

Punto1_4CA(0) = GetCellValue(87, 7): Punto1_4CA(1) = GetCellValue(88, 7): Punto1_4CA(2) = 0
Punto2_4CA(0) = GetCellValue(87, 7) - 5: Punto2_4CA(1) = GetCellValue(73, 6) + 15: Punto2_4CA(2) = 0

Punto1_5CA(0) = CentroArcEstrib3(0) + GetCellValue(76, 9): Punto1_5CA(1) = CentroArcEstrib3(1): Punto1_5CA(2) = 0
Punto2_5CA(0) = GetCellValue(75, 6) + 10: Punto2_5CA(1) = GetCellValue(76, 6): Punto2_5CA(2) = 0
 
Punto1_6CA(0) = puntoEstribCA4(0): Punto1_6CA(1) = puntoEstribCA4(1) - (puntoEstribCA4(1) - puntoEstribCA5(1)) / 4: Punto1_6CA(2) = 0
Punto2_6CA(0) = GetCellValue(75, 6) + 10: Punto2_6CA(1) = GetCellValue(76, 6) - 10: Punto2_6CA(2) = 0

Punto1_7CA(0) = CentroSecAr_Ab(0): Punto1_7CA(1) = CentroSecAr_Ab(1) + GetCellValue(76, 10): Punto1_7CA(2) = 0
Punto2_7CA(0) = GetCellValue(75, 6) - 5: Punto2_7CA(1) = GetCellValue(76, 6) + 10: Punto2_7CA(2) = 0


For intI = 0 To 2
dblPointsCA(intI) = Punto1PA(intI)
dblPointsCA(intI + 3) = Punto2PA(intI)

dblPoints2CA(intI) = Punto1_2CA(intI)
dblPoints2CA(intI + 3) = Punto2_2CA(intI)

dblPoints3CA(intI) = Punto1_3CA(intI)
dblPoints3CA(intI + 3) = Punto2_3CA(intI)

dblPoints4CA(intI) = Punto1_4CA(intI)
dblPoints4CA(intI + 3) = Punto2_4CA(intI)

dblPoints5CA(intI) = Punto1_5CA(intI)
dblPoints5CA(intI + 3) = Punto2_5CA(intI)

dblPoints6CA(intI) = Punto1_6CA(intI)
dblPoints6CA(intI + 3) = Punto2_6CA(intI)

dblPoints7CA(intI) = Punto1_7CA(intI)
dblPoints7CA(intI + 3) = Punto2_7CA(intI)

Next


strMtext = GetCellValue2(5, 3)
strMtext2 = GetCellValue2(8, 3)
strMtext3 = GetCellValue2(11, 3)
strMtext5 = GetCellValue2(17, 3)
strMtext6 = GetCellValue2(31, 2)
strMtext7 = GetCellValue2(24, 2)


' Create the text for the leader

Set objAcadMtextCA = ThisDrawing.ModelSpace.AddMText(Punto2PA, Len(strMtext) * ThisDrawing.GetVariable("dimscale"), strMtext)
Set objAcadMtext2CA = ThisDrawing.ModelSpace.AddMText(Punto2_2CA, Len(strMtext2) * ThisDrawing.GetVariable("dimscale"), strMtext2)
Set objAcadMtext3CA = ThisDrawing.ModelSpace.AddMText(Punto2_3CA, Len(strMtext3) * ThisDrawing.GetVariable("dimscale"), strMtext3)
Set objAcadMtext4CA = ThisDrawing.ModelSpace.AddMText(Punto2_4CA, Len(strMtext3) * ThisDrawing.GetVariable("dimscale"), strMtext3)
Set objAcadMtext5CA = ThisDrawing.ModelSpace.AddMText(Punto2_5CA, Len(strMtext5) * ThisDrawing.GetVariable("dimscale"), strMtext5)
Set objAcadMtext6CA = ThisDrawing.ModelSpace.AddMText(Punto2_6CA, Len(strMtext6) * ThisDrawing.GetVariable("dimscale"), strMtext6)
Set objAcadMtext7CA = ThisDrawing.ModelSpace.AddMText(Punto2_7CA, Len(strMtext7) * ThisDrawing.GetVariable("dimscale"), strMtext7)


objAcadMtextCA.Height = 1
objAcadMtext2CA.Height = 1
objAcadMtext3CA.Height = 1
objAcadMtext4CA.Height = 1
objAcadMtext5CA.Height = 1
objAcadMtext6CA.Height = 1
objAcadMtext7CA.Height = 1


' Flip the alignment direction of the text
If Punto2PA(0) > Punto1PA(0) Then
objAcadMtextCA.AttachmentPoint = acAttachmentPointMiddleLeft
Else
objAcadMtextCA.AttachmentPoint = acAttachmentPointMiddleRight
End If
objAcadMtextCA.insertionPoint = Punto2PA

If Punto2_2CA(0) > Punto1_2CA(0) Then
objAcadMtext2CA.AttachmentPoint = acAttachmentPointMiddleLeft
Else
objAcadMtext2CA.AttachmentPoint = acAttachmentPointMiddleRight
End If
objAcadMtext2CA.insertionPoint = Punto2_2CA

If Punto2_3CA(0) > Punto1_3CA(0) Then
objAcadMtext3CA.AttachmentPoint = acAttachmentPointMiddleLeft
Else
objAcadMtext3CA.AttachmentPoint = acAttachmentPointMiddleRight
End If
objAcadMtext3CA.insertionPoint = Punto2_3CA

If Punto2_4CA(0) > Punto1_4CA(0) Then
objAcadMtext4CA.AttachmentPoint = acAttachmentPointMiddleLeft
Else
objAcadMtext4CA.AttachmentPoint = acAttachmentPointMiddleRight
End If
objAcadMtext4CA.insertionPoint = Punto2_4CA

If Punto2_5CA(0) > Punto1_5CA(0) Then
objAcadMtext5CA.AttachmentPoint = acAttachmentPointMiddleLeft
Else
objAcadMtext5CA.AttachmentPoint = acAttachmentPointMiddleRight
End If
objAcadMtext5CA.insertionPoint = Punto2_5CA

If Punto2_6CA(0) > Punto1_6CA(0) Then
objAcadMtext6CA.AttachmentPoint = acAttachmentPointMiddleLeft
Else
objAcadMtext6CA.AttachmentPoint = acAttachmentPointMiddleRight
End If
objAcadMtext6CA.insertionPoint = Punto2_6CA

If Punto2_7CA(0) > Punto1_7CA(0) Then
objAcadMtext7CA.AttachmentPoint = acAttachmentPointMiddleLeft
Else
objAcadMtext7CA.AttachmentPoint = acAttachmentPointMiddleRight
End If
objAcadMtext7CA.insertionPoint = Punto2_7CA
'Create the leader object
Set objAcadLeaderCA = ThisDrawing.ModelSpace.AddLeader(dblPointsCA, objAcadMtextCA, intLeaderType)
Set objAcadLeader2CA = ThisDrawing.ModelSpace.AddLeader(dblPoints2CA, objAcadMtext2CA, intLeaderType)
Set objAcadLeader3CA = ThisDrawing.ModelSpace.AddLeader(dblPoints3CA, objAcadMtext3CA, intLeaderType)
Set objAcadLeader4CA = ThisDrawing.ModelSpace.AddLeader(dblPoints4CA, objAcadMtext4CA, intLeaderType)
Set objAcadLeader5CA = ThisDrawing.ModelSpace.AddLeader(dblPoints5CA, objAcadMtext5CA, intLeaderType)
Set objAcadLeader6CA = ThisDrawing.ModelSpace.AddLeader(dblPoints6CA, objAcadMtext6CA, intLeaderType)
Set objAcadLeader7CA = ThisDrawing.ModelSpace.AddLeader(dblPoints7CA, objAcadMtext7CA, intLeaderType)

objAcadLeaderCA.ArrowheadSize = 2.5
objAcadLeader2CA.ArrowheadSize = 2.5
objAcadLeader3CA.ArrowheadSize = 2.5
objAcadLeader4CA.ArrowheadSize = 2.5
objAcadLeader5CA.ArrowheadSize = 2.5
objAcadLeader6CA.ArrowheadSize = 2.5
objAcadLeader7CA.ArrowheadSize = 2.5

objAcadLeaderCA.Layer = "acotaciones"
objAcadLeader2CA.Layer = "acotaciones"
objAcadLeader3CA.Layer = "acotaciones"
objAcadLeader4CA.Layer = "acotaciones"
objAcadLeader5CA.Layer = "acotaciones"
objAcadLeader6CA.Layer = "acotaciones"
objAcadLeader7CA.Layer = "acotaciones"

objAcadLeaderCA.TextGap = 1
objAcadLeader2CA.TextGap = 1
objAcadLeader3CA.TextGap = 1
objAcadLeader4CA.TextGap = 1
objAcadLeader5CA.TextGap = 1
objAcadLeader6CA.TextGap = 1
objAcadLeader7CA.TextGap = 1

objAcadLeaderCA.Update
objAcadLeader2CA.Update
objAcadLeader3CA.Update
objAcadLeader4CA.Update
objAcadLeader5CA.Update
objAcadLeader6CA.Update
objAcadLeader7CA.Update

If CellAs3 = 0 Then
 objAcadLeader3CA.Delete
objAcadLeader4CA.Delete
objAcadMtext3CA.Delete
objAcadMtext4CA.Delete
End If


'corte B planta ------------------------------#########################################

Dim dblPointsPB(5) As Double
Dim dblPoints2PB(5) As Double
Dim dblPoints3PB(5) As Double
Dim dblPoints4PB(5) As Double
Dim dblPoints5PB(5) As Double
Dim dblPoints6PB(5) As Double
Dim dblPoints7PB(5) As Double


Dim Punto1PB(0 To 2) As Double
Dim Punto2PB(0 To 2) As Double

Dim Punto1_2PB(0 To 2) As Double
Dim Punto2_2PB(0 To 2) As Double

Dim Punto1_3PB(0 To 2) As Double
Dim Punto2_3PB(0 To 2) As Double

Dim Punto1_4PB(0 To 2) As Double
Dim Punto2_4PB(0 To 2) As Double

Dim Punto1_5PB(0 To 2) As Double
Dim Punto2_5PB(0 To 2) As Double

Dim Punto1_6PB(0 To 2) As Double
Dim Punto2_6PB(0 To 2) As Double

Dim Punto1_7PB(0 To 2) As Double
Dim Punto2_7PB(0 To 2) As Double

Dim objAcadLeaderPB As AcadLeader
Dim objAcadLeader2PB As AcadLeader
Dim objAcadLeader3PB As AcadLeader
Dim objAcadLeader4PB As AcadLeader
Dim objAcadLeader5PB As AcadLeader
Dim objAcadLeader6PB As AcadLeader
Dim objAcadLeader7PB As AcadLeader

Dim objAcadMtextPB As AcadMText
Dim objAcadMtext2PB As AcadMText
Dim objAcadMtext3PB As AcadMText
Dim objAcadMtext4PB As AcadMText
Dim objAcadMtext5PB As AcadMText
Dim objAcadMtext6PB As AcadMText
Dim objAcadMtext7PB As AcadMText

ExcelConnect

Punto1PB(0) = GetCellValue(101, 4): Punto1PB(1) = GetCellValue(102, 4): Punto1PB(2) = 0
Punto2PB(0) = GetCellValue(101, 4) - 5: Punto2PB(1) = GetCellValue(93, 6) + 15: Punto2PB(2) = 0

Punto1_2PB(0) = GetCellValue(104, 4): Punto1_2PB(1) = GetCellValue(105, 4): Punto1_2PB(2) = 0
Punto2_2PB(0) = GetCellValue(92, 4) + 10: Punto2_2PB(1) = GetCellValue(105, 4) + 10: Punto2_2PB(2) = 0

Punto1_3PB(0) = GetCellValue(107, 4): Punto1_3PB(1) = GetCellValue(108, 4): Punto1_3PB(2) = 0
Punto2_3PB(0) = GetCellValue(92, 4) + 10: Punto2_3PB(1) = GetCellValue(108, 4) + 10: Punto2_3PB(2) = 0

Punto1_4PB(0) = GetCellValue(107, 6): Punto1_4PB(1) = GetCellValue(108, 6): Punto1_4PB(2) = 0
Punto2_4PB(0) = GetCellValue(92, 4) + 10: Punto2_4PB(1) = GetCellValue(73, 6): Punto2_4PB(2) = 0

Punto1_5PB(0) = CentroArcEstrib1CB(0) + GetCellValue(76, 9): Punto1_5PB(1) = CentroArcEstrib1CB(1): Punto1_5PB(2) = 0
Punto2_5PB(0) = GetCellValue(95, 4) + 10: Punto2_5PB(1) = CentroArcEstrib1CB(1) - 5: Punto2_5PB(2) = 0
 
Punto1_6PB(0) = puntoEstribCB4(0) - (puntoEstribCB4(0) - puntoEstribCB5(0)) / 4: Punto1_6PB(1) = puntoEstribCB2(1): Punto1_6PB(2) = 0
Punto2_6PB(0) = puntoEstribCB4(0) - (puntoEstribCB4(0) - puntoEstribCB5(0)) / 4 + 5: Punto2_6PB(1) = GetCellValue(96, 5) + 10: Punto2_6PB(2) = 0

Punto1_7PB(0) = CentroSecD_ICB(0) + GetCellValue(76, 10): Punto1_7PB(1) = CentroSecD_ICB(1): Punto1_7PB(2) = 0
Punto2_7PB(0) = GetCellValue(95, 5) + 10: Punto2_7PB(1) = GetCellValue(96, 5) - 10: Punto2_7PB(2) = 0


For intI = 0 To 2
dblPointsPB(intI) = Punto1PB(intI)
dblPointsPB(intI + 3) = Punto2PB(intI)

dblPoints2PB(intI) = Punto1_2PB(intI)
dblPoints2PB(intI + 3) = Punto2_2PB(intI)

dblPoints3PB(intI) = Punto1_3PB(intI)
dblPoints3PB(intI + 3) = Punto2_3PB(intI)

dblPoints4PB(intI) = Punto1_4PB(intI)
dblPoints4PB(intI + 3) = Punto2_4PB(intI)

dblPoints5PB(intI) = Punto1_5PB(intI)
dblPoints5PB(intI + 3) = Punto2_5PB(intI)

dblPoints6PB(intI) = Punto1_6PB(intI)
dblPoints6PB(intI + 3) = Punto2_6PB(intI)

dblPoints7PB(intI) = Punto1_7PB(intI)
dblPoints7PB(intI + 3) = Punto2_7PB(intI)

Next

' Create the text for the leader

Set objAcadMtextPB = ThisDrawing.ModelSpace.AddMText(Punto2PB, Len(strMtext) * ThisDrawing.GetVariable("dimscale"), strMtext)
Set objAcadMtext2PB = ThisDrawing.ModelSpace.AddMText(Punto2_2PB, Len(strMtext2) * ThisDrawing.GetVariable("dimscale"), strMtext2)
Set objAcadMtext3PB = ThisDrawing.ModelSpace.AddMText(Punto2_3PB, Len(strMtext3) * ThisDrawing.GetVariable("dimscale"), strMtext3)
Set objAcadMtext4PB = ThisDrawing.ModelSpace.AddMText(Punto2_4PB, Len(strMtext3) * ThisDrawing.GetVariable("dimscale"), strMtext3)
Set objAcadMtext5PB = ThisDrawing.ModelSpace.AddMText(Punto2_5PB, Len(strMtext5) * ThisDrawing.GetVariable("dimscale"), strMtext5)
Set objAcadMtext6PB = ThisDrawing.ModelSpace.AddMText(Punto2_6PB, Len(strMtext6) * ThisDrawing.GetVariable("dimscale"), strMtext6)
Set objAcadMtext7PB = ThisDrawing.ModelSpace.AddMText(Punto2_7PB, Len(strMtext7) * ThisDrawing.GetVariable("dimscale"), strMtext7)


objAcadMtextPB.Height = 1
objAcadMtext2PB.Height = 1
objAcadMtext3PB.Height = 1
objAcadMtext4PB.Height = 1
objAcadMtext5PB.Height = 1
objAcadMtext6PB.Height = 1
objAcadMtext7PB.Height = 1


' Flip the alignment direction of the text
If Punto2PB(0) > Punto1PB(0) Then
objAcadMtextPB.AttachmentPoint = acAttachmentPointMiddleLeft
Else
objAcadMtextPB.AttachmentPoint = acAttachmentPointMiddleRight
End If
objAcadMtextPB.insertionPoint = Punto2PB

If Punto2_2PB(0) > Punto1_2PB(0) Then
objAcadMtext2PB.AttachmentPoint = acAttachmentPointMiddleLeft
Else
objAcadMtext2PB.AttachmentPoint = acAttachmentPointMiddleRight
End If
objAcadMtext2PB.insertionPoint = Punto2_2PB

If Punto2_3PB(0) > Punto1_3PB(0) Then
objAcadMtext3PB.AttachmentPoint = acAttachmentPointMiddleLeft
Else
objAcadMtext3PB.AttachmentPoint = acAttachmentPointMiddleRight
End If
objAcadMtext3PB.insertionPoint = Punto2_3PB

If Punto2_4PB(0) > Punto1_4PB(0) Then
objAcadMtext4PB.AttachmentPoint = acAttachmentPointMiddleLeft
Else
objAcadMtext4PB.AttachmentPoint = acAttachmentPointMiddleRight
End If
objAcadMtext4PB.insertionPoint = Punto2_4PB

If Punto2_5PB(0) > Punto1_5PB(0) Then
objAcadMtext5PB.AttachmentPoint = acAttachmentPointMiddleLeft
Else
objAcadMtext5PB.AttachmentPoint = acAttachmentPointMiddleRight
End If
objAcadMtext5PB.insertionPoint = Punto2_5PB

If Punto2_6PB(0) > Punto1_6PB(0) Then
objAcadMtext6PB.AttachmentPoint = acAttachmentPointMiddleLeft
Else
objAcadMtext6PB.AttachmentPoint = acAttachmentPointMiddleRight
End If
objAcadMtext6PB.insertionPoint = Punto2_6PB

If Punto2_7PB(0) > Punto1_7PB(0) Then
objAcadMtext7PB.AttachmentPoint = acAttachmentPointMiddleLeft
Else
objAcadMtext7PB.AttachmentPoint = acAttachmentPointMiddleRight
End If
objAcadMtext7PB.insertionPoint = Punto2_7PB
'Create the leader object
Set objAcadLeaderPB = ThisDrawing.ModelSpace.AddLeader(dblPointsPB, objAcadMtextPB, intLeaderType)
Set objAcadLeader2PB = ThisDrawing.ModelSpace.AddLeader(dblPoints2PB, objAcadMtext2PB, intLeaderType)
Set objAcadLeader3PB = ThisDrawing.ModelSpace.AddLeader(dblPoints3PB, objAcadMtext3PB, intLeaderType)
Set objAcadLeader4PB = ThisDrawing.ModelSpace.AddLeader(dblPoints4PB, objAcadMtext4PB, intLeaderType)
Set objAcadLeader5PB = ThisDrawing.ModelSpace.AddLeader(dblPoints5PB, objAcadMtext5PB, intLeaderType)
Set objAcadLeader6PB = ThisDrawing.ModelSpace.AddLeader(dblPoints6PB, objAcadMtext6PB, intLeaderType)
Set objAcadLeader7PB = ThisDrawing.ModelSpace.AddLeader(dblPoints7PB, objAcadMtext7PB, intLeaderType)
objAcadLeaderPB.ArrowheadSize = 2.5
objAcadLeader2PB.ArrowheadSize = 2.5
objAcadLeader3PB.ArrowheadSize = 2.5
objAcadLeader4PB.ArrowheadSize = 2.5
objAcadLeader5PB.ArrowheadSize = 2.5
objAcadLeader6PB.ArrowheadSize = 2.5
objAcadLeader7PB.ArrowheadSize = 2.5


objAcadLeaderPB.Layer = "acotaciones"
objAcadLeader2PB.Layer = "acotaciones"
objAcadLeader3PB.Layer = "acotaciones"
objAcadLeader4PB.Layer = "acotaciones"
objAcadLeader5PB.Layer = "acotaciones"
objAcadLeader6PB.Layer = "acotaciones"
objAcadLeader7PB.Layer = "acotaciones"

objAcadLeaderPB.TextGap = 1
objAcadLeader2PB.TextGap = 1
objAcadLeader3PB.TextGap = 1
objAcadLeader4PB.TextGap = 1
objAcadLeader5PB.TextGap = 1
objAcadLeader6PB.TextGap = 1
objAcadLeader7PB.TextGap = 1

objAcadLeaderPB.Update
objAcadLeader2PB.Update
objAcadLeader3PB.Update
objAcadLeader4PB.Update
objAcadLeader5PB.Update
objAcadLeader6PB.Update
objAcadLeader7PB.Update

If CellAs3 = 0 Then
objAcadLeader3PB.Delete
objAcadLeader4PB.Delete
objAcadMtext3PB.Delete
objAcadMtext4PB.Delete
End If

End Sub

Sub directices()

'Anotaciones aceros flechas

'corte A transversal

Dim dblPoints(5) As Double
Dim dblPoints2(5) As Double
Dim dblPoints3(5) As Double
Dim dblPoints4(5) As Double
Dim dblPoints5(5) As Double
Dim dblPoints6(5) As Double
Dim dblPoints7(5) As Double


Dim Punto1AT(0 To 2) As Double
Dim Punto2AT(0 To 2) As Double

Dim Punto1_2(0 To 2) As Double
Dim Punto2_2(0 To 2) As Double

Dim Punto1_3(0 To 2) As Double
Dim Punto2_3(0 To 2) As Double

Dim Punto1_4(0 To 2) As Double
Dim Punto2_4(0 To 2) As Double

Dim Punto1_5(0 To 2) As Double
Dim Punto2_5(0 To 2) As Double

Dim Punto1_6(0 To 2) As Double
Dim Punto2_6(0 To 2) As Double

Dim Punto1_7(0 To 2) As Double
Dim Punto2_7(0 To 2) As Double


Dim objAcadLeader As AcadLeader
Dim objAcadLeader2 As AcadLeader
Dim objAcadLeader3 As AcadLeader
Dim objAcadLeader4 As AcadLeader
Dim objAcadLeader5 As AcadLeader
Dim objAcadLeader6 As AcadLeader
Dim objAcadLeader7 As AcadLeader

Dim objAcadMtext As AcadMText
Dim objAcadMtext2 As AcadMText
Dim objAcadMtext3 As AcadMText
Dim objAcadMtext4 As AcadMText
Dim objAcadMtext5 As AcadMText
Dim objAcadMtext6 As AcadMText
Dim objAcadMtext7 As AcadMText

Dim intLeaderType As Integer
Dim intI As Integer

Dim strMtext As String
Dim strMtext2 As String
Dim strMtext3 As String
Dim strMtext5 As String
Dim strMtext6 As String
Dim strMtext7 As String

'Zoom ventana


Dim myPoint1(0 To 2) As Double
Dim myPoint2(0 To 2) As Double

ExcelConnect

myPoint1(0) = GetCellValue(72, 12) - 15: myPoint1(1) = GetCellValue(3, 16) + 15: myPoint1(2) = 0
myPoint2(0) = GetCellValue(92, 13) + 15: myPoint2(1) = GetCellValue(93, 11) - 15: myPoint2(2) = 0

ZoomWindow myPoint1, myPoint2


ExcelConnect

CellAs3 = GetCellValue(11, 1)

intLeaderType = acLineWithArrow

Punto1AT(0) = GetCellValue(111, 4): Punto1AT(1) = GetCellValue(112, 4): Punto1AT(2) = 0
Punto2AT(0) = GetCellValue(111, 4) - 5: Punto2AT(1) = -15: Punto2AT(2) = 0

Punto1_2(0) = GetCellValue(111, 7): Punto1_2(1) = GetCellValue(112, 7): Punto1_2(2) = 0
Punto2_2(0) = GetCellValue(111, 7) + 5: Punto2_2(1) = GetCellValue(3, 7) + 15: Punto2_2(2) = 0

Punto1_3(0) = GetCellValue(111, 5): Punto1_3(1) = GetCellValue(112, 5): Punto1_3(2) = 0
Punto2_3(0) = GetCellValue(111, 5) - 5: Punto2_3(1) = GetCellValue(3, 7) + 15: Punto2_3(2) = 0

Punto1_4(0) = GetCellValue(111, 6): Punto1_4(1) = GetCellValue(112, 6): Punto1_4(2) = 0
Punto2_4(0) = GetCellValue(111, 6) + 5: Punto2_4(1) = GetCellValue(3, 7) + 15: Punto2_4(2) = 0

Punto1_5(0) = GetCellValue(20, 8): Punto1_5(1) = GetCellValue(21, 8): Punto1_5(2) = 0
Punto2_5(0) = GetCellValue(20, 8) + 5: Punto2_5(1) = GetCellValue(3, 7) + 15: Punto2_5(2) = 0

Punto1_6(0) = GetCellValue(31, 6): Punto1_6(1) = GetCellValue(32, 6): Punto1_6(2) = 0
Punto2_6(0) = GetCellValue(2, 8) + 5: Punto2_6(1) = GetCellValue(3, 8) + 30: Punto2_6(2) = 0

Punto1_7(0) = GetCellValue(23, 4): Punto1_7(1) = GetCellValue(24, 4): Punto1_7(2) = 0
Punto2_7(0) = GetCellValue(2, 11) - 10: Punto2_7(1) = GetCellValue(3, 11) - 10: Punto2_7(2) = 0


For intI = 0 To 2
dblPoints(intI) = Punto1AT(intI)
dblPoints(intI + 3) = Punto2AT(intI)

dblPoints2(intI) = Punto1_2(intI)
dblPoints2(intI + 3) = Punto2_2(intI)

dblPoints3(intI) = Punto1_3(intI)
dblPoints3(intI + 3) = Punto2_3(intI)

dblPoints4(intI) = Punto1_4(intI)
dblPoints4(intI + 3) = Punto2_4(intI)

dblPoints5(intI) = Punto1_5(intI)
dblPoints5(intI + 3) = Punto2_5(intI)

dblPoints6(intI) = Punto1_6(intI)
dblPoints6(intI + 3) = Punto2_6(intI)

dblPoints7(intI) = Punto1_7(intI)
dblPoints7(intI + 3) = Punto2_7(intI)

Next


strMtext = GetCellValue2(5, 3)
strMtext2 = GetCellValue2(8, 3)
strMtext3 = GetCellValue2(11, 3)
strMtext5 = GetCellValue2(17, 3)
strMtext6 = GetCellValue2(31, 2)
strMtext7 = GetCellValue2(24, 2)


' Create the text for the leader

Set objAcadMtext = ThisDrawing.ModelSpace.AddMText(Punto2AT, Len(strMtext) * ThisDrawing.GetVariable("dimscale"), strMtext)
Set objAcadMtext2 = ThisDrawing.ModelSpace.AddMText(Punto2_2, Len(strMtext2) * ThisDrawing.GetVariable("dimscale"), strMtext2)
Set objAcadMtext3 = ThisDrawing.ModelSpace.AddMText(Punto2_3, Len(strMtext3) * ThisDrawing.GetVariable("dimscale"), strMtext3)
Set objAcadMtext4 = ThisDrawing.ModelSpace.AddMText(Punto2_4, Len(strMtext3) * ThisDrawing.GetVariable("dimscale"), strMtext3)
Set objAcadMtext5 = ThisDrawing.ModelSpace.AddMText(Punto2_5, Len(strMtext5) * ThisDrawing.GetVariable("dimscale"), strMtext5)
Set objAcadMtext6 = ThisDrawing.ModelSpace.AddMText(Punto2_6, Len(strMtext6) * ThisDrawing.GetVariable("dimscale"), strMtext6)
Set objAcadMtext7 = ThisDrawing.ModelSpace.AddMText(Punto2_7, Len(strMtext7) * ThisDrawing.GetVariable("dimscale"), strMtext7)


objAcadMtext.Height = 1
objAcadMtext2.Height = 1
objAcadMtext3.Height = 1
objAcadMtext4.Height = 1
objAcadMtext5.Height = 1
objAcadMtext6.Height = 1
objAcadMtext7.Height = 1


' Flip the alignment direction of the text
If Punto2AT(0) > Punto1AT(0) Then
objAcadMtext.AttachmentPoint = acAttachmentPointMiddleLeft
Else
objAcadMtext.AttachmentPoint = acAttachmentPointMiddleRight
End If
objAcadMtext.insertionPoint = Punto2AT

If Punto2_2(0) > Punto1_2(0) Then
objAcadMtext2.AttachmentPoint = acAttachmentPointMiddleLeft
Else
objAcadMtext2.AttachmentPoint = acAttachmentPointMiddleRight
End If
objAcadMtext2.insertionPoint = Punto2_2

If Punto2_3(0) > Punto1_3(0) Then
objAcadMtext3.AttachmentPoint = acAttachmentPointMiddleLeft
Else
objAcadMtext3.AttachmentPoint = acAttachmentPointMiddleRight
End If
objAcadMtext3.insertionPoint = Punto2_3

If Punto2_4(0) > Punto1_4(0) Then
objAcadMtext4.AttachmentPoint = acAttachmentPointMiddleLeft
Else
objAcadMtext4.AttachmentPoint = acAttachmentPointMiddleRight
End If
objAcadMtext4.insertionPoint = Punto2_4

If Punto2_5(0) > Punto1_5(0) Then
objAcadMtext5.AttachmentPoint = acAttachmentPointMiddleLeft
Else
objAcadMtext5.AttachmentPoint = acAttachmentPointMiddleRight
End If
objAcadMtext5.insertionPoint = Punto2_5

If Punto2_6(0) > Punto1_6(0) Then
objAcadMtext6.AttachmentPoint = acAttachmentPointMiddleLeft
Else
objAcadMtext6.AttachmentPoint = acAttachmentPointMiddleRight
End If
objAcadMtext6.insertionPoint = Punto2_6

If Punto2_7(0) > Punto1_7(0) Then
objAcadMtext7.AttachmentPoint = acAttachmentPointMiddleLeft
Else
objAcadMtext7.AttachmentPoint = acAttachmentPointMiddleRight
End If
objAcadMtext7.insertionPoint = Punto2_7
'Create the leader object
Set objAcadLeader = ThisDrawing.ModelSpace.AddLeader(dblPoints, objAcadMtext, intLeaderType)
Set objAcadLeader2 = ThisDrawing.ModelSpace.AddLeader(dblPoints2, objAcadMtext2, intLeaderType)
Set objAcadLeader3 = ThisDrawing.ModelSpace.AddLeader(dblPoints3, objAcadMtext3, intLeaderType)
Set objAcadLeader4 = ThisDrawing.ModelSpace.AddLeader(dblPoints4, objAcadMtext4, intLeaderType)
Set objAcadLeader5 = ThisDrawing.ModelSpace.AddLeader(dblPoints5, objAcadMtext5, intLeaderType)
Set objAcadLeader6 = ThisDrawing.ModelSpace.AddLeader(dblPoints6, objAcadMtext6, intLeaderType)
Set objAcadLeader7 = ThisDrawing.ModelSpace.AddLeader(dblPoints7, objAcadMtext7, intLeaderType)

objAcadLeader.ArrowheadSize = 2.5
objAcadLeader2.ArrowheadSize = 2.5
objAcadLeader3.ArrowheadSize = 2.5
objAcadLeader4.ArrowheadSize = 2.5
objAcadLeader5.ArrowheadSize = 2.5
objAcadLeader6.ArrowheadSize = 2.5
objAcadLeader7.ArrowheadSize = 2.5

objAcadLeader.Layer = "acotaciones"
objAcadLeader2.Layer = "acotaciones"
objAcadLeader3.Layer = "acotaciones"
objAcadLeader4.Layer = "acotaciones"
objAcadLeader5.Layer = "acotaciones"
objAcadLeader6.Layer = "acotaciones"
objAcadLeader7.Layer = "acotaciones"

objAcadLeader.TextGap = 1
objAcadLeader2.TextGap = 1
objAcadLeader3.TextGap = 1
objAcadLeader4.TextGap = 1
objAcadLeader5.TextGap = 1
objAcadLeader6.TextGap = 1
objAcadLeader7.TextGap = 1

objAcadLeader.Update
objAcadLeader2.Update
objAcadLeader3.Update
objAcadLeader4.Update
objAcadLeader5.Update
objAcadLeader6.Update
objAcadLeader7.Update

If CellAs3 = 0 Then
objAcadLeader3.Delete
objAcadLeader4.Delete
objAcadMtext3.Delete
objAcadMtext4.Delete
End If

'corte B transversal-------------------------###############################################


Dim dblPointsCB(5) As Double
Dim dblPoints2CB(5) As Double
'Dim dblPoints3(5) As Double
'Dim dblPoints4(5) As Double
Dim dblPoints5CB(5) As Double
Dim dblPoints6CB(5) As Double
Dim dblPoints7CB(5) As Double


Dim Punto1BT(0 To 2) As Double
Dim Punto2BT(0 To 2) As Double

Dim Punto1_2CB(0 To 2) As Double
Dim Punto2_2CB(0 To 2) As Double

Dim Punto1_5CB(0 To 2) As Double
Dim Punto2_5CB(0 To 2) As Double

Dim Punto1_6CB(0 To 2) As Double
Dim Punto2_6CB(0 To 2) As Double

Dim Punto1_7CB(0 To 2) As Double
Dim Punto2_7CB(0 To 2) As Double


Dim objAcadLeaderCB As AcadLeader
Dim objAcadLeader2CB As AcadLeader
Dim objAcadLeader5CB As AcadLeader
Dim objAcadLeader6CB As AcadLeader
Dim objAcadLeader7CB As AcadLeader

Dim objAcadMtextCB As AcadMText
Dim objAcadMtext2CB As AcadMText
Dim objAcadMtext5CB As AcadMText
Dim objAcadMtext6CB As AcadMText
Dim objAcadMtext7CB As AcadMText

Dim strMtextCB As String
Dim strMtext2CB As String
Dim strMtext5CB As String
Dim strMtext6CB As String
Dim strMtext7CB As String

ExcelConnect

Punto1BT(0) = GetCellValue(114, 4): Punto1BT(1) = GetCellValue(115, 4): Punto1BT(2) = 0
Punto2BT(0) = GetCellValue(114, 4) - 5: Punto2BT(1) = -15: Punto2BT(2) = 0

Punto1_2CB(0) = GetCellValue(114, 7): Punto1_2CB(1) = GetCellValue(115, 7): Punto1_2CB(2) = 0
Punto2_2CB(0) = GetCellValue(114, 7) + 5: Punto2_2CB(1) = GetCellValue(3, 7) + 15: Punto2_2CB(2) = 0


Punto1_5CB(0) = GetCellValue(56, 8): Punto1_5CB(1) = GetCellValue(57, 8): Punto1_5CB(2) = 0
Punto2_5CB(0) = GetCellValue(56, 8) + 5: Punto2_5CB(1) = GetCellValue(3, 7) + 15: Punto2_5CB(2) = 0

Punto1_6CB(0) = GetCellValue(67, 6): Punto1_6CB(1) = GetCellValue(68, 6): Punto1_6CB(2) = 0
Punto2_6CB(0) = GetCellValue(38, 8) + 5: Punto2_6CB(1) = GetCellValue(39, 8) + 30: Punto2_6CB(2) = 0

Punto1_7CB(0) = GetCellValue(59, 4): Punto1_7CB(1) = GetCellValue(60, 4): Punto1_7CB(2) = 0
Punto2_7CB(0) = GetCellValue(38, 11) - 10: Punto2_7CB(1) = GetCellValue(39, 11): Punto2_7CB(2) = 0


For intI = 0 To 2
dblPointsCB(intI) = Punto1BT(intI)
dblPointsCB(intI + 3) = Punto2BT(intI)

dblPoints2CB(intI) = Punto1_2CB(intI)
dblPoints2CB(intI + 3) = Punto2_2CB(intI)

dblPoints5CB(intI) = Punto1_5CB(intI)
dblPoints5CB(intI + 3) = Punto2_5CB(intI)

dblPoints6CB(intI) = Punto1_6CB(intI)
dblPoints6CB(intI + 3) = Punto2_6CB(intI)

dblPoints7CB(intI) = Punto1_7CB(intI)
dblPoints7CB(intI + 3) = Punto2_7CB(intI)

Next

' Create the text for the leader

Set objAcadMtextCB = ThisDrawing.ModelSpace.AddMText(Punto2BT, Len(strMtext) * ThisDrawing.GetVariable("dimscale"), strMtext)
Set objAcadMtext2CB = ThisDrawing.ModelSpace.AddMText(Punto2_2CB, Len(strMtext2) * ThisDrawing.GetVariable("dimscale"), strMtext2)
Set objAcadMtext5CB = ThisDrawing.ModelSpace.AddMText(Punto2_5CB, Len(strMtext5) * ThisDrawing.GetVariable("dimscale"), strMtext5)
Set objAcadMtext6CB = ThisDrawing.ModelSpace.AddMText(Punto2_6CB, Len(strMtext6) * ThisDrawing.GetVariable("dimscale"), strMtext6)
Set objAcadMtext7CB = ThisDrawing.ModelSpace.AddMText(Punto2_7CB, Len(strMtext7) * ThisDrawing.GetVariable("dimscale"), strMtext7)


objAcadMtextCB.Height = 1
objAcadMtext2CB.Height = 1
objAcadMtext5CB.Height = 1
objAcadMtext6CB.Height = 1
objAcadMtext7CB.Height = 1


' Flip the alignment direction of the text
If Punto2BT(0) > Punto1BT(0) Then
objAcadMtextCB.AttachmentPoint = acAttachmentPointMiddleLeft
Else
objAcadMtextCB.AttachmentPoint = acAttachmentPointMiddleRight
End If
objAcadMtextCB.insertionPoint = Punto2BT

If Punto2_2CB(0) > Punto1_2CB(0) Then
objAcadMtext2CB.AttachmentPoint = acAttachmentPointMiddleLeft
Else
objAcadMtext2CB.AttachmentPoint = acAttachmentPointMiddleRight
End If
objAcadMtext2CB.insertionPoint = Punto2_2CB

If Punto2_5CB(0) > Punto1_5CB(0) Then
objAcadMtext5CB.AttachmentPoint = acAttachmentPointMiddleLeft
Else
objAcadMtext5CB.AttachmentPoint = acAttachmentPointMiddleRight
End If
objAcadMtext5CB.insertionPoint = Punto2_5CB

If Punto2_6CB(0) > Punto1_6CB(0) Then
objAcadMtext6CB.AttachmentPoint = acAttachmentPointMiddleLeft
Else
objAcadMtext6CB.AttachmentPoint = acAttachmentPointMiddleRight
End If
objAcadMtext6CB.insertionPoint = Punto2_6CB

If Punto2_7CB(0) > Punto1_7CB(0) Then
objAcadMtext7CB.AttachmentPoint = acAttachmentPointMiddleLeft
Else
objAcadMtext7CB.AttachmentPoint = acAttachmentPointMiddleRight
End If
objAcadMtext7CB.insertionPoint = Punto2_7CB
'Create the leader object
Set objAcadLeaderCB = ThisDrawing.ModelSpace.AddLeader(dblPointsCB, objAcadMtextCB, intLeaderType)
Set objAcadLeader2CB = ThisDrawing.ModelSpace.AddLeader(dblPoints2CB, objAcadMtext2CB, intLeaderType)
Set objAcadLeader5CB = ThisDrawing.ModelSpace.AddLeader(dblPoints5CB, objAcadMtext5CB, intLeaderType)
Set objAcadLeader6CB = ThisDrawing.ModelSpace.AddLeader(dblPoints6CB, objAcadMtext6CB, intLeaderType)
Set objAcadLeader7CB = ThisDrawing.ModelSpace.AddLeader(dblPoints7CB, objAcadMtext7CB, intLeaderType)

objAcadLeaderCB.ArrowheadSize = 2.5
objAcadLeader2CB.ArrowheadSize = 2.5
objAcadLeader5CB.ArrowheadSize = 2.5
objAcadLeader6CB.ArrowheadSize = 2.5
objAcadLeader7CB.ArrowheadSize = 2.5

objAcadLeaderCB.Layer = "acotaciones"
objAcadLeader2CB.Layer = "acotaciones"
objAcadLeader5CB.Layer = "acotaciones"
objAcadLeader6CB.Layer = "acotaciones"
objAcadLeader7CB.Layer = "acotaciones"

objAcadLeaderCB.TextGap = 1
objAcadLeader2CB.TextGap = 1
objAcadLeader5CB.TextGap = 1
objAcadLeader6CB.TextGap = 1
objAcadLeader7CB.TextGap = 1

objAcadLeaderCB.Update
objAcadLeader2CB.Update
objAcadLeader5CB.Update
objAcadLeader6CB.Update
objAcadLeader7CB.Update



Call CorteA_transversal

End Sub























