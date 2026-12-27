# Dibujo automático de zapatas: de Excel a AutoCAD

Herramienta que calcula zapatas de fundación en Excel y dibuja sus plantas y cortes, con armaduras, directamente en AutoCAD mediante VBA. Proyecto académico de Ingeniería Civil.

![Demostración](demo/demo.gif)

[Video completo](demo/Demostracion.mp4)

## Qué hace
- Dimensiona fundaciones a partir de los datos de entrada: zapatas aisladas, de medianería, esquineras, combinadas, con viga y losa de fundación
- Genera en una hoja las coordenadas del dibujo y del acero
- Dibuja en AutoCAD las plantas y los cortes por capas

## Contenido
| Carpeta | Qué hay |
|---|---|
| `v1-excel-autocad/` | Planilla de cálculo, macros de AutoCAD (zapata aislada y esquinera) y dibujo con las capas configuradas |
| `v2-formulario/` | Versión posterior con formulario, y sus macros en texto |
| `demo/` | Video y animación |

## Cómo usarlo
Requiere Windows, Excel y AutoCAD con el complemento VBA.

1. Abre en Excel `Calculos6.4.xlsx` y en AutoCAD `Plantilla-capas-zapatas.dwg`.
2. En el editor VBA de AutoCAD importa el código de `ZapataAislada.cls`.
3. Cambia la ruta `C:\ruta\al\archivo\` por la carpeta donde guardaste la planilla.
4. Ejecuta las macros de planta y corte.

## Tecnologías
Excel · VBA · AutoCAD ActiveX

## Aviso
Es un trabajo académico. Los resultados deben ser verificados por un profesional antes de usarse en obra.
