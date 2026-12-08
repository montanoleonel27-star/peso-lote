# PesoLote

Herramienta de control de calidad para convertir pesajes de envases en un reporte Excel por producto, máquina y lote. Conserva el peso inicial y el peso de una nueva muestra tomada tras el ajuste, para que una corrección no oculte el desvío inicial.

## Probalo en un minuto

Abrí `ejemplos/Reporte_demo.xlsx` en Excel. El lote ficticio tiene seis unidades iniciales y tres fuera del rango ilustrativo de 24 a 26 g (50 %). De los tres casos, uno quedó pendiente, uno volvió al rango y uno siguió fuera. Los límites son inclusivos. Los datos y límites son ficticios.

## Generar un reporte en Windows

1. Extraé el ZIP completo. Instalá Python 3.9 o superior con el lanzador de Windows (py).
2. Abrí `Abrir_en_Windows.bat`. La primera vez usa internet para instalar openpyxl en una carpeta local.
3. Elegí `ejemplos/Pesajes_demo.xlsx` y luego un nombre para el reporte.
4. Para usar tus datos, guardá una copia de `Plantilla.xlsx`. En la hoja Pesajes completá una fila por unidad y repetí el procedimiento. Cerrá el archivo de salida en Excel antes de regenerarlo.

Ingresá producto, máquina, lote, ronda y unidad como valores fijos. Escribí mínimo, máximo y pesos en gramos como números de Excel. La combinación de los cinco identificadores debe ser única. Para lotes con ceros iniciales, usá formato de texto. Dejá la verificación vacía hasta tener la medición posterior al ajuste. Esta versión admite una verificación por registro.

## Interpretación

Detalle conserva todos los registros. Fuera al inicio reúne los casos que requieren seguimiento, incluidos los ya corregidos. Resumen calcula el porcentaje de unidades inicialmente fuera del rango sobre todas las unidades del grupo. Las verificaciones no aumentan el denominador.

| Estado | Lectura |
| --- | --- |
| Conforme | Peso inicial dentro del rango |
| Pendiente | Peso inicial fuera, sin verificación registrada |
| Corregido | La muestra posterior al ajuste entró en el rango |
| Sigue fuera | La verificación también quedó fuera |

## Línea de comandos

Con Python 3.9 o superior, desde la carpeta del proyecto:

```sh
python -m pip install -r requirements.txt
python pesolote.py ejemplos/Pesajes_demo.xlsx Mi_reporte.xlsx
```

Si ya existe la ruta de salida, el programa reemplaza ese reporte. El procesamiento de los libros se realiza localmente.

## Licencia y colaboración

Licencia Apache 2.0, incluida en LICENSE. Para informar un problema, indicá la versión de Python, el mensaje de error y un ejemplo con datos ficticios.
