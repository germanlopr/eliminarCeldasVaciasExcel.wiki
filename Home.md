Welcome to the eliminarCeldasVaciasExcel wiki!
en Excel VBA


Método 2: Macro VBA
Si necesitas eliminar celdas vacías verticalmente con frecuencia, puedes crear una macro VBA. Esto automatiza el proceso y lo hace más eficiente.

Pasos para crear una macro:

Abre el Editor de Visual Basic: Presiona Alt + F11 para abrir el Editor de Visual Basic.
Inserta un nuevo módulo: Haz clic derecho en el proyecto en el panel izquierdo y selecciona Insertar > Módulo.
Pega el código VBA: En el módulo en blanco, pega el siguiente código:
Fragmento de código:

Método 1: Filtro y eliminación
Selecciona la columna: Haz clic en el encabezado de la columna que contiene las celdas vacías que deseas eliminar.
Aplica un filtro: Ve a la pestaña Datos y haz clic en el botón Filtrar.
Filtra por celdas vacías: En la pestaña Datos, haz clic en Lista desplegable en la columna seleccionada y elige Vacío.
Elimina las celdas filtradas: Selecciona las celdas filtradas (vacías). Ve a la pestaña Inicio y haz clic en Eliminar. Elige la opción Eliminar filas de hoja de cálculo.
Quita el filtro: Haz clic en el botón Filtrar en la pestaña Datos para desactivarlo.

Sub EliminarCeldasVaciasVerticales()

    ' Declarar variables
    Dim ultimaFila Como Long
    Dim celdaActual Como Range

    ' Obtener la última fila con datos
    ultimaFila = Range("A" & Rows.Count).End(xlUp).Row

    ' Recorrer las celdas de la columna seleccionada
    For Each celdaActual In Range("A1:A" & ultimaFila)
        If IsEmpty(celdaActual) Then
            celdaActual.EntireRow.Delete
        End If
    Next celdaActual

End Sub

