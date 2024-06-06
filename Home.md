Welcome to the eliminarCeldasVaciasExcel wiki!
en Excel VBA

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

