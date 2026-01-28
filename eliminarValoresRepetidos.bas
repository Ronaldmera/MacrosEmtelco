Attribute VB_Name = "Módulo9"
Sub B_EliminarValoresRepetidos()
    Dim ws As Worksheet
    Dim ultimaFila As Long
    Dim celda As Range
    Dim rango As Range
    Dim conteo As Object
    Dim valor As Variant
    Dim celdaComparar As Range
    Dim textoComparar As String
    Dim filasAEliminar As Collection
    Dim fila As Variant
    Dim hayDuplicados As Boolean

    Set ws = Worksheets("BASE")
    Set conteo = CreateObject("Scripting.Dictionary")
    Set filasAEliminar = New Collection
    hayDuplicados = False

    ' Determinar el rango a analizar (columna E)
    ultimaFila = ws.Cells(ws.Rows.Count, "E").End(xlUp).Row
    Set rango = ws.Range("E2:E" & ultimaFila)

    ' Contar ocurrencias de cada valor
    For Each celda In rango
        valor = Trim(celda.Value)
        If Len(valor) > 0 Then
            If conteo.exists(valor) Then
                conteo(valor) = conteo(valor) + 1
                hayDuplicados = True
            Else
                conteo.Add valor, 1
            End If
        End If
    Next celda

    ' Si no hay duplicados, salir
    If (hayDuplicados = False) Then
        MsgBox "No se encontraron valores duplicados. No se realizó ninguna acción.", vbInformation
        Exit Sub
    End If

    ' Procesar duplicados
    For Each celda In rango
    valor = Trim(celda.Value)

    If conteo.exists(valor) And conteo(valor) > 1 Then

        Set celdaComparar = celda.Offset(0, 10)
        textoComparar = LCase(Trim(celdaComparar.Value))
        
        Dim verificarStock As String
        verificarStock = Trim(celda.Offset(0, 1).Value)
  
        ' Si verificarStock = "Stock" y textoComparar está vacío se agregan a filasAEliminar

        If (verificarStock = "Stock" And textoComparar = "") Then
            filasAEliminar.Add celda.Row
        
        ElseIf textoComparar = "validacion click" Then
            filasAEliminar.Add celda.Row
        
        Else
            celda.Interior.ColorIndex = 20
            celda.Offset(0, 1).Value = "Validacion click "
        End If

    Else
        celda.Interior.ColorIndex = xlNone ' Limpiar color si no es duplicado
    End If

Next celda


    'Eliminar filas (de abajo hacia arriba)
    For i = filasAEliminar.Count To 1 Step -1
        fila = filasAEliminar(i)
        ws.Rows(fila).Delete
    Next i

    MsgBox "Se encontraron y procesaron valores duplicados.", vbInformation
End Sub
