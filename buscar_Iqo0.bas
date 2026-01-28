Attribute VB_Name = "Módulo10"
Sub C_BuscarVIQ09()
    Dim hojaBase As Worksheet
    Dim hojaIq09 As Worksheet
    Dim ultimaFilaRangoBase As Long
    Dim ultimaFilaIQ09 As Long
    Dim rangoSerialesBase As Range
    Dim rangoSerialesIQ09 As Range
    Dim celda As Range
    Dim resultadoG As Variant
    Dim resultadoH As Variant
    Dim resultadoB As Variant
    Dim total As Variant
    Dim IdBodega  As String
    Dim filasBodegaIncorrecta As New Collection
    Dim i As Long
    
    ' Asignar las hojas
    Set hojaBase = Sheets("Base")
    Set hojaIq09 = Sheets("IQ09")
    
    FormNumeroBodega.Show

    ' Buscar la última fila con datos en cada hoja
    ultimaFilaRangoBase = hojaBase.Cells(hojaBase.Rows.Count, "E").End(xlUp).Row
    ultimaFilaIQ09 = hojaIq09.Cells(hojaIq09.Rows.Count, "A").End(xlUp).Row

    ' Validar que haya datos en la hoja Base
    If ultimaFilaRangoBase <= 1 Then
        MsgBox "No hay registros en la hoja Base"
        Exit Sub
    End If

    ' Definir los rangos
    Set rangoSerialesBase = hojaBase.Range("E2:E" & ultimaFilaRangoBase)
    Set rangoSerialesIQ09 = hojaIq09.Range("A2:F" & ultimaFilaIQ09)
    
      'Solicitando idBodega para filtrar registros
     'IdBodega = UCase(Trim(InputBox("Ingresa el numero de bodega:", "Filtro por IdBodega")))
      IdBodega = UCase(FormNumeroBodega.BodegaSeleccionada)
       ' validar si se escribio algo en el input
     If IdBodega = "" Then
     MsgBox ("Campo IdBodega no puede estar vacio")
      Exit Sub
     End If

    ' Recorremos cada serial de la hoja Base
    For Each celda In rangoSerialesBase
        If Not IsEmpty(celda.Value) Then
            
            On Error Resume Next
            ' Traer columna E (5ª del rango A:F) va en la columna G de Base
            resultadoG = Application.VLookup(celda.Value, rangoSerialesIQ09, 5, False)
            
            ' Traer columna F (6ª del rango A:F) va en la columna H de Base
            resultadoH = Application.VLookup(celda.Value, rangoSerialesIQ09, 6, False)
            
            resultadoB = Application.VLookup(celda.Value, rangoSerialesIQ09, 4, False)
            
            If IsError(resultadoB) Then
              hojaBase.Cells(celda.Row, "B").Value = "#N/A"
            Else
              hojaBase.Cells(celda.Row, "B").Value = resultadoB
            End If
            
            
   
            If IsError(resultadoG) Then
              hojaBase.Cells(celda.Row, "G").Value = "#N/A"

            ElseIf resultadoG = "" Then
              hojaBase.Cells(celda.Row, "G").Value = "Consumo Sap"
            Else
              hojaBase.Cells(celda.Row, "G").Value = resultadoG

                'Validar si la bodega es diferente
                If resultadoG <> IdBodega Then
                    filasBodegaIncorrecta.Add celda.Row
                    'resultadoG.Interior.ColorIndex = 22
                    hojaBase.Cells(celda.Row, "G").Interior.ColorIndex = 22
                End If
            
            End If

            
            If IsError(resultadoH) Then
                hojaBase.Cells(celda.Row, "H").Value = "#N/A"
            ElseIf resultadoH = "" Then
                hojaBase.Cells(celda.Row, "H").Value = "Consumo Sap"
            Else
                hojaBase.Cells(celda.Row, "H").Value = resultadoH
            End If

            On Error GoTo 0
        End If
    Next celda

    '=================================================================
    'Bloque de codigo que se activa si hay seriales en otra bodega diferente a la ingresada en IdBodega
    Dim lista As String
    lista = ""
    
    ' Recorrer la colección y concatenar los números de fila
    For i = 1 To filasBodegaIncorrecta.Count
        lista = lista & filasBodegaIncorrecta(i) & ", "
        
    Next i
    
    ' Quitar la última coma y espacio
    If Len(lista) > 0 Then lista = Left(lista, Len(lista) - 2)
    
    'Mostrar mensaje si es mayor a 0 la cantidad de filasBodegaInconrrecta
    If filasBodegaIncorrecta.Count > 0 Then
     ' Mostrar el MsgBox con la cantidad y la lista de filas
     MsgBox "Ojo  Validar Series No Coinciden con Almacen Ingresado Ver Fila: " & lista, vbExclamation, "Advertencia"
    End If
     '=================================================================
   
    'Primer filtro: Filtrar por el valor de IdBodega en la columna 7
    hojaBase.Range("A1:T1").AutoFilter Field:=7, Criteria1:=IdBodega
    
    'Segundo filtro: Filtrar para mostrar solo filas con "Validacion click" o "ConsumoH" en la columna 6
    hojaBase.Range("A1:T1").AutoFilter Field:=6, Criteria1:=Array("Validacion click", "ConsumoH"), Operator:=xlFilterValues
    
    'Tercer filtro: Filtrar para mostrar todas las filas que no tengan el valor "DESMONTES" en la columna 8
    hojaBase.Range("A1:T1").AutoFilter Field:=8, Criteria1:="<>DESMONTES"
    
  MsgBox "Proceso Terminado", vbInformation, "Sistema"

   
End Sub

