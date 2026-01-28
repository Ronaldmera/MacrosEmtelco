Attribute VB_Name = "Módulo9"
Sub A_CopiarRegistros()
    Dim hojaHistorico As Worksheet
    Dim hojaTemporal As Worksheet
    Dim hojaStock As Worksheet
    Dim hojaBase As Worksheet
    Dim celdaInicial As Range
    Dim celdaFinal As Range
    Dim rango As Range
    Dim celdaDebajo As Range
    Dim ciudad As String
    Dim rangoFiltrado As Range
    Dim fInicialTemp As Long
    Dim fFinalTemp As Long
    Dim fInicialHist As Long
    Dim fFinalHist As Long

    Set hojaHistorico = Sheets("HISTORICO")
    Set hojaBase = Sheets("BASE")
    
    ciudad = UCase(Trim(InputBox("Ingresa el nombre de la ciudad a filtrar:", "Filtro por ciudad")))
    
    ' validar si se escribio algo en el input
    If ciudad = "" Then
    MsgBox ("Campo ciudad no puede estar vacio")
     Exit Sub
    End If
    
    ' validar si la ciudad ingresada existe en tu lista de ciudades
    If Application.CountIf(Sheets("HISTORICO").Range("P:P"), ciudad) = 0 Then
    MsgBox "La ciudad ingresada no existe en los datos"
    Exit Sub
    End If
    
    hojaHistorico.Range("A1:R1").AutoFilter Field:=16, Criteria1:=ciudad
     
    fFinalHist = hojaHistorico.Range("A1").End(xlDown).Row
    fInicialHist = hojaHistorico.Range("A2:A" & fFinalHist).SpecialCells(xlCellTypeVisible).Cells(1).Row

    Set rangoFiltrado = hojaHistorico.Range("A" & fInicialHist & ":R" & fFinalHist).SpecialCells(xlCellTypeVisible)
     
     ' Copiar columnas de hoja historico a hoja BASE
    Intersect(rangoFiltrado, hojaHistorico.Columns(1)).Copy Destination:=hojaBase.Range("A2")
    Intersect(rangoFiltrado, hojaHistorico.Columns(7)).Copy Destination:=hojaBase.Range("C2")
    Intersect(rangoFiltrado, hojaHistorico.Columns(8)).Copy Destination:=hojaBase.Range("D2")
    Intersect(rangoFiltrado, hojaHistorico.Columns(9)).Copy Destination:=hojaBase.Range("E2")
    Intersect(rangoFiltrado, hojaHistorico.Columns(10)).Copy Destination:=hojaBase.Range("I2")
    Intersect(rangoFiltrado, hojaHistorico.Columns(13)).Copy Destination:=hojaBase.Range("J2")
    Intersect(rangoFiltrado, hojaHistorico.Columns(14)).Copy Destination:=hojaBase.Range("K2")
    Intersect(rangoFiltrado, hojaHistorico.Columns(15)).Copy Destination:=hojaBase.Range("L2")
    Intersect(rangoFiltrado, hojaHistorico.Columns(17)).Copy Destination:=hojaBase.Range("M2")
    Intersect(rangoFiltrado, hojaHistorico.Columns(18)).Copy Destination:=hojaBase.Range("N2")
    

    ' Contar cuántas filas se copiaron (desde A2 hacia abajo)
    Dim ultimaFilaHistorico As Long
    ultimaFilaHistorico = hojaBase.Cells(hojaBase.Rows.Count, "A").End(xlUp).Row
    
    ' Llenar la columna F (desde F2 hasta F(ultima fila)) con "Historico"
    hojaBase.Range("F2:F" & ultimaFilaHistorico).Value = "ConsumoH"
    
    ' Quitar el filtro
    hojaHistorico.AutoFilterMode = False
    
     hojaBase.Activate
    Set celdaInicial = hojaBase.Range("A2")
    Set celdaFinal = celdaInicial.End(xlDown)
  
    Set rango = hojaBase.Range(celdaInicial, celdaFinal)
    Set celdaDebajo = celdaFinal.Offset(1, 0)
    celdaDebajo.Select
    ' filtro de registros por ciudad en hoja TEMPORAL
    Set hojaTemporal = Sheets("TEMPORAL")
    hojaTemporal.Range("A1:R1").AutoFilter Field:=16, Criteria1:=ciudad
    Set rangoFiltrado = Nothing
     
    fFinalTemp = hojaTemporal.Range("A1").End(xlDown).Row
     
    fInicialTemp = hojaTemporal.Range("A2:A" & fFinalTemp).SpecialCells(xlCellTypeVisible).Cells(1).Row
     
    Set rangoFiltrado = hojaTemporal.Range("A" & fInicialTemp & ":R" & fFinalTemp).SpecialCells(xlCellTypeVisible)
  
       ' Copiar columnas específicas de TEMPORAL a BASE empezando en celdaDebajo
    Intersect(rangoFiltrado, hojaTemporal.Columns(1)).Copy Destination:=celdaDebajo
    Intersect(rangoFiltrado, hojaTemporal.Columns(7)).Copy Destination:=celdaDebajo.Offset(0, 2)
    Intersect(rangoFiltrado, hojaTemporal.Columns(8)).Copy Destination:=celdaDebajo.Offset(0, 3)
    Intersect(rangoFiltrado, hojaTemporal.Columns(9)).Copy Destination:=celdaDebajo.Offset(0, 4)
    Intersect(rangoFiltrado, hojaTemporal.Columns(10)).Copy Destination:=celdaDebajo.Offset(0, 8)
    Intersect(rangoFiltrado, hojaTemporal.Columns(13)).Copy Destination:=celdaDebajo.Offset(0, 9)
    Intersect(rangoFiltrado, hojaTemporal.Columns(14)).Copy Destination:=celdaDebajo.Offset(0, 10)
    Intersect(rangoFiltrado, hojaTemporal.Columns(15)).Copy Destination:=celdaDebajo.Offset(0, 11)
    Intersect(rangoFiltrado, hojaTemporal.Columns(17)).Copy Destination:=celdaDebajo.Offset(0, 12)
    Intersect(rangoFiltrado, hojaTemporal.Columns(18)).Copy Destination:=celdaDebajo.Offset(0, 13)
    
    
        ' Determinar la fila de inicio (ya está en celdaDebajo)
    Dim filaInicioTemporal As Long
    filaInicioTemporal = celdaDebajo.Row
    
    ' Determinar la última fila después de pegar TEMPORAL
    Dim ultimaFilaTemporal As Long
    ultimaFilaTemporal = hojaBase.Cells(hojaBase.Rows.Count, "A").End(xlUp).Row
    
    ' Rellenar columna F desde fila de inicio hasta la última fila
    hojaBase.Range("F" & filaInicioTemporal & ":F" & ultimaFilaTemporal).Value = "ConsumoT"
    
    celdaDebajo.Interior.ColorIndex = 8
    hojaTemporal.AutoFilterMode = False
    
    'Encontrar ultima celda temporal
    'Debug.Print ultimaFilaTemporal
    
    Dim celdaDebajo2 As Range
    Set celdaDebajo2 = hojaBase.Range("A" & ultimaFilaTemporal).Offset(1, 0)
    'Debug.Print "celdaDebajo2"; celdaDebajo2.Address
    celdaDebajo2.Select
  
    'COPIANDO REGISTROS DE LA HOJA STOCK A BASE
    
    Set hojaStock = Sheets("STOCK")
    Dim fFinalStock As Long
    Dim fInicialStock As Long
    
    fFinalStock = hojaStock.Range("A1").End(xlDown).Row
    fInicialStock = hojaStock.Range("A2:A" & fFinalStock).SpecialCells(xlCellTypeVisible).Cells(1).Row
     
    Set rangoFiltrado = hojaStock.Range("A" & fInicialStock & ":R" & fFinalStock).SpecialCells(xlCellTypeVisible)
    
       ' Copiar columnas específicas de STOCK a BASE empezando en celdaDebajo2
    Intersect(rangoFiltrado, hojaStock.Columns(12)).Copy Destination:=celdaDebajo2
    Intersect(rangoFiltrado, hojaStock.Columns(5)).Copy Destination:=celdaDebajo2.Offset(0, 2)
    Intersect(rangoFiltrado, hojaStock.Columns(6)).Copy Destination:=celdaDebajo2.Offset(0, 3)
    Intersect(rangoFiltrado, hojaStock.Columns(9)).Copy Destination:=celdaDebajo2.Offset(0, 4)
    Intersect(rangoFiltrado, hojaStock.Columns(10)).Copy Destination:=celdaDebajo2.Offset(0, 8)
    Intersect(rangoFiltrado, hojaStock.Columns(13)).Copy Destination:=celdaDebajo2.Offset(0, 12)
    Intersect(rangoFiltrado, hojaStock.Columns(14)).Copy Destination:=celdaDebajo2.Offset(0, 13)
    Intersect(rangoFiltrado, hojaStock.Columns(15)).Copy Destination:=celdaDebajo2.Offset(0, 14)
    
    'Agregando color verde a celdaDebajo2
    celdaDebajo2.Interior.ColorIndex = 4
    Dim filaInicioStock As Long
    Dim filaFinStock As Long
    
    filaInicioStock = celdaDebajo2.Row
    filaFinStock = hojaBase.Range("A" & filaInicioStock).End(xlDown).Row
    
    'Debug.Print filaInicioStock
    'Debug.Print filaFinStock
    
    ' Rellenar columna F desde el inicio de registros traidos stock  hasta la última fila de stock
    hojaBase.Range("F" & filaInicioStock & ":F" & filaFinStock).Value = "Stock"
    
    '=============================EXTRAER 10 CARACTERES EN LAS FECHAS===============================
    Dim totalRegistrosFecha As Long
    Dim rangoFechas As Range
    Dim celda As Range
    
    ' Última fila en la columna A
    totalRegistrosFecha = hojaBase.Range("A2").End(xlDown).Row
    
    
    ' Definir rango desde A2 hasta la última fila
    Set rangoFechas = hojaBase.Range("A2:A" & totalRegistrosFecha)
    
    ' Recorrer celdas y cortar a 10 caracteres
    For Each celda In rangoFechas
        If Len(celda.Value) > 10 Then
            celda.Value = Left(celda.Value, 10)
        End If
    Next celda
    
    '===============================================================================================
  MsgBox "Copiado Exitoso", vbInformation
    
End Sub
