Attribute VB_Name = "Módulo11"
Sub D_LimpiarRegistros()
Attribute D_LimpiarRegistros.VB_ProcData.VB_Invoke_Func = " \n14"
Dim hojaBase As Worksheet
Dim hojaHistorico As Worksheet
Dim hojaTemporal As Worksheet
Dim hojaStock As Worksheet
Dim hojaIq09 As Worksheet
Dim ultimaFilaRangoBase As Long
Dim ultimaFilaRangoHistorico As Long
Dim ultimaFilaRangoTemporal As Long
Dim ultimaFilaRangoStock As Long
Dim ultimaFilaRangoIq09 As Long
Dim respuesta As Integer

'Asignando la respectiva hoja a cada variable
Set hojaBase = Sheets("BASE")
Set hojaHistorico = Sheets("HISTORICO")
Set hojaTemporal = Sheets("TEMPORAL")
Set hojaStock = Sheets("STOCK")
Set hojaIq09 = Sheets("IQ09")

hojaBase.AutoFilterMode = False
hojaHistorico.AutoFilterMode = False
hojaTemporal.AutoFilterMode = False
hojaStock.AutoFilterMode = False
hojaIq09.AutoFilterMode = False

'se valida la accion antes de eliminar los registros
respuesta = MsgBox("¿Estas seguro de limpiar los Registros?", vbYesNo)

'si la respuesta es no, termina la ejecucion del codigo
If respuesta = vbNo Then
    Exit Sub
Else
'se eliminan los registros
ultimaFilaRangoBase = hojaBase.Cells(hojaBase.Rows.Count, "E").End(xlUp).Row
ultimaFilaRangoHistorico = hojaHistorico.Cells(hojaHistorico.Rows.Count, "E").End(xlUp).Row
ultimaFilaRangoTemporal = hojaTemporal.Cells(hojaTemporal.Rows.Count, "E").End(xlUp).Row
ultimaFilaRangoStock = hojaStock.Cells(hojaStock.Rows.Count, "E").End(xlUp).Row
ultimaFilaRangoIq09 = hojaIq09.Cells(hojaIq09.Rows.Count, "E").End(xlUp).Row

    If ultimaFilaRangoBase > 1 And _
       ultimaFilaRangoHistorico > 1 And _
       ultimaFilaRangoTemporal > 1 And _
       ultimaFilaRangoStock > 1 And _
       ultimaFilaRangoIq09 > 1 Then
     hojaBase.Range("A2:A" & ultimaFilaRangoBase).EntireRow.Delete
     hojaHistorico.Range("A2:A" & ultimaFilaRangoHistorico).EntireRow.Delete
     hojaTemporal.Range("A2:A" & ultimaFilaRangoTemporal).EntireRow.Delete
     hojaStock.Range("A2:A" & ultimaFilaRangoStock).EntireRow.Delete
     hojaIq09.Range("A2:A" & ultimaFilaRangoIq09).EntireRow.Delete
     
     MsgBox "Limpieza Exitosa", vbInformation
     
    Else
        MsgBox "Alguna de las hojas no tiene datos suficientes para borrar.", vbExclamation
    End If
End If

End Sub
