Attribute VB_Name = "modReporteGG_Main"
Option Explicit

Private Const GENERAR_ARCHIVO_CONTROL_REPORTE As Boolean = True

Public Sub Generar_Reporte_GG_Desde_Panel()
    On Error GoTo EH

    Dim procedimiento As String
    Dim etapaActual As String
    Dim wsPanel As Worksheet
    Dim anio As Long
    Dim mesTxt As String
    Dim mesCierre As Long
    Dim archivoEjec As String
    Dim archivoCod As String
    Dim archivoAsignados As String
    Dim anioComparativo As Long
    Dim archivoEjecComparativo As String
    Dim archivoAsignadosComparativo As String
    Dim carpetaEjecActual As String
    Dim carpetaAsignadosActual As String
    Dim carpetaEjecComparativo As String
    Dim carpetaAsignadosComparativo As String
    Dim wbE As Workbook
    Dim wbC As Workbook
    Dim wbOut As Workbook
    Dim wbA As Workbook
    Dim wbEComp As Workbook
    Dim wbAComp As Workbook
    Dim wsE As Worksheet
    Dim wsC As Worksheet
    Dim wsBase As Worksheet
    Dim wsA As Worksheet
    Dim wsBasePorc As Worksheet
    Dim wsEComp As Worksheet
    Dim wsAComp As Worksheet
    Dim wsBaseComp As Worksheet
    Dim dictCod As Object
    Dim dictAgg As Object
    Dim dictLlavesCodiguera As Object
    Dim diag As Object
    Dim dictAsignado As Object
    Dim dictPorcEjec As Object
    Dim dictIndicePorClave As Object
    Dim dictCompActual As Object
    Dim dictCompAnteriorActualizado As Object
    Dim dictControlEjecMensual As Object
    Dim dictControlEjecPorClave As Object
    Dim dictControlAsignadoPorClave As Object
    Dim dictControlCompActualPorClave As Object
    Dim dictControlCompAnteriorPorClave As Object
    Dim rutaFinal As String
    Dim rutaControlReporte As String
    Dim rutaControlReporteGenerado As String
    Dim etapaVisual As String
    Dim hojaReporteActual As String

    Dim errNum As Long
    Dim errDesc As String
    Dim errSource As String
    Dim errLine As Long
    Dim msg As String
    Dim etapaVisualMsg As String
    Dim wbOutMsg As String
    Dim existeBase As String
    Dim ultimaFilaBase As String
    Dim ultimaColBase As String
    Dim archivoEjecMsg As String
    Dim archivoCodMsg As String
    Dim archivoAsignadosMsg As String
    Dim salidaMsg As String
    Dim archivoEjecComparativoMsg As String
    Dim archivoAsignadosComparativoMsg As String
    Dim carpetaEjecActualMsg As String
    Dim carpetaAsignadosActualMsg As String
    Dim carpetaEjecComparativoMsg As String
    Dim carpetaAsignadosComparativoMsg As String
    Dim carpetaIndicesMsg As String
    Dim diagArchivosEjecActual As String
    Dim diagArchivosAsignadosActual As String
    Dim diagArchivosEjecComparativo As String
    Dim diagArchivosAsignadosComparativo As String
    Dim ultimaFilaEjecComparativoMsg As String
    Dim ultimaColEjecComparativoMsg As String

    procedimiento = "Generar_Reporte_GG_Desde_Panel"
    Debug.Print "Inicio Generar_Reporte_GG_Desde_Panel: " & Now

    On Error Resume Next
    If Len(ThisWorkbook.path) > 0 Then ChDir ThisWorkbook.path
    On Error GoTo EH

    etapaActual = "leyendo par" & ChrW(225) & "metros del panel"
    Set wsPanel = ObtenerHojaPanelReportes()

    etapaActual = "validando a" & ChrW(241) & "o"
    If Not IsNumeric(wsPanel.Range("B3").value) Then
        Err.Raise vbObjectError + 100, procedimiento, _
                  "A" & ChrW(241) & "o inv" & ChrW(225) & "lido en Panel Reportes!B3. Valor: '" & CStr(wsPanel.Range("B3").value) & "'."
    End If

    anio = CLng(wsPanel.Range("B3").value)

    If anio < 2000 Or anio > 2100 Then
        Err.Raise vbObjectError + 104, procedimiento, _
                  "A" & ChrW(241) & "o fuera de rango esperado en B3: " & anio
    End If

    etapaActual = "validando mes"
    mesTxt = CStr(wsPanel.Range("B4").value)
    mesCierre = MesTextoANumero(mesTxt)

    If mesCierre < 1 Or mesCierre > 12 Then
        Err.Raise vbObjectError + 101, procedimiento, _
                  "Mes inv" & ChrW(225) & "lido en Panel Reportes!B4. Use: Enero..Diciembre (Setiembre). Valor: '" & mesTxt & "'."
    End If

    Set dictCod = CreateObject("Scripting.Dictionary")
    Set dictAgg = CreateObject("Scripting.Dictionary")
    Set dictLlavesCodiguera = CreateObject("Scripting.Dictionary")
    Set diag = CreateObject("Scripting.Dictionary")
    Set dictAsignado = CreateObject("Scripting.Dictionary")
    Set dictPorcEjec = CreateObject("Scripting.Dictionary")
    Set dictIndicePorClave = CreateObject("Scripting.Dictionary")
    Set dictCompActual = CreateObject("Scripting.Dictionary")
    Set dictCompAnteriorActualizado = CreateObject("Scripting.Dictionary")
    Set dictControlEjecMensual = CreateObject("Scripting.Dictionary")
    Set dictControlEjecPorClave = CreateObject("Scripting.Dictionary")
    Set dictControlAsignadoPorClave = CreateObject("Scripting.Dictionary")
    Set dictControlCompActualPorClave = CreateObject("Scripting.Dictionary")
    Set dictControlCompAnteriorPorClave = CreateObject("Scripting.Dictionary")
    anioComparativo = anio - 1

    ResetSourceCache
    etapaActual = "resolviendo carpeta de ejecuciones actual"
    carpetaEjecActual = RutaCarpetaEjecucionesAnioActiva(anio)
    carpetaEjecActualMsg = carpetaEjecActual
    diagArchivosEjecActual = DiagnosticoArchivosExcelCarpeta(carpetaEjecActual)
    If Len(Dir(carpetaEjecActual, vbDirectory)) = 0 Then
        Err.Raise vbObjectError + 102, procedimiento, "No existe la carpeta de ejecuciones del año " & anio & ": " & carpetaEjecActual
    End If

    etapaActual = "buscando archivo de ejecuciones actual"
    archivoEjec = LatestExcelByCreation(carpetaEjecActual)
    If Len(archivoEjec) = 0 Then
        Err.Raise vbObjectError + 103, procedimiento, "No se encontró archivo de ejecuciones del año " & anio & " en: " & carpetaEjecActual
    End If

    etapaActual = "buscando codiguera"
    archivoCod = ResolverArchivoCodiguera(RutaCodigueraActiva())
    If Len(archivoCod) = 0 Then
        Err.Raise vbObjectError + 103, procedimiento, "No se encontró archivo de codiguera en: " & RutaCodigueraActiva()
    End If

    etapaActual = "resolviendo carpeta de asignados actual"
    carpetaAsignadosActual = RutaCarpetaAsignadosGastosAnioActiva(anio)
    carpetaAsignadosActualMsg = carpetaAsignadosActual
    diagArchivosAsignadosActual = DiagnosticoArchivosExcelCarpeta(carpetaAsignadosActual)
    If Len(Dir(carpetaAsignadosActual, vbDirectory)) = 0 Then
        Err.Raise vbObjectError + 117, procedimiento, "No existe la carpeta de asignados del año " & anio & ": " & carpetaAsignadosActual
    End If

    etapaActual = "buscando asignados actuales por fecha de creación"
    archivoAsignados = LatestExcelByCreation(carpetaAsignadosActual)

    If Len(archivoAsignados) = 0 Then
        Err.Raise vbObjectError + 118, procedimiento, "No se encontró archivo de asignados del año " & anio & " en: " & carpetaAsignadosActual
    End If

    archivoAsignadosMsg = archivoAsignados

    etapaActual = "abriendo archivo de ejecuciones"
    Set wbE = Workbooks.Open(archivoEjec, readOnly:=True)

    etapaActual = "abriendo codiguera"
    Set wbC = Workbooks.Open(archivoCod, readOnly:=False)
    If wbC.readOnly Then
        Err.Raise vbObjectError + 116, procedimiento, "No se pudo actualizar la codiguera porque está abierta en solo lectura o bloqueada por otro usuario."
    End If

    etapaActual = "abriendo asignados"
    Set wbA = Workbooks.Open(archivoAsignados, readOnly:=True)

    etapaActual = "leyendo hojas de origen"
    Set wsE = ObtenerHojaEjecuciones(wbE)
    Set wsC = ObtenerHojaCodiguera(wbC)
    Set wsA = ObtenerHojaAsignados(wbA)

    etapaActual = "leyendo codiguera"
    LeerCodiguera wsC, dictCod, dictLlavesCodiguera, diag
    LeerCodigueraIndices wsC, dictIndicePorClave

    etapaActual = "leyendo ejecuciones y acumulando"
    LeerEjecucionesYAcumular wsE, anio, mesCierre, dictCod, dictAgg, diag, dictControlEjecMensual, dictControlEjecPorClave, dictControlCompActualPorClave

    If dictAgg.count = 0 Then
        etapaActual = "validando ejecuciones acumuladas"
        EscribirDiagnostico ThisWorkbook, diag, archivoEjec, archivoCod, anio, mesCierre

        Dim detalleEjecVacias As String
        detalleEjecVacias = "No se acumuló ninguna ejecución para el año " & anio & " hasta el mes " & mesCierre & "." & vbCrLf
        detalleEjecVacias = detalleEjecVacias & "Archivo ejecuciones: " & archivoEjec & vbCrLf
        detalleEjecVacias = detalleEjecVacias & "Revise Diagnostico_Llaves, sección Resumen ejecuciones." & vbCrLf

        Err.Raise vbObjectError + 1260, procedimiento, detalleEjecVacias
    End If

    etapaActual = "leyendo asignados y acumulando"
    LeerAsignadosYAcumular wsA, dictCod, dictLlavesCodiguera, dictAsignado, diag, wbC, anio, archivoAsignados, dictControlAsignadoPorClave

    If diag.Exists("asignados_faltantes") Then
        etapaActual = "guardando codiguera por nuevas llaves de asignados actuales"
        wbC.Save
        EscribirDiagnostico ThisWorkbook, diag, archivoEjec, archivoCod, anio, mesCierre

        CerrarWorkbookSeguro wbE, False, True
        CerrarWorkbookSeguro wbA, False, True
        CerrarWorkbookSeguro wbC, True, True

        MsgBox "Se agregaron nuevas llaves presupuestales del archivo de asignados actual a la codiguera. Debe clasificarlas, marcar Incluir_en_Informe cuando corresponda y volver a generar el reporte.", vbExclamation
        Exit Sub
    End If

    If dictAsignado.count = 0 Then
        EscribirDiagnostico ThisWorkbook, diag, archivoEjec, archivoCod, anio, mesCierre
        Dim detalleAsignadosVacios As String
        detalleAsignadosVacios = "No se acumuló ningún asignado. Se escribió Diagnostico_Llaves con el resumen de asignados. Revise archivo de asignados, año, claves presupuestales e Incluir_en_Informe. Archivo: " & archivoAsignados & vbCrLf
        detalleAsignadosVacios = detalleAsignadosVacios & ResumenAsignadosParaError(diag)
        Err.Raise vbObjectError + 1250, procedimiento, detalleAsignadosVacios
    End If

    If SumaValoresDiccionario(dictAsignado) = 0 Then
        EscribirDiagnostico ThisWorkbook, diag, archivoEjec, archivoCod, anio, mesCierre
        Dim detalleAsignadosCero As String
        detalleAsignadosCero = "El total asignado acumulado es cero. Se escribió Diagnostico_Llaves con el resumen de asignados. Revise archivo de asignados, año, claves presupuestales e Incluir_en_Informe. Archivo: " & archivoAsignados & vbCrLf
        detalleAsignadosCero = detalleAsignadosCero & ResumenAsignadosParaError(diag)
        Err.Raise vbObjectError + 1251, procedimiento, detalleAsignadosCero
    End If

    etapaActual = "cerrando archivos actuales antes de abrir comparativo"
    CerrarWorkbookSeguro wbE, False
    CerrarWorkbookSeguro wbA, False

    etapaActual = "resolviendo carpeta ejecuciones comparativo"
    carpetaEjecComparativo = RutaCarpetaEjecucionesAnioActiva(anioComparativo)
    carpetaEjecComparativoMsg = carpetaEjecComparativo
    diagArchivosEjecComparativo = DiagnosticoArchivosExcelCarpeta(carpetaEjecComparativo)
    If Len(Dir(carpetaEjecComparativo, vbDirectory)) = 0 Then
        Err.Raise vbObjectError + 1970, procedimiento, "No existe la carpeta de ejecuciones comparativo: " & carpetaEjecComparativo
    End If

    etapaActual = "buscando archivo ejecuciones comparativo"
    archivoEjecComparativo = LatestExcelByCreation(carpetaEjecComparativo)
    archivoEjecComparativoMsg = archivoEjecComparativo
    If Len(archivoEjecComparativo) = 0 Then
        Err.Raise vbObjectError + 1971, procedimiento, "No se encontró archivo de ejecuciones comparativo en: " & carpetaEjecComparativo
    End If
    diag("archivo_ejec_comparativo") = archivoEjecComparativo
    diag("anio_comparativo") = anioComparativo

    etapaActual = "resolviendo carpeta asignados comparativo"
    carpetaAsignadosComparativo = RutaCarpetaAsignadosGastosAnioActiva(anioComparativo)
    carpetaAsignadosComparativoMsg = carpetaAsignadosComparativo
    diagArchivosAsignadosComparativo = DiagnosticoArchivosExcelCarpeta(carpetaAsignadosComparativo)
    If Len(Dir(carpetaAsignadosComparativo, vbDirectory)) = 0 Then
        Err.Raise vbObjectError + 1972, procedimiento, "No existe la carpeta de asignados comparativo: " & carpetaAsignadosComparativo
    End If

    etapaActual = "buscando archivo asignados comparativo"
    archivoAsignadosComparativo = LatestExcelByCreation(carpetaAsignadosComparativo)
    archivoAsignadosComparativoMsg = archivoAsignadosComparativo
    If Len(archivoAsignadosComparativo) = 0 Then
        Err.Raise vbObjectError + 1973, procedimiento, "No se encontró archivo de asignados comparativo en: " & carpetaAsignadosComparativo
    End If
    diag("archivo_asignados_comparativo") = archivoAsignadosComparativo

    etapaActual = "leyendo ejecución comparativa año anterior"
    Set wbEComp = Workbooks.Open(archivoEjecComparativo, readOnly:=True)
    If wbEComp Is Nothing Then
        Err.Raise vbObjectError + 1974, procedimiento, "Workbooks.Open devolvió Nothing para archivo de ejecuciones comparativo: " & archivoEjecComparativo
    End If

    etapaActual = "abriendo archivo asignados comparativo"
    Set wbAComp = Workbooks.Open(archivoAsignadosComparativo, readOnly:=True)
    If wbAComp Is Nothing Then
        Err.Raise vbObjectError + 1975, procedimiento, "Workbooks.Open devolvió Nothing para archivo de asignados comparativo: " & archivoAsignadosComparativo
    End If

    etapaActual = "obteniendo hoja ejecuciones comparativo"
    Set wsEComp = ObtenerHojaEjecuciones(wbEComp)
    If wsEComp Is Nothing Then
        Err.Raise vbObjectError + 1976, procedimiento, "No se pudo obtener hoja de ejecuciones comparativo en: " & archivoEjecComparativo
    End If

    etapaActual = "obteniendo hoja asignados comparativo"
    Set wsAComp = ObtenerHojaAsignados(wbAComp)
    If wsAComp Is Nothing Then
        Err.Raise vbObjectError + 1977, procedimiento, "No se pudo obtener hoja de asignados comparativo en: " & archivoAsignadosComparativo
    End If

    etapaActual = "validando asignados comparativo"
    ValidarAsignadosComparativoContraCodiguera wsAComp, dictCod, dictLlavesCodiguera, dictIndicePorClave, diag, wbC, anioComparativo, archivoAsignadosComparativo
    If diag.Exists("comparativo_asignados_faltantes") Then
        etapaActual = "guardando codiguera"
        wbC.Save
        EscribirDiagnostico ThisWorkbook, diag, archivoEjec, archivoCod, anio, mesCierre
        CerrarWorkbookSeguro wbC, True, True
        CerrarWorkbookSeguro wbEComp, False, True
        CerrarWorkbookSeguro wbAComp, False, True
        MsgBox "Se agregaron nuevas llaves presupuestales del archivo de asignados comparativo a la codiguera. Debe clasificarlas, indicar Indice, marcar Incluir_en_Informe cuando corresponda y volver a generar el reporte.", vbExclamation
        Exit Sub
    End If

    etapaActual = "liberando asignados comparativo antes de aplicar índices"
    CerrarWorkbookSeguro wbAComp, False, True
    Set wsAComp = Nothing
    Set wbAComp = Nothing

    etapaActual = "liberando codiguera antes de aplicar índices"
    CerrarWorkbookSeguro wbC, False, True
    Set wsC = Nothing
    Set wbC = Nothing

    ConstruirDictComparativoActualDesdeDictAgg dictAgg, mesCierre, dictCompActual

    etapaActual = "leyendo índices IPC/IMSN"
    ValidarIndicesRequeridosComparativo dictCod, dictIndicePorClave, anioComparativo, anio, mesCierre

    etapaActual = "diagnosticando tamaño de ejecuciones comparativo"
    diag("ejec_comparativo_ultima_fila") = UltimaFilaConDatos(wsEComp)
    diag("ejec_comparativo_ultima_columna") = UltimaColConDatos(wsEComp)
    ultimaFilaEjecComparativoMsg = CStr(diag("ejec_comparativo_ultima_fila"))
    ultimaColEjecComparativoMsg = CStr(diag("ejec_comparativo_ultima_columna"))

    etapaActual = "leyendo ejecución comparativa año anterior"
    etapaActual = "aplicando actualización por índice"
    LeerEjecucionesComparativoYAcumular wsEComp, anioComparativo, anio, mesCierre, dictCod, dictIndicePorClave, dictCompAnteriorActualizado, diag, dictControlCompAnteriorPorClave

    etapaActual = "cerrando archivos auxiliares"
    CerrarWorkbookSeguro wbEComp, False
    CerrarWorkbookSeguro wbAComp, False

    etapaActual = "completando meses faltantes"
    CompletarMesesAnioEnDictAgg dictAgg

    etapaActual = "generando salida comparativo anual"

    etapaActual = "creando workbook de salida"
    Set wbOut = Workbooks.Add(xlWBATWorksheet)
    Set wsBase = wbOut.Worksheets(1)
    wsBase.name = "Base_Agregada"

    etapaActual = "construyendo base agregada"
    ConstruirBaseAgregadaReporte wsBase, dictAgg

    etapaActual = "creando reporte visual"
    hojaReporteActual = "Ejec. Mensual " & anio
    etapaActual = "creando hoja Ejec. Mensual"
    etapaVisual = "iniciando hoja Ejec. Mensual"
    CrearTablaDinamicaOSalidaAgrupada wbOut, wsBase, anio, mesCierre, etapaVisual
    Set wsBasePorc = wbOut.Worksheets.Add(After:=wbOut.Worksheets(wbOut.Worksheets.count))
    wsBasePorc.name = "Base_Porc_Ejec"
    ConstruirBasePorcEjec wsBasePorc, dictAgg, dictAsignado, mesCierre
    Set wsBaseComp = wbOut.Worksheets.Add(After:=wbOut.Worksheets(wbOut.Worksheets.count))
    wsBaseComp.name = "Ejec comparada datos"
    ConstruirBaseEjecComparada wsBaseComp, dictCompActual, dictCompAnteriorActualizado, anio, anioComparativo
    CrearHojaComparativoAnual wbOut, wsBaseComp, anio, anioComparativo, mesCierre, etapaVisual
    hojaReporteActual = "% ejecución " & anio
    etapaActual = "creando hoja % ejecución"
    etapaVisual = "iniciando hoja % ejecución"
    CrearHojaPorcEjecucion wbOut, wsBasePorc, anio, mesCierre, etapaVisual

    etapaActual = "ordenando hojas visuales"
    OrdenarHojasVisualesReporteGG wbOut, anio, anioComparativo

    wsBase.Visible = xlSheetVeryHidden
    wsBasePorc.Visible = xlSheetVeryHidden
    wsBaseComp.Visible = xlSheetVeryHidden

    etapaActual = "guardando reporte liviano"
    rutaFinal = GuardarReporteLiviano(wbOut, anio, mesCierre)
    If GENERAR_ARCHIVO_CONTROL_REPORTE Then
        On Error GoTo EH_CONTROL
        etapaActual = "generando archivo de control"
        rutaControlReporte = RutaArchivoControlReporte(anio, mesCierre)
        CrearArchivoControlReporteGG rutaControlReporte, anio, anioComparativo, mesCierre, dictControlEjecMensual, dictControlCompActualPorClave, dictControlCompAnteriorPorClave, dictControlAsignadoPorClave, dictControlEjecPorClave
        rutaControlReporteGenerado = rutaControlReporte
        On Error GoTo EH
    End If

    etapaActual = "escribiendo diagnóstico"
    EscribirDiagnostico ThisWorkbook, diag, archivoEjec, archivoCod, anio, mesCierre

    etapaActual = "cerrando archivos auxiliares"
    CerrarWorkbookSeguro wbOut, False, True
    CerrarWorkbookSeguro wbE, False, True
    CerrarWorkbookSeguro wbA, False, True
    CerrarWorkbookSeguro wbC, False, True
    CerrarWorkbookSeguro wbEComp, False, True
    CerrarWorkbookSeguro wbAComp, False, True

    If Len(rutaControlReporteGenerado) > 0 Then
        MsgBox "Reporte generado correctamente:" & vbCrLf & rutaFinal & vbCrLf & vbCrLf & "Archivo de control generado:" & vbCrLf & rutaControlReporteGenerado, vbInformation
    Else
        MsgBox "Reporte generado: " & rutaFinal, vbInformation
    End If
    Exit Sub

EH_CONTROL:
    Dim errCtrlNum As Long
    Dim errCtrlDesc As String
    Dim errCtrlSource As String
    Dim msgControl As String

    errCtrlNum = Err.Number
    errCtrlDesc = Err.Description
    errCtrlSource = Err.source

    On Error GoTo EH

    rutaControlReporteGenerado = ""

    msgControl = "Reporte principal generado correctamente:" & vbCrLf
    msgControl = msgControl & rutaFinal & vbCrLf & vbCrLf
    msgControl = msgControl & "No se pudo generar el archivo de control." & vbCrLf
    msgControl = msgControl & "Ruta control: " & rutaControlReporte & vbCrLf
    msgControl = msgControl & "Err.Number: " & CStr(errCtrlNum) & vbCrLf
    msgControl = msgControl & "Err.Source: " & errCtrlSource & vbCrLf
    msgControl = msgControl & "Err.Description: " & errCtrlDesc

    MsgBox msgControl, vbExclamation
    Resume Next

EH:
    errNum = Err.Number
    errDesc = Err.Description
    errSource = Err.source
    errLine = Erl

    If Len(etapaVisual) > 0 Then
        etapaVisualMsg = etapaVisual
    Else
        etapaVisualMsg = "(no aplica)"
    End If

    If wbOut Is Nothing Then
        wbOutMsg = "(Nothing)"
        existeBase = "(wbOut Nothing)"
        ultimaFilaBase = "(wbOut Nothing)"
        ultimaColBase = "(wbOut Nothing)"
    Else
        wbOutMsg = wbOut.name
        If HojaExiste(wbOut, "Base_Agregada") Then
            existeBase = "SI"
            ultimaFilaBase = CStr(ObtenerUltimaFilaSegura(wbOut, "Base_Agregada"))
            ultimaColBase = CStr(ObtenerUltimaColSegura(wbOut, "Base_Agregada"))
        Else
            existeBase = "NO"
            ultimaFilaBase = "(no existe)"
            ultimaColBase = "(no existe)"
        End If
    End If

    If Len(archivoEjec) > 0 Then
        archivoEjecMsg = archivoEjec
    Else
        archivoEjecMsg = "(no detectado)"
    End If

    If Len(archivoCod) > 0 Then
        archivoCodMsg = archivoCod
    Else
        archivoCodMsg = "(no detectado)"
    End If

    If Len(archivoAsignados) > 0 Then
        archivoAsignadosMsg = archivoAsignados
    Else
        archivoAsignadosMsg = "(no detectado)"
    End If

    If Len(rutaFinal) > 0 Then
        salidaMsg = rutaFinal
    Else
        salidaMsg = RutaReportesGeneradosActiva()
    End If

    If Len(ultimaFilaEjecComparativoMsg) = 0 Then
        If Not diag Is Nothing Then
            If diag.Exists("ejec_comparativo_ultima_fila") Then ultimaFilaEjecComparativoMsg = CStr(diag("ejec_comparativo_ultima_fila"))
        End If
    End If
    If Len(ultimaColEjecComparativoMsg) = 0 Then
        If Not diag Is Nothing Then
            If diag.Exists("ejec_comparativo_ultima_columna") Then ultimaColEjecComparativoMsg = CStr(diag("ejec_comparativo_ultima_columna"))
        End If
    End If
    If Len(ultimaFilaEjecComparativoMsg) = 0 Then ultimaFilaEjecComparativoMsg = "(no disponible)"
    If Len(ultimaColEjecComparativoMsg) = 0 Then ultimaColEjecComparativoMsg = "(no disponible)"

    carpetaIndicesMsg = RutaCarpetaIndicesActiva()

    msg = "Error al generar reporte." & vbCrLf & vbCrLf
    msg = msg & "Procedimiento: " & procedimiento & vbCrLf
    msg = msg & "Etapa: " & etapaActual & vbCrLf
    msg = msg & "Etapa visual: " & etapaVisualMsg & vbCrLf
    msg = msg & "Err.Number: " & errNum & vbCrLf
    msg = msg & "Err.Description: " & errDesc & vbCrLf
    msg = msg & "Err.Source: " & errSource & vbCrLf
    msg = msg & "Erl: " & errLine & vbCrLf
    msg = msg & "Workbook salida: " & wbOutMsg & vbCrLf
    msg = msg & "Existe Base_Agregada: " & existeBase & vbCrLf
    msg = msg & "Última fila Base_Agregada: " & ultimaFilaBase & vbCrLf
    msg = msg & "Última columna Base_Agregada: " & ultimaColBase & vbCrLf
    msg = msg & "Nombre hoja reporte: " & IIf(Len(hojaReporteActual) > 0, hojaReporteActual, "(no determinada)") & vbCrLf
    msg = msg & "Archivo ejecuciones: " & archivoEjecMsg & vbCrLf
    msg = msg & "Archivo codiguera: " & archivoCodMsg & vbCrLf
    msg = msg & "Archivo asignados: " & archivoAsignadosMsg & vbCrLf
    msg = msg & "Carpeta ejecuciones actual: " & IIf(Len(carpetaEjecActualMsg) > 0, carpetaEjecActualMsg, "(no determinada)") & vbCrLf
    msg = msg & "Carpeta asignados actual: " & IIf(Len(carpetaAsignadosActualMsg) > 0, carpetaAsignadosActualMsg, "(no determinada)") & vbCrLf
    msg = msg & "Carpeta ejecuciones comparativo: " & IIf(Len(carpetaEjecComparativoMsg) > 0, carpetaEjecComparativoMsg, "(no determinada)") & vbCrLf
    msg = msg & "Archivo ejecuciones comparativo: " & IIf(Len(archivoEjecComparativoMsg) > 0, archivoEjecComparativoMsg, "(no detectado)") & vbCrLf
    msg = msg & "Última fila ejecuciones comparativo: " & ultimaFilaEjecComparativoMsg & vbCrLf
    msg = msg & "Última columna ejecuciones comparativo: " & ultimaColEjecComparativoMsg & vbCrLf
    msg = msg & "Carpeta asignados comparativo: " & IIf(Len(carpetaAsignadosComparativoMsg) > 0, carpetaAsignadosComparativoMsg, "(no determinada)") & vbCrLf
    msg = msg & "Archivo asignados comparativo: " & IIf(Len(archivoAsignadosComparativoMsg) > 0, archivoAsignadosComparativoMsg, "(no detectado)") & vbCrLf
    msg = msg & "Carpeta índices: " & carpetaIndicesMsg & vbCrLf
    msg = msg & "Salida: " & salidaMsg & vbCrLf
    msg = msg & "Carpeta base local: " & ThisWorkbook.path & vbCrLf
    msg = msg & vbCrLf & DiagnosticoRutasActivas()

    msg = msg & vbCrLf & "Archivos candidatos ejecuciones actual:" & vbCrLf
    msg = msg & diagArchivosEjecActual & vbCrLf
    msg = msg & vbCrLf & "Archivos candidatos asignados actual:" & vbCrLf
    msg = msg & diagArchivosAsignadosActual & vbCrLf
    msg = msg & vbCrLf & "Archivos candidatos ejecuciones comparativo:" & vbCrLf
    msg = msg & diagArchivosEjecComparativo & vbCrLf
    msg = msg & vbCrLf & "Archivos candidatos asignados comparativo:" & vbCrLf
    msg = msg & diagArchivosAsignadosComparativo & vbCrLf
    msg = msg & vbCrLf & "Workbooks abiertos:" & vbCrLf
    msg = msg & DiagnosticoWorkbooksAbiertos() & vbCrLf

    Debug.Print String(100, "-")
    Debug.Print msg
    Debug.Print String(100, "-")

    On Error Resume Next
    If Not wbOut Is Nothing Then CerrarWorkbookSeguro wbOut, False
    CerrarWorkbookSeguro wbE, False
    CerrarWorkbookSeguro wbA, False
    CerrarWorkbookSeguro wbC, False
    CerrarWorkbookSeguro wbEComp, False
    CerrarWorkbookSeguro wbAComp, False
    On Error GoTo 0

    MsgBox msg, vbCritical
End Sub

Public Sub LeerAsignadosYAcumular(ByVal ws As Worksheet, ByVal dictCod As Object, ByVal dictLlavesCodiguera As Object, ByRef dictAsignado As Object, ByRef diag As Object, Optional ByVal wbCodiguera As Workbook, Optional ByVal anioFiltro As Long = 0, Optional ByVal archivoAsignados As String = "", Optional ByRef dictControlAsignadoPorClave As Object = Nothing)
    Dim arr As Variant, headers As Object, i As Long, clave As String, info As Variant, keyAgg As String, monto As Double
    Dim ctlAsig As Variant
    Dim colAnio As Long, anioFila As Long
    Dim filasAsignadosLeidas As Long, filasAsignadosAnio As Long
    Dim filasAsignadosConClaveEnDictCod As Long, filasAsignadosClaveExistePeroNoIncluida As Long, filasAsignadosNuevas As Long
    Dim sumaAsignadoArchivo As Double, sumaAsignadoAnio As Double, sumaAsignadoAcumulado As Double

    arr = ws.Range(ws.Cells(1, 1), ws.Cells(UltimaFilaConDatos(ws), UltimaColConDatos(ws))).Value2
    Set headers = MapearEncabezados(arr)

    ValidarColumnasAsignados headers
    colAnio = ObtenerColumnaOpcional(headers, Array("año", "anio", "ejercicio", "ej"))

    For i = 2 To UBound(arr, 1)
        filasAsignadosLeidas = filasAsignadosLeidas + 1

        monto = CDbl(0 + arr(i, ObtenerColumna(headers, Array("asignado"))))
        sumaAsignadoArchivo = sumaAsignadoArchivo + monto

        If colAnio > 0 And anioFiltro > 0 Then
            If IsNumeric(arr(i, colAnio)) Then
                anioFila = CLng(arr(i, colAnio))
                If anioFila <> anioFiltro Then GoTo SiguienteFila
            End If
        End If

        filasAsignadosAnio = filasAsignadosAnio + 1
        sumaAsignadoAnio = sumaAsignadoAnio + monto
        clave = ConstruirClaveLlavePresupuestalCodiguera(arr(i, ObtenerColumna(headers, Array("finac"))), arr(i, ObtenerColumna(headers, Array("der-f"))), arr(i, ObtenerColumna(headers, Array("pg"))), arr(i, ObtenerColumna(headers, Array("spg"))), arr(i, ObtenerColumna(headers, Array("proy"))), arr(i, ObtenerColumna(headers, Array("rubro"))), arr(i, ObtenerColumna(headers, Array("r. aux"))), arr(i, ObtenerColumna(headers, Array("ue"))), arr(i, ObtenerColumna(headers, Array("dep"))), arr(i, ObtenerColumna(headers, Array("obra"))), arr(i, ObtenerColumna(headers, Array("der. obra"))), arr(i, ObtenerColumna(headers, Array("serv"))), arr(i, ObtenerColumna(headers, Array("sniip"))))

        If dictCod.Exists(clave) Then
            info = dictCod(clave)
            keyAgg = CStr(info(0)) & "|" & CStr(info(1)) & "|" & CStr(info(2)) & "|" & CStr(info(3))
            If Not dictAsignado.Exists(keyAgg) Then dictAsignado.Add keyAgg, 0#
            dictAsignado(keyAgg) = dictAsignado(keyAgg) + monto
            If Not dictControlAsignadoPorClave Is Nothing Then
                If Not dictControlAsignadoPorClave.Exists(clave) Then dictControlAsignadoPorClave.Add clave, Array(0#, 0, CStr(info(0)), CStr(info(1)), CStr(info(2)), CStr(info(3)))
                ctlAsig = dictControlAsignadoPorClave(clave)
                ctlAsig(0) = CDbl(ctlAsig(0)) + monto
                ctlAsig(1) = CLng(ctlAsig(1)) + 1
                dictControlAsignadoPorClave(clave) = ctlAsig
            End If
            sumaAsignadoAcumulado = sumaAsignadoAcumulado + monto
            filasAsignadosConClaveEnDictCod = filasAsignadosConClaveEnDictCod + 1
        ElseIf dictLlavesCodiguera.Exists(clave) Then
            filasAsignadosClaveExistePeroNoIncluida = filasAsignadosClaveExistePeroNoIncluida + 1
        Else
            filasAsignadosNuevas = filasAsignadosNuevas + 1
            RegistrarYAgregarLlaveAsignadoFaltante wbCodiguera, diag, "asignados_faltantes", "Asignados actual", clave, arr, headers, i, archivoAsignados
            If Not dictLlavesCodiguera.Exists(clave) Then dictLlavesCodiguera.Add clave, True
        End If
SiguienteFila:
    Next i

    diag("asignados_resumen") = Array( _
        archivoAsignados, _
        filasAsignadosLeidas, _
        filasAsignadosAnio, _
        filasAsignadosConClaveEnDictCod, _
        filasAsignadosClaveExistePeroNoIncluida, _
        filasAsignadosNuevas, _
        sumaAsignadoArchivo, _
        sumaAsignadoAnio, _
        sumaAsignadoAcumulado, _
        dictAsignado.count _
    )
End Sub

Public Sub LeerCodiguera(ByVal ws As Worksheet, ByRef dictCod As Object, ByRef dictLlavesCodiguera As Object, ByRef diag As Object)
    On Error GoTo EH

    Dim arr As Variant, headers As Object, i As Long, incluir As String, clave As String, info As Variant
    Dim colTitular As Long, colClaveLlave As Long

    arr = ws.Range(ws.Cells(1, 1), ws.Cells(UltimaFilaConDatos(ws), UltimaColConDatos(ws))).Value2
    Set headers = MapearEncabezados(arr)
    colTitular = ObtenerColumna(headers, Array("titular"))
    colClaveLlave = ObtenerColumna(headers, Array("clave llave presupuestal"))
    If colTitular = 0 Then Err.Raise vbObjectError + 201, "LeerCodiguera", "Falta columna Titular en codiguera."

    For i = 2 To UBound(arr, 1)
        clave = NormalizarClaveCodigueraDesdeTexto(arr(i, colClaveLlave))
        If Len(clave) > 0 And Not dictLlavesCodiguera.Exists(clave) Then dictLlavesCodiguera.Add clave, True
        incluir = Replace(UCase$(Trim$(CStr(arr(i, ObtenerColumna(headers, Array("incluir_en_informe")))))), " ", "")
        If incluir = "SI" And Len(clave) > 0 Then
            info = Array(arr(i, colTitular), arr(i, ObtenerColumna(headers, Array("nivel_1"))), arr(i, ObtenerColumna(headers, Array("nivel_2"))), arr(i, ObtenerColumna(headers, Array("nivel_3"))))
            dictCod(clave) = info
        End If
    Next i
    Exit Sub
EH:
    Err.Raise Err.Number, "LeerCodiguera", "Error leyendo codiguera: " & Err.Description
End Sub

Public Sub LeerEjecucionesYAcumular(ByVal ws As Worksheet, ByVal anio As Long, ByVal mesCierre As Long, ByVal dictCod As Object, ByRef dictAgg As Object, ByRef diag As Object, Optional ByRef dictControlEjecMensual As Object = Nothing, Optional ByRef dictControlEjecPorClave As Object = Nothing, Optional ByRef dictControlCompActualPorClave As Object = Nothing)
    On Error GoTo EH

    Dim arr As Variant, headers As Object, i As Long, fechaValor As Date, clave As String, info As Variant, mesNum As Long, aggregateKey As String, keyAgg As String, importeMN As Double
    Dim colFecha As Long, colFinac As Long, colDerF As Long, colPG As Long, colSpg As Long, colProy As Long
    Dim colRubro As Long, colRAux As Long, colUE As Long, colDep As Long, colObra As Long, colDerObra As Long
    Dim colServ As Long, colSNIP As Long, colImporte As Long
    Dim filasLeidas As Long, filasFechaOk As Long, filasFechaNoParseada As Long, filasAnio As Long
    Dim filasHastaMes As Long, filasClaveEnDictCod As Long, filasClaveNoIncluida As Long
    Dim sumaImporteLeido As Double, sumaImporteAnioMes As Double, sumaImporteAcumulado As Double
    Dim fechaParseadaTexto As String
    Dim resumenEjec As Variant
    Dim ctlKey As String
    Dim ctlM As Object
    Dim ctlEj As Variant

    arr = ws.Range(ws.Cells(1, 1), ws.Cells(UltimaFilaConDatos(ws), UltimaColConDatos(ws))).Value2
    Set headers = MapearEncabezados(arr)

    colFecha = ObtenerColumna(headers, Array("fecha valor"))
    colFinac = ObtenerColumna(headers, Array("finac código numérico"))
    colDerF = ObtenerColumna(headers, Array("der-f código numérico"))
    colPG = ObtenerColumna(headers, Array("pg código numérico"))
    colSpg = ObtenerColumna(headers, Array("spg código numérico"))
    colProy = ObtenerColumna(headers, Array("proyecto", "proy", "proyecto código numérico", "proy código numérico"))
    colRubro = ObtenerColumna(headers, Array("rubro código numérico"))
    colRAux = ObtenerColumna(headers, Array("r. aux código numérico"))
    colUE = ObtenerColumna(headers, Array("ue código numérico"))
    colDep = ObtenerColumna(headers, Array("dep código numérico"))
    colObra = ObtenerColumna(headers, Array("obra código numérico"))
    colDerObra = ObtenerColumna(headers, Array("der. obra código numérico"))
    colServ = ObtenerColumna(headers, Array("serv código numérico"))
    colSNIP = ObtenerColumna(headers, Array("snip código numérico", "sniip código numérico", "snip", "sniip"))
    colImporte = ObtenerColumna(headers, Array("importe moneda nacional"))

    For i = 2 To UBound(arr, 1)
        filasLeidas = filasLeidas + 1
        fechaParseadaTexto = ""
        importeMN = 0#

        If Not TryDoubleSeguro(arr(i, colImporte), importeMN) Then
            RegistrarMuestraEjecucionNoAcumulada diag, "Importe moneda nacional inválido", i, arr(i, colFecha), "", "", arr(i, colImporte)
            GoTo SiguienteFila
        End If

        sumaImporteLeido = sumaImporteLeido + importeMN

        If Not TryObtenerFechaValorSeguro(arr(i, colFecha), fechaValor) Then
            filasFechaNoParseada = filasFechaNoParseada + 1
            RegistrarMuestraEjecucionNoAcumulada diag, "Fecha valor no parseada", i, arr(i, colFecha), "", "", importeMN
            GoTo SiguienteFila
        End If

        filasFechaOk = filasFechaOk + 1
        fechaParseadaTexto = Format$(fechaValor, "yyyy-mm-dd")

        If Year(fechaValor) <> anio Then
            RegistrarMuestraEjecucionNoAcumulada diag, "Fecha fuera del año seleccionado", i, arr(i, colFecha), fechaParseadaTexto, "", importeMN
            GoTo SiguienteFila
        End If

        filasAnio = filasAnio + 1

        If Month(fechaValor) > mesCierre Then
            RegistrarMuestraEjecucionNoAcumulada diag, "Fecha posterior al mes de cierre", i, arr(i, colFecha), fechaParseadaTexto, "", importeMN
            GoTo SiguienteFila
        End If

        filasHastaMes = filasHastaMes + 1
        sumaImporteAnioMes = sumaImporteAnioMes + importeMN

        clave = ConstruirClaveLlavePresupuestalCodiguera(arr(i, colFinac), arr(i, colDerF), arr(i, colPG), arr(i, colSpg), arr(i, colProy), arr(i, colRubro), arr(i, colRAux), arr(i, colUE), arr(i, colDep), arr(i, colObra), arr(i, colDerObra), arr(i, colServ), arr(i, colSNIP))

        If Not dictCod.Exists(clave) Then
            filasClaveNoIncluida = filasClaveNoIncluida + 1
            RegistrarMuestraEjecucionNoAcumulada diag, "Llave no incluida en codiguera/dictCod", i, arr(i, colFecha), fechaParseadaTexto, clave, importeMN
            GoTo SiguienteFila
        End If

        filasClaveEnDictCod = filasClaveEnDictCod + 1
        info = dictCod(clave)
        mesNum = Month(fechaValor)
        aggregateKey = CStr(info(0)) & "|" & CStr(info(1)) & "|" & CStr(info(2)) & "|" & CStr(info(3)) & "|" & CStr(mesNum)
        If Not dictAgg.Exists(aggregateKey) Then dictAgg.Add aggregateKey, 0#
        dictAgg(aggregateKey) = dictAgg(aggregateKey) + importeMN
        sumaImporteAcumulado = sumaImporteAcumulado + importeMN
        If Not dictControlEjecMensual Is Nothing Then
            ctlKey = clave & "|" & CStr(mesNum)
            If Not dictControlEjecMensual.Exists(ctlKey) Then
                Set ctlM = CreateObject("Scripting.Dictionary")
                ctlM("clave") = clave: ctlM("mesNum") = mesNum: ctlM("mesNombre") = MesesES()(mesNum - 1)
                ctlM("financiamiento") = CStr(info(0)): ctlM("nivel1") = CStr(info(1)): ctlM("nivel2") = CStr(info(2)): ctlM("nivel3") = CStr(info(3))
                ctlM("ejecutado") = 0#: ctlM("cantidadLineas") = 0: ctlM("primeraFilaOrigen") = i: ctlM("ultimaFilaOrigen") = i
                dictControlEjecMensual.Add ctlKey, ctlM
            End If
            Set ctlM = dictControlEjecMensual(ctlKey)
            ctlM("ejecutado") = CDbl(ctlM("ejecutado")) + importeMN
            ctlM("cantidadLineas") = CLng(ctlM("cantidadLineas")) + 1
            ctlM("ultimaFilaOrigen") = i
        End If
        If Not dictControlEjecPorClave Is Nothing Then
            keyAgg = CStr(info(0)) & "|" & CStr(info(1)) & "|" & CStr(info(2)) & "|" & CStr(info(3))
            If Not dictControlEjecPorClave.Exists(clave) Then dictControlEjecPorClave.Add clave, Array(0#, 0, CStr(info(0)), CStr(info(1)), CStr(info(2)), CStr(info(3)))
            ctlEj = dictControlEjecPorClave(clave): ctlEj(0) = CDbl(ctlEj(0)) + importeMN: ctlEj(1) = CLng(ctlEj(1)) + 1
            dictControlEjecPorClave(clave) = ctlEj
            If Not dictControlCompActualPorClave Is Nothing Then dictControlCompActualPorClave(clave) = ctlEj
        End If

SiguienteFila:
    Next i

    resumenEjec = Array(filasLeidas, filasFechaOk, filasFechaNoParseada, filasAnio, filasHastaMes, filasClaveEnDictCod, filasClaveNoIncluida, sumaImporteLeido, sumaImporteAnioMes, sumaImporteAcumulado, dictAgg.count)
    diag("ejecuciones_resumen") = resumenEjec

    Exit Sub
EH:
    Err.Raise Err.Number, "LeerEjecucionesYAcumular", "Error leyendo ejecuciones: " & Err.Description
End Sub

Private Sub RegistrarMuestraEjecucionNoAcumulada(ByRef diag As Object, ByVal motivo As String, ByVal filaOrigen As Long, ByVal fechaValorOriginal As Variant, ByVal fechaParseada As String, ByVal clave As String, ByVal importeMN As Variant)
    Const MAX_TOTAL As Long = 50
    Const MAX_POR_MOTIVO As Long = 30

    Dim d As Object
    Dim claveRegistro As String
    Dim arr As Variant
    Dim conteoMotivo As Long
    Dim item As Variant

    If diag Is Nothing Then Exit Sub

    If Not diag.Exists("ejecuciones_muestra_no_acumuladas") Then Set diag("ejecuciones_muestra_no_acumuladas") = CreateObject("Scripting.Dictionary")
    Set d = diag("ejecuciones_muestra_no_acumuladas")

    If d.count >= MAX_TOTAL Then Exit Sub

    conteoMotivo = 0
    For Each item In d.Items
        If CStr(item(0)) = motivo Then conteoMotivo = conteoMotivo + 1
    Next item
    If conteoMotivo >= MAX_POR_MOTIVO Then Exit Sub

    claveRegistro = CStr(d.count + 1)
    arr = Array(motivo, filaOrigen, TextoSeguro(fechaValorOriginal), fechaParseada, clave, importeMN)
    d(claveRegistro) = arr
End Sub

Private Sub CompletarMesesAnioEnDictAgg(ByRef dictAgg As Object)
    Dim dictRows As Object
    Dim k As Variant
    Dim partes() As String
    Dim rowKey As String
    Dim m As Long
    Dim fullKey As String

    Set dictRows = CreateObject("Scripting.Dictionary")

    For Each k In dictAgg.keys
        partes = Split(CStr(k), "|")
        If UBound(partes) >= 4 Then
            rowKey = CStr(partes(0)) & "|" & CStr(partes(1)) & "|" & CStr(partes(2)) & "|" & CStr(partes(3))
            If Not dictRows.Exists(rowKey) Then dictRows.Add rowKey, True
        End If
    Next k

    For Each k In dictRows.keys
        For m = 1 To 12
            fullKey = CStr(k) & "|" & CStr(m)
            If Not dictAgg.Exists(fullKey) Then dictAgg.Add fullKey, 0#
        Next m
    Next k
End Sub

Public Sub ConstruirBaseAgregadaReporte(ByVal ws As Worksheet, ByVal dictAgg As Object)
    Dim fila As Long, dictKey As Variant, partes() As String, importeSalida As Double, factor As Double
    Dim arrMesesMin As Variant
    ws.Range("A1:G1").Value2 = Array("Financiamiento", "Nivel_1", "Nivel_2", "Nivel_3", "MesNum", "MesNombre", "Importe")
    arrMesesMin = MesesESMin()
    factor = FactorEscalaImporte()
    fila = 2
    For Each dictKey In dictAgg.keys
        partes = Split(CStr(dictKey), "|")
        ws.Cells(fila, 1).value = LimpiarTexto(CStr(partes(0)))
        ws.Cells(fila, 2).value = LimpiarTexto(CStr(partes(1)))
        ws.Cells(fila, 3).value = LimpiarTexto(CStr(partes(2)))
        ws.Cells(fila, 4).value = LimpiarTexto(CStr(partes(3)))
        ws.Cells(fila, 5).value = CLng(partes(4))
        ws.Cells(fila, 6).value = arrMesesMin(CLng(partes(4)) - 1)
        importeSalida = CDbl(dictAgg(dictKey)) / factor
        ws.Cells(fila, 7).value = importeSalida
        fila = fila + 1
    Next dictKey
End Sub

Public Function GuardarReporteLiviano(ByVal wbOut As Workbook, ByVal anio As Long, ByVal mesNum As Long) As String
    Dim ruta As String, fileName As String
    Dim carpetaSalida As String
    Dim fechaReporte As Date
    On Error GoTo EH

    fechaReporte = DateSerial(anio, mesNum + 1, 0)
    carpetaSalida = RutaMesReportesGeneradosGG(anio, mesNum)
    fileName = "Informe_GG_Ejecucion_Mensual_" & anio & "_" & Format$(mesNum, "00") & "_" & Format$(Now, "yyyymmdd_hhnn") & ".xlsx"
    ruta = CombinarRuta(carpetaSalida, fileName)
    wbOut.SaveAs ruta, xlOpenXMLWorkbook
    GuardarReporteLiviano = ruta
    Exit Function
EH:
    Err.Raise Err.Number, "GuardarReporteLiviano", "Error guardando reporte liviano: " & Err.Description & " | Fecha: " & Format$(fechaReporte, "yyyy-mm-dd") & " | Ruta: " & ruta
End Function


Private Function PrepararHojaDiagnosticoLimpia(ByVal wb As Workbook) As Worksheet
    On Error GoTo EH

    Dim ws As Worksheet

    If wb Is Nothing Then
        Err.Raise vbObjectError + 2400, "PrepararHojaDiagnosticoLimpia", "wb es Nothing."
    End If

    Set ws = Nothing
    On Error Resume Next
    Set ws = wb.Worksheets(DIAG_SHEET_NAME)
    On Error GoTo EH

    If ws Is Nothing Then
        Set ws = wb.Worksheets.Add(After:=wb.Worksheets(wb.Worksheets.count))
        ws.name = DIAG_SHEET_NAME
    Else
        ws.Visible = xlSheetVisible
    End If

    If ws.AutoFilterMode Then ws.AutoFilterMode = False

    Do While ws.ListObjects.count > 0
        ws.ListObjects(1).Delete
    Loop

    Do While ws.Shapes.count > 0
        ws.Shapes(1).Delete
    Loop

    ws.Cells.Clear
    ws.Cells.ClearComments

    On Error Resume Next
    ws.Cells.ClearNotes
    ws.Hyperlinks.Delete
    ws.Cells.Validation.Delete
    ws.ResetAllPageBreaks
    On Error GoTo EH

    Set PrepararHojaDiagnosticoLimpia = ws
    Exit Function

EH:
    Err.Raise Err.Number, "PrepararHojaDiagnosticoLimpia", _
        "No se pudo preparar la hoja " & DIAG_SHEET_NAME & ". " & Err.Description
End Function

Public Sub EscribirDiagnostico(ByVal wb As Workbook, ByVal diag As Object, ByVal archivoEjec As String, ByVal archivoCod As String, ByVal anio As Long, ByVal mesNum As Long)
    Dim ws As Worksheet, d As Object, k As Variant, it As Variant
    Dim filaActual As Long, muestraCount As Long
    Set ws = PrepararHojaDiagnosticoLimpia(wb)

    filaActual = 1
    ws.Cells(filaActual, 1).value = "Campo": ws.Cells(filaActual, 2).value = "Valor"
    filaActual = filaActual + 1

    ws.Cells(filaActual, 1).value = "Archivo ejecuciones": ws.Cells(filaActual, 2).value = archivoEjec: filaActual = filaActual + 1
    ws.Cells(filaActual, 1).value = "Archivo codiguera": ws.Cells(filaActual, 2).value = archivoCod: filaActual = filaActual + 1
    ws.Cells(filaActual, 1).value = "Año": ws.Cells(filaActual, 2).value = anio: filaActual = filaActual + 1
    ws.Cells(filaActual, 1).value = "Mes cierre": ws.Cells(filaActual, 2).value = mesNum: filaActual = filaActual + 1

    If diag.Exists("archivo_ejec_comparativo") Then ws.Cells(2, 4).value = "Archivo ejecuciones comparativo": ws.Cells(2, 5).value = diag("archivo_ejec_comparativo")
    If diag.Exists("archivo_asignados_comparativo") Then ws.Cells(3, 4).value = "Archivo asignados comparativo": ws.Cells(3, 5).value = diag("archivo_asignados_comparativo")
    If diag.Exists("anio_comparativo") Then ws.Cells(4, 4).value = "Año comparativo": ws.Cells(4, 5).value = diag("anio_comparativo")

    filaActual = filaActual + 1

    If diag.Exists("ejecuciones_resumen") Then
        it = diag("ejecuciones_resumen")

        ws.Cells(filaActual, 1).value = "Resumen ejecuciones"
        ws.Cells(filaActual, 1).Font.Bold = True
        filaActual = filaActual + 1

        ws.Cells(filaActual, 1).value = "Filas leídas ejecuciones": ws.Cells(filaActual, 2).value = it(0): filaActual = filaActual + 1
        ws.Cells(filaActual, 1).value = "Filas con fecha parseada": ws.Cells(filaActual, 2).value = it(1): filaActual = filaActual + 1
        ws.Cells(filaActual, 1).value = "Filas con fecha no parseada": ws.Cells(filaActual, 2).value = it(2): filaActual = filaActual + 1
        ws.Cells(filaActual, 1).value = "Filas del año seleccionado": ws.Cells(filaActual, 2).value = it(3): filaActual = filaActual + 1
        ws.Cells(filaActual, 1).value = "Filas hasta mes de cierre": ws.Cells(filaActual, 2).value = it(4): filaActual = filaActual + 1
        ws.Cells(filaActual, 1).value = "Filas con llave incluida en dictCod": ws.Cells(filaActual, 2).value = it(5): filaActual = filaActual + 1
        ws.Cells(filaActual, 1).value = "Filas con llave no incluida": ws.Cells(filaActual, 2).value = it(6): filaActual = filaActual + 1
        ws.Cells(filaActual, 1).value = "Total importe leído": ws.Cells(filaActual, 2).value = it(7): filaActual = filaActual + 1
        ws.Cells(filaActual, 1).value = "Total importe año/mes": ws.Cells(filaActual, 2).value = it(8): filaActual = filaActual + 1
        ws.Cells(filaActual, 1).value = "Total importe acumulado": ws.Cells(filaActual, 2).value = it(9): filaActual = filaActual + 1
        ws.Cells(filaActual, 1).value = "Claves acumuladas dictAgg": ws.Cells(filaActual, 2).value = it(10): filaActual = filaActual + 1

        filaActual = filaActual + 1
    End If

    If diag.Exists("ejecuciones_muestra_no_acumuladas") Then
        ws.Cells(filaActual, 1).value = "Muestra de ejecuciones no acumuladas"
        ws.Cells(filaActual, 1).Font.Bold = True
        filaActual = filaActual + 1

        ws.Range("A" & filaActual & ":F" & filaActual).Value2 = Array("Motivo", "Fila origen", "Fecha valor original", "Fecha parseada", "Clave calculada", "Importe moneda nacional")
        ws.Range("A" & filaActual & ":F" & filaActual).Font.Bold = True
        ws.Range("A" & filaActual & ":F" & filaActual).Interior.Color = RGB(242, 242, 242)
        filaActual = filaActual + 1

        Set d = diag("ejecuciones_muestra_no_acumuladas")
        muestraCount = 0
        For Each k In d.keys
            it = d(k)
            ws.Range("A" & filaActual & ":F" & filaActual).value = it
            filaActual = filaActual + 1
            muestraCount = muestraCount + 1
            If muestraCount >= 50 Then Exit For
        Next k

        filaActual = filaActual + 1
    End If

    If diag.Exists("asignados_resumen") Then
        it = diag("asignados_resumen")
        ws.Cells(filaActual, 1).value = "Archivo asignados detectado": ws.Cells(filaActual, 2).value = it(0): filaActual = filaActual + 1
        ws.Cells(filaActual, 1).value = "Filas archivo asignados": ws.Cells(filaActual, 2).value = it(1): filaActual = filaActual + 1
        ws.Cells(filaActual, 1).value = "Filas usadas año seleccionado": ws.Cells(filaActual, 2).value = it(2): filaActual = filaActual + 1
        ws.Cells(filaActual, 1).value = "Filas con clave en dictCod": ws.Cells(filaActual, 2).value = it(3): filaActual = filaActual + 1
        ws.Cells(filaActual, 1).value = "Filas clave en codiguera no incluidas": ws.Cells(filaActual, 2).value = it(4): filaActual = filaActual + 1
        ws.Cells(filaActual, 1).value = "Filas nuevas": ws.Cells(filaActual, 2).value = it(5): filaActual = filaActual + 1
        ws.Cells(filaActual, 1).value = "Total Asignado leído": ws.Cells(filaActual, 2).value = it(6): filaActual = filaActual + 1
        ws.Cells(filaActual, 1).value = "Total Asignado del año": ws.Cells(filaActual, 2).value = it(7): filaActual = filaActual + 1
        ws.Cells(filaActual, 1).value = "Total Asignado acumulado": ws.Cells(filaActual, 2).value = it(8): filaActual = filaActual + 1
        ws.Cells(filaActual, 1).value = "Claves acumuladas dictAsignado": ws.Cells(filaActual, 2).value = it(9): filaActual = filaActual + 1
    End If

    filaActual = filaActual + 1

    If diag.Exists("asignados_faltantes") Then
        ws.Cells(filaActual, 1).value = "Llaves nuevas agregadas a codiguera - pendientes de clasificación"
        ws.Cells(filaActual, 1).Font.Bold = True
        filaActual = filaActual + 1

        ws.Range("A" & filaActual & ":R" & filaActual).Value2 = Array("Origen", "Archivo", "Fila origen asignados", "Clave normalizada", "Finac", "Der-F", "PG", "Spg", "Proy", "Rubro", "R. Aux", "UE", "Dep", "Obra", "Der. Obra", "Serv", "SNIIP", "Estado")
        ws.Range("A" & filaActual & ":R" & filaActual).Font.Bold = True
        ws.Range("A" & filaActual & ":R" & filaActual).Interior.Color = RGB(242, 242, 242)
        filaActual = filaActual + 1

        Set d = diag("asignados_faltantes")
        For Each k In d.keys
            it = d(k)
            ws.Range("A" & filaActual & ":R" & filaActual).value = it
            filaActual = filaActual + 1
        Next k

        filaActual = filaActual + 2
    End If

    If diag.Exists("comparativo_asignados_faltantes") Then
        ws.Cells(filaActual, 1).value = "Llaves nuevas del asignado comparativo agregadas a codiguera - pendientes de clasificación e índice"
        ws.Cells(filaActual, 1).Font.Bold = True
        filaActual = filaActual + 1

        ws.Range("A" & filaActual & ":R" & filaActual).Value2 = Array("Origen", "Archivo", "Fila origen asignados", "Clave normalizada", "Finac", "Der-F", "PG", "Spg", "Proy", "Rubro", "R. Aux", "UE", "Dep", "Obra", "Der. Obra", "Serv", "SNIIP", "Estado")
        ws.Range("A" & filaActual & ":R" & filaActual).Font.Bold = True
        ws.Range("A" & filaActual & ":R" & filaActual).Interior.Color = RGB(242, 242, 242)
        filaActual = filaActual + 1

        Set d = diag("comparativo_asignados_faltantes")
        For Each k In d.keys
            it = d(k)
            ws.Range("A" & filaActual & ":R" & filaActual).value = it
            filaActual = filaActual + 1
        Next k

        filaActual = filaActual + 2
    End If


    ws.Rows(1).Font.Bold = True
    ws.Columns("A:S").AutoFit
End Sub

Public Sub LeerCodigueraIndices(ByVal ws As Worksheet, ByRef dictIndicePorClave As Object)
    Dim arr As Variant, headers As Object, i As Long, clave As String
    arr = ws.Range(ws.Cells(1, 1), ws.Cells(UltimaFilaConDatos(ws), UltimaColConDatos(ws))).Value2
    Set headers = MapearEncabezados(arr)
    For i = 2 To UBound(arr, 1)
        clave = NormalizarClaveCodigueraDesdeTexto(arr(i, ObtenerColumna(headers, Array("clave llave presupuestal"))))
        If Len(clave) > 0 Then dictIndicePorClave(clave) = Trim$(CStr(arr(i, ObtenerColumna(headers, Array("indice")))))
    Next i
End Sub

Public Function ClavePeriodoIndice(ByVal anio As Long, ByVal mes As Long) As String
    ClavePeriodoIndice = Format$(DateSerial(anio, mes, 1), "yyyy-mm")
End Function

Private Function ResumenAsignadosParaError(ByVal diag As Object) As String
    Dim it As Variant
    Dim mensaje As String

    If diag Is Nothing Then Exit Function
    If Not diag.Exists("asignados_resumen") Then Exit Function

    it = diag("asignados_resumen")

    mensaje = "Filas asignados leídas: " & CStr(it(1)) & vbCrLf
    mensaje = mensaje & "Filas asignados del año: " & CStr(it(2)) & vbCrLf
    mensaje = mensaje & "Claves acumuladas en dictCod: " & CStr(it(3)) & vbCrLf
    mensaje = mensaje & "Claves existentes pero no incluidas: " & CStr(it(4)) & vbCrLf
    mensaje = mensaje & "Claves nuevas: " & CStr(it(5)) & vbCrLf
    mensaje = mensaje & "Total Asignado leído: " & Format(it(6), "#,##0") & vbCrLf
    mensaje = mensaje & "Total Asignado del año: " & Format(it(7), "#,##0") & vbCrLf
    mensaje = mensaje & "Total Asignado acumulado: " & Format(it(8), "#,##0") & vbCrLf
    mensaje = mensaje & "Cantidad claves dictAsignado: " & CStr(it(9))

    If CLng(0 + it(2)) = 0 Then
        mensaje = mensaje & vbCrLf & "Atención: el archivo de asignados no tiene filas para el año seleccionado. Revise si el archivo corresponde al año del reporte."
    End If

    ResumenAsignadosParaError = mensaje
End Function

Private Function SumaValoresDiccionario(ByVal d As Object) As Double
    Dim k As Variant
    For Each k In d.keys
        SumaValoresDiccionario = SumaValoresDiccionario + CDbl(d(k))
    Next k
End Function

Private Function ObtenerColumnaOpcional(ByVal headers As Object, ByVal aliases As Variant) As Long
    Dim i As Long, a As String
    For i = LBound(aliases) To UBound(aliases)
        a = LCase$(LimpiarTexto(CStr(aliases(i))))
        If headers.Exists(a) Then ObtenerColumnaOpcional = CLng(headers(a)): Exit Function
    Next i
End Function

Private Sub ValidarColumnasAsignados(ByVal headers As Object)
    Dim req As Variant, i As Long
    req = Array("finac", "der-f", "pg", "spg", "proy", "rubro", "r. aux", "ue", "dep", "obra", "der. obra", "serv", "sniip", "asignado")
    For i = LBound(req) To UBound(req)
        If Not headers.Exists(CStr(req(i))) Then
            If CStr(req(i)) = "asignado" Then
                Err.Raise vbObjectError + 1201, "LeerAsignadosYAcumular", "No se encontró la columna 'Asignado' en el archivo de asignados. No se puede generar la hoja % ejecución."
            Else
                Err.Raise vbObjectError + 1202, "LeerAsignadosYAcumular", "No se encontró la columna '" & CStr(req(i)) & "' en el archivo de asignados. No se puede construir la llave presupuestal."
            End If
        End If
    Next i
End Sub


Private Function NormalizarClaveCodigueraDesdeTexto(ByVal valor As Variant) As String
    Dim partes() As String, i As Long
    Dim vacio(0 To 12) As Variant
    Dim componentes(0 To 12) As Variant
    Dim texto As String

    texto = Replace(CStr(valor), "|", "-")
    texto = LimpiarTexto(texto)
    If Len(texto) = 0 Then Exit Function
    partes = Split(texto, "-")
    If UBound(partes) = 12 Then
        For i = 0 To 12
            componentes(i) = partes(i)
        Next i
    Else
        For i = 0 To 12
            componentes(i) = vacio(i)
        Next i
        componentes(0) = texto
    End If
    NormalizarClaveCodigueraDesdeTexto = ConstruirClaveLlavePresupuestalCodiguera(componentes(0), componentes(1), componentes(2), componentes(3), componentes(4), componentes(5), componentes(6), componentes(7), componentes(8), componentes(9), componentes(10), componentes(11), componentes(12))
End Function

Private Sub RegistrarYAgregarLlaveAsignadoFaltante( _
    ByVal wbCodiguera As Workbook, _
    ByRef diag As Object, _
    ByVal claveDiag As String, _
    ByVal origen As String, _
    ByVal clave As String, _
    ByRef arr As Variant, _
    ByVal headers As Object, _
    ByVal fila As Long, _
    ByVal archivoAsignados As String)
    Dim wsC As Worksheet, hdrC As Object, lastR As Long, newR As Long, sec As Collection
    Dim rowInfo(0 To 17) As Variant
    If Not diag.Exists(claveDiag) Then Set diag(claveDiag) = CreateObject("Scripting.Dictionary")
    If diag(claveDiag).Exists(clave) Then Exit Sub

    rowInfo(0) = origen
    rowInfo(1) = archivoAsignados
    rowInfo(2) = fila
    rowInfo(3) = clave
    rowInfo(4) = TextoSeguro(arr(fila, ObtenerColumna(headers, Array("finac"))))
    rowInfo(5) = TextoSeguro(arr(fila, ObtenerColumna(headers, Array("der-f"))))
    rowInfo(6) = TextoSeguro(arr(fila, ObtenerColumna(headers, Array("pg"))))
    rowInfo(7) = TextoSeguro(arr(fila, ObtenerColumna(headers, Array("spg"))))
    rowInfo(8) = TextoSeguro(arr(fila, ObtenerColumna(headers, Array("proy"))))
    rowInfo(9) = TextoSeguro(arr(fila, ObtenerColumna(headers, Array("rubro"))))
    rowInfo(10) = TextoSeguro(arr(fila, ObtenerColumna(headers, Array("r. aux"))))
    rowInfo(11) = TextoSeguro(arr(fila, ObtenerColumna(headers, Array("ue"))))
    rowInfo(12) = TextoSeguro(arr(fila, ObtenerColumna(headers, Array("dep"))))
    rowInfo(13) = TextoSeguro(arr(fila, ObtenerColumna(headers, Array("obra"))))
    rowInfo(14) = TextoSeguro(arr(fila, ObtenerColumna(headers, Array("der. obra"))))
    rowInfo(15) = TextoSeguro(arr(fila, ObtenerColumna(headers, Array("serv"))))
    rowInfo(16) = TextoSeguro(arr(fila, ObtenerColumna(headers, Array("sniip"))))
    rowInfo(17) = "Agregada a codiguera - pendiente clasificar"

    diag(claveDiag)(clave) = rowInfo

    If wbCodiguera Is Nothing Then Exit Sub
    Set wsC = ObtenerHojaCodiguera(wbCodiguera)
    lastR = UltimaFilaConDatos(wsC): newR = lastR + 1
    wsC.Rows(lastR).Copy: wsC.Rows(newR).PasteSpecial xlPasteFormats: wsC.Rows(newR).PasteSpecial xlPasteValidation
    Application.CutCopyMode = False
    Set hdrC = MapearEncabezados(wsC.Range(wsC.Cells(1, 1), wsC.Cells(1, UltimaColConDatos(wsC))).Value2)
    wsC.Cells(newR, ObtenerColumna(hdrC, Array("finac"))).value = TextoSeguro(arr(fila, ObtenerColumna(headers, Array("finac"))))
    wsC.Cells(newR, ObtenerColumna(hdrC, Array("der-f"))).value = TextoSeguro(arr(fila, ObtenerColumna(headers, Array("der-f"))))
    wsC.Cells(newR, ObtenerColumna(hdrC, Array("pg"))).value = TextoSeguro(arr(fila, ObtenerColumna(headers, Array("pg"))))
    wsC.Cells(newR, ObtenerColumna(hdrC, Array("spg"))).value = TextoSeguro(arr(fila, ObtenerColumna(headers, Array("spg"))))
    wsC.Cells(newR, ObtenerColumna(hdrC, Array("proy"))).value = TextoSeguro(arr(fila, ObtenerColumna(headers, Array("proy"))))
    wsC.Cells(newR, ObtenerColumna(hdrC, Array("rubro"))).value = TextoSeguro(arr(fila, ObtenerColumna(headers, Array("rubro"))))
    wsC.Cells(newR, ObtenerColumna(hdrC, Array("r. aux"))).value = TextoSeguro(arr(fila, ObtenerColumna(headers, Array("r. aux"))))
    wsC.Cells(newR, ObtenerColumna(hdrC, Array("ue"))).value = TextoSeguro(arr(fila, ObtenerColumna(headers, Array("ue"))))
    wsC.Cells(newR, ObtenerColumna(hdrC, Array("dep"))).value = TextoSeguro(arr(fila, ObtenerColumna(headers, Array("dep"))))
    wsC.Cells(newR, ObtenerColumna(hdrC, Array("obra"))).value = TextoSeguro(arr(fila, ObtenerColumna(headers, Array("obra"))))
    wsC.Cells(newR, ObtenerColumna(hdrC, Array("der. obra"))).value = TextoSeguro(arr(fila, ObtenerColumna(headers, Array("der. obra"))))
    wsC.Cells(newR, ObtenerColumna(hdrC, Array("serv"))).value = TextoSeguro(arr(fila, ObtenerColumna(headers, Array("serv"))))
    wsC.Cells(newR, ObtenerColumna(hdrC, Array("sniip"))).value = TextoSeguro(arr(fila, ObtenerColumna(headers, Array("sniip"))))
    wsC.Cells(newR, ObtenerColumna(hdrC, Array("clave llave presupuestal"))).value = clave
    CompletarCodigoSiExiste wsC, hdrC, newR, "finac código numérico", arr(fila, ObtenerColumna(headers, Array("finac")))
    CompletarCodigoSiExiste wsC, hdrC, newR, "der-f código numérico", arr(fila, ObtenerColumna(headers, Array("der-f")))
    CompletarCodigoSiExiste wsC, hdrC, newR, "pg código numérico", arr(fila, ObtenerColumna(headers, Array("pg")))
    CompletarCodigoSiExiste wsC, hdrC, newR, "spg código numérico", arr(fila, ObtenerColumna(headers, Array("spg")))
    CompletarCodigoSiExiste wsC, hdrC, newR, "rubro código numérico", arr(fila, ObtenerColumna(headers, Array("rubro")))
    CompletarCodigoSiExiste wsC, hdrC, newR, "r. aux código numérico", arr(fila, ObtenerColumna(headers, Array("r. aux")))
    CompletarCodigoSiExiste wsC, hdrC, newR, "ue código numérico", arr(fila, ObtenerColumna(headers, Array("ue")))
    CompletarCodigoSiExiste wsC, hdrC, newR, "dep código numérico", arr(fila, ObtenerColumna(headers, Array("dep")))
    CompletarCodigoSiExiste wsC, hdrC, newR, "obra código numérico", arr(fila, ObtenerColumna(headers, Array("obra")))
    CompletarCodigoSiExiste wsC, hdrC, newR, "der. obra código numérico", arr(fila, ObtenerColumna(headers, Array("der. obra")))
    CompletarCodigoSiExiste wsC, hdrC, newR, "serv código numérico", arr(fila, ObtenerColumna(headers, Array("serv")))
    CompletarCodigoSiExiste wsC, hdrC, newR, "snip código numérico", arr(fila, ObtenerColumna(headers, Array("sniip")))
End Sub

Private Sub CompletarCodigoSiExiste(ByVal ws As Worksheet, ByVal headers As Object, ByVal fila As Long, ByVal nombreColumna As String, ByVal valor As Variant)
    Dim col As Long
    col = ObtenerColumnaOpcional(headers, Array(nombreColumna))
    If col > 0 Then ws.Cells(fila, col).value = Split(ConstruirClaveLlavePresupuestalCodiguera(valor, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0), "-")(0)
End Sub

Private Function NormalizarPeriodoIndiceDesdeValor(ByVal valor As Variant) As String
    On Error GoTo EH

    Dim s As String
    Dim n As Double

    If IsError(valor) Then Exit Function
    If IsNull(valor) Then Exit Function
    If IsEmpty(valor) Then Exit Function

    If IsDate(valor) Then
        NormalizarPeriodoIndiceDesdeValor = Format$(CDate(valor), "yyyy-mm")
        Exit Function
    End If

    If IsNumeric(valor) Then
        n = CDbl(valor)
        If n > 0 And n < 2958466 Then
            NormalizarPeriodoIndiceDesdeValor = Format$(DateSerial(1899, 12, 30) + n, "yyyy-mm")
            Exit Function
        End If
    End If

    s = LimpiarTexto(TextoSeguro(valor))
    s = Replace(s, "/", "-")

    If Len(s) >= 7 Then
        If Mid$(s, 5, 1) = "-" Then
            NormalizarPeriodoIndiceDesdeValor = Left$(s, 7)
            Exit Function
        End If
    End If

    Exit Function
EH:
    NormalizarPeriodoIndiceDesdeValor = ""
End Function

Private Function TipoIndiceDesdeRutaArchivo(ByVal rutaArchivoIndice As String) As String
    Dim nombre As String
    nombre = UCase$(Mid$(rutaArchivoIndice, InStrRev(rutaArchivoIndice, "\") + 1))

    If InStr(1, nombre, "IMSN", vbTextCompare) > 0 Then
        TipoIndiceDesdeRutaArchivo = "IMSN"
    ElseIf InStr(1, nombre, "IPC", vbTextCompare) > 0 Then
        TipoIndiceDesdeRutaArchivo = "IPC"
    Else
        TipoIndiceDesdeRutaArchivo = "índice"
    End If
End Function

Private Function NombreArchivoDesdeRuta(ByVal rutaArchivo As String) As String
    Dim p As Long
    p = InStrRev(rutaArchivo, "\")
    If p > 0 Then
        NombreArchivoDesdeRuta = Mid$(rutaArchivo, p + 1)
    Else
        NombreArchivoDesdeRuta = rutaArchivo
    End If
End Function

Public Function LeerValorIndice(ByVal rutaArchivoIndice As String, ByVal anio As Long, ByVal mes As Long) As Double
    On Error GoTo EH

    Dim wb As Workbook
    Dim ws As Worksheet
    Dim lr As Long
    Dim i As Long
    Dim periodo As String
    Dim periodoFila As String
    Dim vA As Variant
    Dim vB As Variant
    Dim tipoIndice As String
    Dim nombreArchivo As String

    periodo = ClavePeriodoIndice(anio, mes)
    tipoIndice = TipoIndiceDesdeRutaArchivo(rutaArchivoIndice)
    nombreArchivo = NombreArchivoDesdeRuta(rutaArchivoIndice)

    Set wb = Workbooks.Open(rutaArchivoIndice, readOnly:=True)
    Set ws = wb.Worksheets(1)
    lr = UltimaFilaConDatos(ws)

    For i = 1 To lr
        vA = ws.Cells(i, 1).Value2
        periodoFila = NormalizarPeriodoIndiceDesdeValor(vA)

        If periodoFila = periodo Then
            vB = ws.Cells(i, 2).Value2

            If IsError(vB) Or IsNull(vB) Or IsEmpty(vB) Then
                CerrarWorkbookSeguro wb, False
                Err.Raise vbObjectError + 1982, "LeerValorIndice", _
                    "El índice " & tipoIndice & " para " & periodo & " está vacío o tiene error en el archivo " & nombreArchivo & ". Actualice la planilla de índices antes de generar el comparativo."
            End If

            If Not IsNumeric(vB) Then
                CerrarWorkbookSeguro wb, False
                Err.Raise vbObjectError + 1982, "LeerValorIndice", _
                    "El índice " & tipoIndice & " para " & periodo & " no es numérico en el archivo " & nombreArchivo & ". Valor encontrado: " & TextoSeguro(vB) & ". Actualice la planilla de índices antes de generar el comparativo."
            End If

            LeerValorIndice = CDbl(vB)
            CerrarWorkbookSeguro wb, False
            Exit Function
        End If
    Next i

    CerrarWorkbookSeguro wb, False

    Err.Raise vbObjectError + 1981, "LeerValorIndice", _
        "No se encontró el índice " & tipoIndice & " para " & periodo & " en el archivo " & nombreArchivo & ". Actualice la planilla de índices antes de generar el comparativo."

    Exit Function
EH:
    Dim n As Long
    Dim d As String
    Dim src As String

    n = Err.Number
    d = Err.Description
    src = Err.source

    On Error Resume Next
    CerrarWorkbookSeguro wb, False
    On Error GoTo 0

    If src = "LeerValorIndice" And (n = vbObjectError + 1981 Or n = vbObjectError + 1982) Then
        Err.Raise n, "LeerValorIndice", d
    Else
        Err.Raise n, "LeerValorIndice", _
            "Error leyendo índice " & tipoIndice & "." & vbCrLf & _
            "Archivo: " & rutaArchivoIndice & vbCrLf & _
            "Periodo buscado: " & periodo & vbCrLf & _
            "Err.Source original: " & src & vbCrLf & _
            "Err.Description original: " & d
    End If
End Function

Public Sub ValidarIndicesRequeridosComparativo(ByVal dictCod As Object, ByVal dictIndicePorClave As Object, ByVal anioBase As Long, ByVal anioDestino As Long, ByVal mesCierre As Long)
    Dim cacheDetalles As Object
    Dim indicesRequeridos As Object
    Dim clave As Variant
    Dim tipoIndice As String
    Dim k As Variant

    Set cacheDetalles = CreateObject("Scripting.Dictionary")
    Set indicesRequeridos = CreateObject("Scripting.Dictionary")

    For Each clave In dictCod.keys
        If Not dictIndicePorClave.Exists(CStr(clave)) Then
            Err.Raise vbObjectError + 1990, "ValidarIndicesRequeridosComparativo", _
                "La llave " & CStr(clave) & " está incluida en informe pero no tiene Indice informado en codiguera."
        End If

        tipoIndice = UCase$(Trim$(TextoSeguro(dictIndicePorClave(CStr(clave)))))
        If Len(tipoIndice) = 0 Then
            Err.Raise vbObjectError + 1990, "ValidarIndicesRequeridosComparativo", _
                "La llave " & CStr(clave) & " está incluida en informe pero tiene Indice vacío en codiguera."
        End If

        If tipoIndice = "IPC GRAL" Or tipoIndice = "IPC GENERAL" Then tipoIndice = "IPC"
        If tipoIndice = "IMSN M B08" Then tipoIndice = "IMSN"

        If tipoIndice <> "IPC" And tipoIndice <> "IMSN" Then
            Err.Raise vbObjectError + 1995, "ValidarIndicesRequeridosComparativo", _
                "Índice inválido para llave " & CStr(clave) & ": '" & TextoSeguro(dictIndicePorClave(CStr(clave))) & "'. Debe ser IPC o IMSN."
        End If

        If Not indicesRequeridos.Exists(tipoIndice) Then indicesRequeridos.Add tipoIndice, True
    Next clave

    For Each k In indicesRequeridos.keys
        ObtenerDetalleActualizacionIndice CStr(k), anioBase, anioDestino, mesCierre, cacheDetalles
    Next k
End Sub

Public Function ObtenerDetalleActualizacionIndice(ByVal tipoIndice As String, ByVal anioBase As Long, ByVal anioDestino As Long, ByVal mesCierre As Long, ByRef cacheDetalles As Object) As Variant
    Dim t As String, key As String, ruta As String, idxBase As Double, idxDestino As Double, ratio As Double, det(0 To 6) As Variant
    t = UCase$(Trim$(tipoIndice))
    If t = "IPC GRAL" Or t = "IPC GENERAL" Then t = "IPC"
    If t = "IMSN M B08" Then t = "IMSN"
    key = t & "|" & anioBase & "|" & anioDestino & "|" & mesCierre
    If cacheDetalles.Exists(key) Then ObtenerDetalleActualizacionIndice = cacheDetalles(key): Exit Function
    ruta = ResolverArchivoIndice(t)
    idxDestino = LeerValorIndice(ruta, anioDestino, mesCierre)
    idxBase = LeerValorIndice(ruta, anioBase, mesCierre)
    If idxBase = 0 Then Err.Raise vbObjectError + 1983, "ObtenerDetalleActualizacionIndice", "El índice base es 0 para " & t
    ratio = idxDestino / idxBase
    det(0) = t: det(1) = ruta: det(2) = ClavePeriodoIndice(anioBase, mesCierre): det(3) = idxBase
    det(4) = ClavePeriodoIndice(anioDestino, mesCierre): det(5) = idxDestino: det(6) = ratio
    cacheDetalles.Add key, det
    ObtenerDetalleActualizacionIndice = det
End Function

Public Function ObtenerFactorActualizacionIndice(ByVal tipoIndice As String, ByVal anioBase As Long, ByVal anioDestino As Long, ByVal mesCierre As Long, ByRef cacheFactores As Object) As Double
    Dim det As Variant
    det = ObtenerDetalleActualizacionIndice(tipoIndice, anioBase, anioDestino, mesCierre, cacheFactores)
    ObtenerFactorActualizacionIndice = CDbl(det(6))
End Function

Public Sub ConstruirDictComparativoActualDesdeDictAgg(ByVal dictAgg As Object, ByVal mesCierre As Long, ByRef dictCompActual As Object)
    Dim k As Variant, p() As String, keyComp As String, m As Long
    For Each k In dictAgg.keys
        p = Split(CStr(k), "|")
        If UBound(p) >= 4 Then
            m = CLng(p(4))
            If m <= mesCierre Then
                keyComp = p(0) & "|" & p(1) & "|" & p(2) & "|" & p(3)
                If Not dictCompActual.Exists(keyComp) Then dictCompActual.Add keyComp, 0#
                dictCompActual(keyComp) = dictCompActual(keyComp) + CDbl(dictAgg(k))
            End If
        End If
    Next k
End Sub

Public Sub LeerEjecucionesComparativoYAcumular(ByVal ws As Worksheet, ByVal anioBase As Long, ByVal anioDestino As Long, ByVal mesCierre As Long, ByVal dictCod As Object, ByVal dictIndicePorClave As Object, ByRef dictCompAnteriorActualizado As Object, ByRef diag As Object, Optional ByRef dictControlCompAnteriorPorClave As Object = Nothing)
    Const TAMANIO_BLOQUE As Long = 25000

    Dim arrHeader As Variant, arr As Variant, headers As Object, i As Long, fechaValor As Date, clave As String, info As Variant
    Dim keyAgg As String, importeMN As Double, tipoIndice As String, factor As Double
    Dim cacheFactores As Object, det As Variant
    Dim ctlComp As Variant
    Dim importeOriginalMN As Double
    Dim ultimaFila As Long, ultimaCol As Long
    Dim filaInicio As Long, filaFin As Long
    Dim colFecha As Long, colFinac As Long, colDerF As Long, colPG As Long, colSpg As Long, colProy As Long
    Dim colRubro As Long, colRAux As Long, colUE As Long, colDep As Long, colObra As Long, colDerObra As Long
    Dim colServ As Long, colSNIP As Long, colImporte As Long

    Set cacheFactores = CreateObject("Scripting.Dictionary")

    ultimaFila = UltimaFilaConDatos(ws)
    ultimaCol = UltimaColConDatos(ws)
    diag("ejec_comparativo_ultima_fila") = ultimaFila
    diag("ejec_comparativo_ultima_columna") = ultimaCol

    arrHeader = ws.Range(ws.Cells(1, 1), ws.Cells(1, ultimaCol)).Value2
    Set headers = MapearEncabezados(arrHeader)

    colFecha = ObtenerColumna(headers, Array("fecha valor"))
    colFinac = ObtenerColumna(headers, Array("finac código numérico"))
    colDerF = ObtenerColumna(headers, Array("der-f código numérico"))
    colPG = ObtenerColumna(headers, Array("pg código numérico"))
    colSpg = ObtenerColumna(headers, Array("spg código numérico"))
    colProy = ObtenerColumna(headers, Array("proyecto", "proy", "proyecto código numérico", "proy código numérico"))
    colRubro = ObtenerColumna(headers, Array("rubro código numérico"))
    colRAux = ObtenerColumna(headers, Array("r. aux código numérico"))
    colUE = ObtenerColumna(headers, Array("ue código numérico"))
    colDep = ObtenerColumna(headers, Array("dep código numérico"))
    colObra = ObtenerColumna(headers, Array("obra código numérico"))
    colDerObra = ObtenerColumna(headers, Array("der. obra código numérico"))
    colServ = ObtenerColumna(headers, Array("serv código numérico"))
    colSNIP = ObtenerColumna(headers, Array("snip código numérico", "sniip código numérico", "snip", "sniip"))
    colImporte = ObtenerColumna(headers, Array("importe moneda nacional"))

    For filaInicio = 2 To ultimaFila Step TAMANIO_BLOQUE
        filaFin = filaInicio + TAMANIO_BLOQUE - 1
        If filaFin > ultimaFila Then filaFin = ultimaFila

        arr = ws.Range(ws.Cells(filaInicio, 1), ws.Cells(filaFin, ultimaCol)).Value2
        For i = 1 To UBound(arr, 1)
            If TryObtenerFechaValorSeguro(arr(i, colFecha), fechaValor) Then
                If Year(fechaValor) = anioBase And Month(fechaValor) <= mesCierre Then
                    clave = ConstruirClaveLlavePresupuestalCodiguera(arr(i, colFinac), arr(i, colDerF), arr(i, colPG), arr(i, colSpg), arr(i, colProy), arr(i, colRubro), arr(i, colRAux), arr(i, colUE), arr(i, colDep), arr(i, colObra), arr(i, colDerObra), arr(i, colServ), arr(i, colSNIP))
                    If dictCod.Exists(clave) Then
                        If Not dictIndicePorClave.Exists(clave) Then
                            Err.Raise vbObjectError + 1990, "LeerEjecucionesComparativoYAcumular", "La llave " & clave & " está incluida en informe pero no tiene Indice informado en codiguera."
                        End If
                        tipoIndice = Trim$(TextoSeguro(dictIndicePorClave(clave)))
                        If Len(tipoIndice) = 0 Then
                            Err.Raise vbObjectError + 1990, "LeerEjecucionesComparativoYAcumular", "La llave " & clave & " está incluida en informe pero tiene Indice vacío en codiguera."
                        End If
                        det = ObtenerDetalleActualizacionIndice(tipoIndice, anioBase, anioDestino, mesCierre, cacheFactores)
                        factor = CDbl(det(6))
                        info = dictCod(clave)
                        keyAgg = CStr(info(0)) & "|" & CStr(info(1)) & "|" & CStr(info(2)) & "|" & CStr(info(3))
                        importeOriginalMN = CDbl(0 + arr(i, colImporte))
                        importeMN = importeOriginalMN * factor
                        If Not dictCompAnteriorActualizado.Exists(keyAgg) Then dictCompAnteriorActualizado.Add keyAgg, 0#
                        dictCompAnteriorActualizado(keyAgg) = dictCompAnteriorActualizado(keyAgg) + importeMN
                        If Not dictControlCompAnteriorPorClave Is Nothing Then
                            If Not dictControlCompAnteriorPorClave.Exists(clave) Then dictControlCompAnteriorPorClave.Add clave, Array(0#, 0, CStr(info(0)), CStr(info(1)), CStr(info(2)), CStr(info(3)), det(0), det(1), det(2), det(3), det(4), det(5), det(6))
                            ctlComp = dictControlCompAnteriorPorClave(clave)
                            ctlComp(0) = CDbl(ctlComp(0)) + importeOriginalMN
                            ctlComp(1) = CLng(ctlComp(1)) + 1
                            dictControlCompAnteriorPorClave(clave) = ctlComp
                        End If
                    End If
                End If
            End If
        Next i
        Erase arr
        DoEvents
    Next filaInicio
End Sub

Public Sub ConstruirBaseEjecComparada(ByVal ws As Worksheet, ByVal dictCompActual As Object, ByVal dictCompAnteriorActualizado As Object, ByVal anioActual As Long, ByVal anioComparativo As Long)
    Dim d As Object, k As Variant, f As Long, p() As String, vA As Double, vE As Double, factor As Double
    Set d = CreateObject("Scripting.Dictionary")
    ws.Cells.Clear
    ws.Range("A1:G1").Value2 = Array("Clasificación", "Tipo", "concepto", "Ejecutado " & anioActual & ".", "Ejecutado " & anioComparativo & " a valores " & anioActual & ".", "Variación.", "Financiamiento")
    For Each k In dictCompActual.keys: d(k) = True: Next k
    For Each k In dictCompAnteriorActualizado.keys: d(k) = True: Next k
    factor = FactorEscalaImporte()
    f = 2
    For Each k In d.keys
        p = Split(CStr(k), "|")
        vA = 0#: vE = 0#
        If dictCompActual.Exists(k) Then vA = CDbl(dictCompActual(k))
        If dictCompAnteriorActualizado.Exists(k) Then vE = CDbl(dictCompAnteriorActualizado(k))
        ws.Cells(f, 1).value = p(1): ws.Cells(f, 2).value = p(2): ws.Cells(f, 3).value = p(3)
        ws.Cells(f, 4).value = vA / factor
        ws.Cells(f, 5).value = vE / factor
        If vE <> 0 Then ws.Cells(f, 6).value = (vA - vE) / vE
        ws.Cells(f, 7).value = p(0)
        f = f + 1
    Next k
End Sub

Public Sub ValidarAsignadosComparativoContraCodiguera( _
    ByVal ws As Worksheet, _
    ByVal dictCod As Object, _
    ByVal dictLlavesCodiguera As Object, _
    ByVal dictIndicePorClave As Object, _
    ByRef diag As Object, _
    ByVal wbCodiguera As Workbook, _
    ByVal anioFiltro As Long, _
    ByVal archivoAsignados As String)

    On Error GoTo EH

    Dim arr As Variant
    Dim headers As Object
    Dim i As Long
    Dim clave As String
    Dim idx As String
    Dim colAnio As Long
    Dim anioFila As Long
    Dim filaActual As Long
    Dim claveActual As String

    If ws Is Nothing Then
        Err.Raise vbObjectError + 1991, "ValidarAsignadosComparativoContraCodiguera", "La hoja de asignados comparativo es Nothing."
    End If

    arr = ws.Range(ws.Cells(1, 1), ws.Cells(UltimaFilaConDatos(ws), UltimaColConDatos(ws))).Value2
    Set headers = MapearEncabezados(arr)

    ValidarColumnasAsignados headers

    colAnio = ObtenerColumnaOpcional(headers, Array("año", "anio", "ejercicio", "ej"))

    For i = 2 To UBound(arr, 1)
        filaActual = i
        claveActual = ""

        If colAnio > 0 And anioFiltro > 0 Then
            If TryLongSeguro(arr(i, colAnio), anioFila) Then
                If anioFila <> anioFiltro Then GoTo SiguienteFila
            End If
        End If

        clave = ConstruirClaveLlavePresupuestalCodiguera( _
            arr(i, ObtenerColumna(headers, Array("finac"))), _
            arr(i, ObtenerColumna(headers, Array("der-f"))), _
            arr(i, ObtenerColumna(headers, Array("pg"))), _
            arr(i, ObtenerColumna(headers, Array("spg"))), _
            arr(i, ObtenerColumna(headers, Array("proy"))), _
            arr(i, ObtenerColumna(headers, Array("rubro"))), _
            arr(i, ObtenerColumna(headers, Array("r. aux"))), _
            arr(i, ObtenerColumna(headers, Array("ue"))), _
            arr(i, ObtenerColumna(headers, Array("dep"))), _
            arr(i, ObtenerColumna(headers, Array("obra"))), _
            arr(i, ObtenerColumna(headers, Array("der. obra"))), _
            arr(i, ObtenerColumna(headers, Array("serv"))), _
            arr(i, ObtenerColumna(headers, Array("sniip"))))

        claveActual = clave

        If Len(clave) = 0 Then GoTo SiguienteFila

        If Not dictLlavesCodiguera.Exists(clave) Then

            RegistrarYAgregarLlaveAsignadoFaltante _
                wbCodiguera, _
                diag, _
                "comparativo_asignados_faltantes", _
                "Asignados comparativo", _
                clave, _
                arr, _
                headers, _
                i, _
                archivoAsignados

            If Not dictLlavesCodiguera.Exists(clave) Then dictLlavesCodiguera.Add clave, True

        ElseIf Not dictCod.Exists(clave) Then
            GoTo SiguienteFila
        Else

            If Not dictIndicePorClave.Exists(clave) Then
                Err.Raise vbObjectError + 1994, "ValidarAsignadosComparativoContraCodiguera", _
                    "La llave " & clave & " está incluida en informe pero no tiene Indice informado en codiguera."
            End If

            idx = UCase$(Trim$(TextoSeguro(dictIndicePorClave(clave))))

            If Len(idx) = 0 Then
                Err.Raise vbObjectError + 1994, "ValidarAsignadosComparativoContraCodiguera", _
                    "La llave " & clave & " está incluida en informe pero tiene Indice vacío en codiguera."
            End If

            If idx = "IPC GRAL" Or idx = "IPC GENERAL" Then idx = "IPC"
            If idx = "IMSN M B08" Then idx = "IMSN"

            If idx <> "IPC" And idx <> "IMSN" Then
                Err.Raise vbObjectError + 1995, "ValidarAsignadosComparativoContraCodiguera", _
                    "Índice inválido para llave " & clave & ": '" & TextoSeguro(dictIndicePorClave(clave)) & "'. Archivo: " & archivoAsignados
            End If

        End If

SiguienteFila:
    Next i

    Exit Sub

EH:
    Dim detalle As String
    Dim nombreHoja As String

    If ws Is Nothing Then
        nombreHoja = "(Nothing)"
    Else
        nombreHoja = ws.name
    End If

    detalle = "Error validando asignados comparativo." & vbCrLf
    detalle = detalle & "Archivo: " & archivoAsignados & vbCrLf
    detalle = detalle & "Hoja: " & nombreHoja & vbCrLf
    detalle = detalle & "Fila origen: " & CStr(filaActual) & vbCrLf
    detalle = detalle & "Clave calculada: " & claveActual & vbCrLf
    detalle = detalle & "Detalle original: " & Err.Description

    Err.Raise Err.Number, "ValidarAsignadosComparativoContraCodiguera", detalle
End Sub


