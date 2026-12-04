Attribute VB_Name = "modReporteGG_Pesado"
Option Explicit
Private Const NOMBRE_HOJA_BASE_EJEC As String = "Base_Detalle_Ejecuciones"
Private Const NOMBRE_HOJA_BASE_ASIG As String = "Base_Detalle_Asignados"
Private Const NOMBRE_HOJA_BASE_TD As String = "Base_TD_Ejec_Asig"
Private Const NOMBRE_HOJA_BASE_COMP As String = "Base_Comparativo_Detalle"
Private Const NOMBRE_HOJA_BASE_EJEC_AGR As String = "Base_TD_Ejecucion_Agrupada"
Private Const NOMBRE_HOJA_BASE_EJEC_ASIG_AGR As String = "Base_TD_Ejec_Asig_Agrupada"
Private Const NOMBRE_HOJA_BASE_COMP_AGR As String = "Base_TD_Comparativo_Agrupada"
Private Const NOMBRE_HOJA_TD_EJEC As String = "TD_Ejecucion_Detalle"
Private Const NOMBRE_HOJA_TD_COMBINADA As String = "TD_Ejec_Asig_Detalle"
Private Const NOMBRE_HOJA_TD_COMP As String = "TD_Comparativo_Anual"
Private Const NOMBRE_HOJA_RESUMEN_CONTROL As String = "Resumen_Control"
Private Const NOMBRE_HOJA_CONTROL_NO_INCLUIDAS As String = "Control_No_Incluidas"
Private Const NOMBRE_TABLA_BASE_EJEC As String = "tblBaseDetalleEjecGG"
Private Const NOMBRE_TABLA_BASE_ASIG As String = "tblBaseDetalleAsigGG"
Private Const NOMBRE_TABLA_BASE_TD As String = "tblBaseTDEjecAsigGG"
Private Const NOMBRE_TABLA_BASE_COMP As String = "tblBaseComparativoDetalleGG"
Private Const NOMBRE_TABLA_BASE_EJEC_AGR As String = "tblBaseTDEjecucionAgrupadaGG"
Private Const NOMBRE_TABLA_BASE_EJEC_ASIG_AGR As String = "tblBaseTDEjecAsigAgrupadaGG"
Private Const NOMBRE_TABLA_BASE_COMP_AGR As String = "tblBaseTDComparativoAgrupadaGG"
Private Const GENERAR_AUDITORIA_COMPLETA_CON_COLUMNAS_ORIGINALES As Boolean = False
Private Const GENERAR_BASE_COMPARATIVO_DETALLE As Boolean = True
Private Const MAX_FILAS_CONTROL_NO_INCLUIDAS As Long = 50000
Private Const MAX_FILAS_COMPARATIVO_DETALLE_SEGURIDAD As Long = 900000
Private Const TAMANO_BLOQUE_COMPARATIVO_DETALLE As Long = 1000
Private Const TAMANO_BLOQUE_DETALLE As Long = 5000
Private Const NOMBRE_TABLA_CONTROL_NO_INCLUIDAS As String = "tblControlNoIncluidasGG"
Private Const ORIGEN_EJECUCION As String = "Ejecución"
Private Const ORIGEN_ASIGNADO As String = "Asignado"
Private Const ORIGEN_COMPARATIVO_ANTERIOR As String = "Comparativo anterior"
Private Const MES_ASIGNADO_ANUAL As String = "Asignado anual"
Private Const MOTIVO_LLAVE_NO_ENCONTRADA As String = "LLAVE NO ENCONTRADA EN CODIGUERA"
Private Const MOTIVO_NO_INCLUIDA As String = "INCLUIR_EN_INFORME <> SI"
Private Const IDX_FINANCIAMIENTO As Long = 0
Private Const IDX_NIVEL1 As Long = 1
Private Const IDX_NIVEL2 As Long = 2
Private Const IDX_NIVEL3 As Long = 3
Private Const IDX_INCLUIR As Long = 4
Private Const IDX_INDICE As Long = 5
Private gEtapaComparativoDetalle As String
Private gFilasComparativoDetalleEscritas As Long
Private gOperacionComparativoDetalle As String

Public Sub Generar_TD_Detallada_GG_Desde_Panel()
    On Error GoTo EH
    Dim procedimiento As String
    Dim etapaActual As String
    Dim wsPanel As Worksheet
    Dim anio As Long
    Dim anioComparativo As Long
    Dim mesTxt As String
    Dim mesCierre As Long
    Dim archivoEjec As String
    Dim archivoCod As String
    Dim archivoAsignados As String
    Dim archivoEjecComparativo As String
    Dim carpetaEjecActual As String
    Dim carpetaAsignadosActual As String
    Dim carpetaEjecComparativo As String
    Dim wbE As Workbook
    Dim wbA As Workbook
    Dim wbC As Workbook
    Dim wbEComp As Workbook
    Dim wbAComp As Workbook
    Dim wbOut As Workbook
    Dim wsE As Worksheet
    Dim wsA As Worksheet
    Dim wsC As Worksheet
    Dim wsEComp As Worksheet
    Dim wsBaseEjec As Worksheet
    Dim wsBaseAsig As Worksheet
    Dim wsBaseTD As Worksheet
    Dim wsBaseComp As Worksheet
    Dim wsBaseEjecAgr As Worksheet
    Dim wsBaseEjecAsigAgr As Worksheet
    Dim wsBaseCompAgr As Worksheet
    Dim wsControlNoIncluidas As Worksheet
    Dim dictCodDetalle As Object
    Dim dictIndicePorClave As Object
    Dim resumen As Object
    Dim filasExcluidas As Collection
    Dim cacheDetallesIndice As Object
    Dim dictAggEjec As Object
    Dim dictAggEjecAsig As Object
    Dim dictAggComp As Object
    Dim filaEjec As Long
    Dim filaAsig As Long
    Dim filaTD As Long
    Dim filaComp As Long
    Dim filasBaseCompEstimadas As Long
    Dim filasBaseCompActualEstimadas As Long
    Dim filasBaseCompAnteriorEstimadas As Long
    Dim rutaFinal As String
    Dim errNum As Long
    Dim errDesc As String
    Dim errSource As String
    Dim errLine As Long
    Dim msg As String
    procedimiento = "Generar_TD_Detallada_GG_Desde_Panel"
    Debug.Print "Inicio Generar_TD_Detallada_GG_Desde_Panel: " & Now
    On Error Resume Next
    If Len(ThisWorkbook.path) > 0 Then ChDir ThisWorkbook.path
    On Error GoTo EH
    etapaActual = "leyendo parámetros del panel"
    Set wsPanel = ObtenerHojaPanelReportes()
    etapaActual = "validando año"
    If Not IsNumeric(wsPanel.Range("B3").value) Then
        Err.Raise vbObjectError + 5100, procedimiento, "Año inválido en Panel Reportes!B3. Valor: '" & CStr(wsPanel.Range("B3").value) & "'."
    End If
    anio = CLng(wsPanel.Range("B3").value)
    If anio < 2000 Or anio > 2100 Then
        Err.Raise vbObjectError + 5101, procedimiento, "Año fuera de rango esperado en Panel Reportes!B3: " & anio
    End If
    anioComparativo = anio - 1
    etapaActual = "validando mes de cierre"
    mesTxt = CStr(wsPanel.Range("B4").value)
    mesCierre = MesTextoANumero(mesTxt)
    If mesCierre < 1 Or mesCierre > 12 Then
        Err.Raise vbObjectError + 5102, procedimiento, "Mes inválido en Panel Reportes!B4. Use: Enero..Diciembre (Setiembre). Valor: '" & mesTxt & "'."
    End If
    etapaActual = "inicializando estructuras de trabajo"
    Set dictCodDetalle = CreateObject("Scripting.Dictionary")
    Set dictIndicePorClave = CreateObject("Scripting.Dictionary")
    Set resumen = CrearResumenDetallado()
    Set filasExcluidas = New Collection
    Set cacheDetallesIndice = CreateObject("Scripting.Dictionary")
    Set dictAggEjec = CreateObject("Scripting.Dictionary")
    Set dictAggEjecAsig = CreateObject("Scripting.Dictionary")
    Set dictAggComp = CreateObject("Scripting.Dictionary")
    gEtapaComparativoDetalle = ""
    gFilasComparativoDetalleEscritas = 0
    gOperacionComparativoDetalle = ""
    ResetSourceCache
    etapaActual = "resolviendo archivo de ejecuciones actual"
    carpetaEjecActual = RutaCarpetaEjecucionesAnioActiva(anio)
    If Len(Dir(carpetaEjecActual, vbDirectory)) = 0 Then
        Err.Raise vbObjectError + 5103, procedimiento, "No existe la carpeta de ejecuciones del año " & anio & ": " & carpetaEjecActual
    End If
    archivoEjec = LatestExcelByCreation(carpetaEjecActual)
    If Len(archivoEjec) = 0 Then
        Err.Raise vbObjectError + 5104, procedimiento, "No se encontró archivo de ejecuciones del año " & anio & " en: " & carpetaEjecActual
    End If
    etapaActual = "resolviendo archivo de asignados actual"
    carpetaAsignadosActual = RutaCarpetaAsignadosGastosAnioActiva(anio)
    If Len(Dir(carpetaAsignadosActual, vbDirectory)) = 0 Then
        Err.Raise vbObjectError + 5105, procedimiento, "No existe la carpeta de asignados del año " & anio & ": " & carpetaAsignadosActual
    End If
    archivoAsignados = LatestExcelByCreation(carpetaAsignadosActual)
    If Len(archivoAsignados) = 0 Then
        Err.Raise vbObjectError + 5106, procedimiento, "No se encontró archivo de asignados del año " & anio & " en: " & carpetaAsignadosActual
    End If
    etapaActual = "resolviendo archivo de ejecuciones comparativo"
    carpetaEjecComparativo = RutaCarpetaEjecucionesAnioActiva(anioComparativo)
    If Len(Dir(carpetaEjecComparativo, vbDirectory)) = 0 Then
        Err.Raise vbObjectError + 5107, procedimiento, "No existe la carpeta de ejecuciones del año comparativo " & anioComparativo & ": " & carpetaEjecComparativo
    End If
    archivoEjecComparativo = LatestExcelByCreation(carpetaEjecComparativo)
    If Len(archivoEjecComparativo) = 0 Then
        Err.Raise vbObjectError + 5108, procedimiento, "No se encontró archivo de ejecuciones del año comparativo " & anioComparativo & " en: " & carpetaEjecComparativo
    End If
    etapaActual = "resolviendo archivo de codiguera"
    archivoCod = ResolverArchivoCodiguera(RutaCodigueraActiva())
    If Len(archivoCod) = 0 Then
        Err.Raise vbObjectError + 5109, procedimiento, "No se encontró archivo de codiguera en: " & RutaCodigueraActiva()
    End If
    etapaActual = "abriendo codiguera"
    Set wbC = Workbooks.Open(fileName:=archivoCod, readOnly:=True, UpdateLinks:=False)
    Set wsC = ObtenerHojaCodiguera(wbC)
    etapaActual = "cargando codiguera detallada"
    LeerCodigueraDetalleDetallada wsC, dictCodDetalle
    LeerCodigueraIndices wsC, dictIndicePorClave
    CerrarWorkbookSeguro wbC, False
    Set wbC = Nothing
    etapaActual = "creando workbook detallado"
    Set wbOut = Workbooks.Add(xlWBATWorksheet)
    Set wsBaseEjec = wbOut.Worksheets(1)
    wsBaseEjec.name = NOMBRE_HOJA_BASE_EJEC
    Set wsBaseAsig = CrearHojaLimpiaDetallada(wbOut, NOMBRE_HOJA_BASE_ASIG)
    Set wsBaseTD = CrearHojaLimpiaDetallada(wbOut, NOMBRE_HOJA_BASE_TD)
    Set wsBaseComp = CrearHojaLimpiaDetallada(wbOut, NOMBRE_HOJA_BASE_COMP)
    Set wsBaseEjecAgr = CrearHojaLimpiaDetallada(wbOut, NOMBRE_HOJA_BASE_EJEC_AGR)
    Set wsBaseEjecAsigAgr = CrearHojaLimpiaDetallada(wbOut, NOMBRE_HOJA_BASE_EJEC_ASIG_AGR)
    Set wsBaseCompAgr = CrearHojaLimpiaDetallada(wbOut, NOMBRE_HOJA_BASE_COMP_AGR)
    Set wsControlNoIncluidas = CrearHojaLimpiaDetallada(wbOut, NOMBRE_HOJA_CONTROL_NO_INCLUIDAS)
    etapaActual = "preparando encabezados"
    If GENERAR_AUDITORIA_COMPLETA_CON_COLUMNAS_ORIGINALES Then
        etapaActual = "abriendo fuentes para encabezados de auditoría"
        Set wbE = Workbooks.Open(fileName:=archivoEjec, readOnly:=True, UpdateLinks:=False)
        Set wbA = Workbooks.Open(fileName:=archivoAsignados, readOnly:=True, UpdateLinks:=False)
        Set wsE = ObtenerHojaEjecuciones(wbE)
        Set wsA = ObtenerHojaAsignados(wbA)
        PrepararHojaDetalleConOriginales wsBaseEjec, wsE, EncabezadosBaseTDDetallada(), "Ejec_"
        PrepararHojaDetalleConOriginales wsBaseAsig, wsA, EncabezadosBaseTDDetallada(), "Asig_"
    Else
        EscribirEncabezados wsBaseEjec, EncabezadosBaseTDDetallada()
        EscribirEncabezados wsBaseAsig, EncabezadosBaseTDDetallada()
    End If
    EscribirEncabezados wsBaseTD, EncabezadosBaseTDDetallada()
    EscribirEncabezados wsBaseComp, EncabezadosBaseComparativoDetallada()
    PrepararHojaBaseComparativoDetalleLiviana wsBaseComp
    EscribirEncabezados wsBaseEjecAgr, EncabezadosBaseEjecucionAgrupada()
    EscribirEncabezados wsBaseEjecAsigAgr, EncabezadosBaseEjecAsigAgrupada()
    EscribirEncabezados wsBaseCompAgr, EncabezadosBaseComparativoAgrupada()
    EscribirEncabezados wsControlNoIncluidas, EncabezadosControlNoIncluidas()
    filaEjec = 2
    filaAsig = 2
    filaTD = 2
    filaComp = 2
    etapaActual = "abriendo ejecuciones actuales"
    If wbE Is Nothing Then
        Set wbE = Workbooks.Open(fileName:=archivoEjec, readOnly:=True, UpdateLinks:=False)
        Set wsE = ObtenerHojaEjecuciones(wbE)
    End If
    etapaActual = "estimando filas Base_Comparativo_Detalle"
    filasBaseCompActualEstimadas = EstimarFilasComparativoDesdeEjecuciones(wsE, anio, mesCierre)
    Set wbEComp = Workbooks.Open(fileName:=archivoEjecComparativo, readOnly:=True, UpdateLinks:=False)
    Set wsEComp = ObtenerHojaEjecuciones(wbEComp)
    filasBaseCompAnteriorEstimadas = EstimarFilasComparativoDesdeEjecuciones(wsEComp, anioComparativo, mesCierre)
    CerrarWorkbookSeguro wbEComp, False
    Set wbEComp = Nothing
    filasBaseCompEstimadas = filasBaseCompActualEstimadas + filasBaseCompAnteriorEstimadas
    ValidarLimiteFilasComparativoDetalle filasBaseCompEstimadas, "estimación previa"
    etapaActual = "construyendo bases de ejecuciones actuales"
    AgregarFilasEjecucionDetallada wsBaseEjec, wsBaseTD, wsBaseComp, filaEjec, filaTD, filaComp, wsE, dictCodDetalle, anio, mesCierre, archivoEjec, resumen, filasExcluidas, dictAggEjec, dictAggEjecAsig, dictAggComp
    CerrarWorkbookSeguro wbE, False
    Set wbE = Nothing
    etapaActual = "abriendo asignados actuales"
    If wbA Is Nothing Then
        Set wbA = Workbooks.Open(fileName:=archivoAsignados, readOnly:=True, UpdateLinks:=False)
        Set wsA = ObtenerHojaAsignados(wbA)
    End If
    etapaActual = "construyendo base de asignados actual"
    AgregarFilasAsignadoDetallada wsBaseAsig, wsBaseTD, filaAsig, filaTD, wsA, dictCodDetalle, anio, archivoAsignados, resumen, filasExcluidas, dictAggEjecAsig
    CerrarWorkbookSeguro wbA, False
    Set wbA = Nothing
    etapaActual = "abriendo ejecuciones comparativas"
    Set wbEComp = Workbooks.Open(fileName:=archivoEjecComparativo, readOnly:=True, UpdateLinks:=False)
    Set wsEComp = ObtenerHojaEjecuciones(wbEComp)
    etapaActual = "construyendo base comparativa anual"
    Debug.Print "Comparativo anual GG | Antes | Base detalle completa=" & IIf(GENERAR_BASE_COMPARATIVO_DETALLE, "SI", "NO") & " | Claves agrupadas=" & dictAggComp.count
    AgregarFilasComparativoAnteriorDetallada wsBaseComp, filaComp, wsEComp, dictCodDetalle, dictIndicePorClave, anioComparativo, anio, mesCierre, archivoEjecComparativo, resumen, filasExcluidas, cacheDetallesIndice, dictAggComp
    Debug.Print "Comparativo anual GG | Después | Filas leídas=" & CLng(resumen("comp_ant_leidas")) & " | Incluidas=" & CLng(resumen("comp_ant_incluidas")) & " | Excluidas=" & CLng(resumen("comp_ant_no_incluidas")) & " | Claves agrupadas=" & dictAggComp.count & " | Base detalle completa=" & IIf(GENERAR_BASE_COMPARATIVO_DETALLE, "SI", "NO")
    CerrarWorkbookSeguro wbEComp, False
    Set wbEComp = Nothing
    gEtapaComparativoDetalle = "Base_Comparativo_Detalle completa"
    gOperacionComparativoDetalle = "datos escritos"
    etapaActual = "creando bases agregadas para TD"
    EscribirBaseEjecucionAgrupada wsBaseEjecAgr, dictAggEjec
    EscribirBaseEjecAsigAgrupada wsBaseEjecAsigAgr, dictAggEjecAsig
    EscribirBaseComparativoAgrupada wsBaseCompAgr, dictAggComp
    ValidarTotalesAgregados resumen, dictAggEjec, dictAggEjecAsig, dictAggComp
    ValidarBasesDetalladasContraResumen wsBaseEjec, wsBaseAsig, wsBaseTD, wsBaseComp, wsBaseCompAgr, resumen
    etapaActual = "validando límites de filas"
    ValidarLimiteFilasHoja wsBaseEjec, NOMBRE_HOJA_BASE_EJEC
    ValidarLimiteFilasHoja wsBaseAsig, NOMBRE_HOJA_BASE_ASIG
    ValidarLimiteFilasHoja wsBaseTD, NOMBRE_HOJA_BASE_TD
    ValidarLimiteFilasHoja wsBaseComp, NOMBRE_HOJA_BASE_COMP
    ValidarLimiteFilasHoja wsBaseEjecAgr, NOMBRE_HOJA_BASE_EJEC_AGR
    ValidarLimiteFilasHoja wsBaseEjecAsigAgr, NOMBRE_HOJA_BASE_EJEC_ASIG_AGR
    ValidarLimiteFilasHoja wsBaseCompAgr, NOMBRE_HOJA_BASE_COMP_AGR
    ValidarLimiteFilasHoja wsControlNoIncluidas, NOMBRE_HOJA_CONTROL_NO_INCLUIDAS
    etapaActual = "creando detalle de líneas excluidas"
    CrearDetalleNoIncluidas wsControlNoIncluidas, filasExcluidas
    etapaActual = "diagnosticando bases antes de tablas"
    DiagnosticarBaseDetallada wsBaseEjec, NOMBRE_HOJA_BASE_EJEC
    DiagnosticarBaseDetallada wsBaseAsig, NOMBRE_HOJA_BASE_ASIG
    DiagnosticarBaseDetallada wsBaseTD, NOMBRE_HOJA_BASE_TD
    DiagnosticarBaseDetallada wsBaseComp, NOMBRE_HOJA_BASE_COMP
    DiagnosticarBaseDetallada wsBaseEjecAgr, NOMBRE_HOJA_BASE_EJEC_AGR
    DiagnosticarBaseDetallada wsBaseEjecAsigAgr, NOMBRE_HOJA_BASE_EJEC_ASIG_AGR
    DiagnosticarBaseDetallada wsBaseCompAgr, NOMBRE_HOJA_BASE_COMP_AGR
    DiagnosticarBaseDetallada wsControlNoIncluidas, NOMBRE_HOJA_CONTROL_NO_INCLUIDAS
    etapaActual = "creando tablas de bases"
    CrearTablaEnHoja wsBaseEjec, NOMBRE_TABLA_BASE_EJEC, True
    CrearTablaEnHoja wsBaseAsig, NOMBRE_TABLA_BASE_ASIG, True
    CrearTablaEnHoja wsBaseTD, NOMBRE_TABLA_BASE_TD, True
    PrepararHojaBaseComparativoDetalleLiviana wsBaseComp
    CrearTablaEnHoja wsBaseEjecAgr, NOMBRE_TABLA_BASE_EJEC_AGR, True
    CrearTablaEnHoja wsBaseEjecAsigAgr, NOMBRE_TABLA_BASE_EJEC_ASIG_AGR, True
    CrearTablaEnHoja wsBaseCompAgr, NOMBRE_TABLA_BASE_COMP_AGR, True
    CrearTablaEnHoja wsControlNoIncluidas, NOMBRE_TABLA_CONTROL_NO_INCLUIDAS, False
    etapaActual = "creando tablas dinámicas detalladas"
    CrearTablasDinamicasDetalladas wbOut
    etapaActual = "creando Resumen_Control"
    CrearResumenControlDetallado wbOut, resumen, archivoEjec, archivoAsignados, archivoEjecComparativo, archivoCod, anio, mesCierre, rutaFinal, filasExcluidas.count, filasBaseCompEstimadas
    etapaActual = "guardando archivo detallado"
    rutaFinal = GuardarReporteDetalladoGG(wbOut, anio, mesCierre)
    wbOut.Worksheets(NOMBRE_HOJA_RESUMEN_CONTROL).Range("B8").value = rutaFinal
    wbOut.Save
    etapaActual = "cerrando archivo generado"
    CerrarWorkbookSeguro wbOut, False
    Set wbOut = Nothing
    etapaActual = "cerrando archivos auxiliares"
    CerrarWorkbookSeguro wbE, False
    Set wbE = Nothing
    CerrarWorkbookSeguro wbA, False
    Set wbA = Nothing
    CerrarWorkbookSeguro wbC, False
    Set wbC = Nothing
    CerrarWorkbookSeguro wbEComp, False
    Set wbEComp = Nothing
    If Not wbAComp Is Nothing Then CerrarWorkbookSeguro wbAComp, False
    Set wbAComp = Nothing
    MsgBox "Archivo detallado generado correctamente:" & vbCrLf & rutaFinal, vbInformation
    Debug.Print "Fin Generar_TD_Detallada_GG_Desde_Panel: " & Now & " | " & rutaFinal
    Exit Sub
EH:
    errNum = Err.Number
    errDesc = Err.Description
    errSource = Err.source
    errLine = Erl
    On Error Resume Next
    If Not wbOut Is Nothing Then CerrarWorkbookSeguro wbOut, False
    CerrarWorkbookSeguro wbE, False
    CerrarWorkbookSeguro wbA, False
    CerrarWorkbookSeguro wbC, False
    CerrarWorkbookSeguro wbEComp, False
    If Not wbAComp Is Nothing Then CerrarWorkbookSeguro wbAComp, False
    On Error GoTo 0
    msg = "Error al generar TD detallada GG." & vbCrLf & vbCrLf
    msg = msg & "Procedimiento: " & procedimiento & vbCrLf
    msg = msg & "Etapa: " & etapaActual & vbCrLf
    msg = msg & "Err.Number: " & errNum & vbCrLf
    msg = msg & "Err.Description: " & errDesc & vbCrLf
    msg = msg & "Err.Source: " & errSource & vbCrLf
    msg = msg & "Erl: " & errLine & vbCrLf
    msg = msg & "Año: " & anio & vbCrLf
    msg = msg & "Mes cierre: " & mesCierre & vbCrLf
    msg = msg & "Archivo ejecuciones actual: " & IIf(Len(archivoEjec) > 0, archivoEjec, "(no detectado)") & vbCrLf
    msg = msg & "Archivo asignados actual: " & IIf(Len(archivoAsignados) > 0, archivoAsignados, "(no detectado)") & vbCrLf
    msg = msg & "Archivo ejecuciones comparativo: " & IIf(Len(archivoEjecComparativo) > 0, archivoEjecComparativo, "(no detectado)") & vbCrLf
    msg = msg & "Archivo codiguera: " & IIf(Len(archivoCod) > 0, archivoCod, "(no detectado)") & vbCrLf
    msg = msg & "Carpeta ejecuciones actual: " & IIf(Len(carpetaEjecActual) > 0, carpetaEjecActual, "(no determinada)") & vbCrLf
    msg = msg & "Carpeta asignados actual: " & IIf(Len(carpetaAsignadosActual) > 0, carpetaAsignadosActual, "(no determinada)") & vbCrLf
    msg = msg & "Carpeta ejecuciones comparativo: " & IIf(Len(carpetaEjecComparativo) > 0, carpetaEjecComparativo, "(no determinada)") & vbCrLf
    msg = msg & "Salida: " & IIf(Len(rutaFinal) > 0, rutaFinal, RutaReportesGeneradosActiva()) & vbCrLf
    If errNum = 7 Or InStr(1, errDesc, "Memoria insuficiente", vbTextCompare) > 0 Then
        msg = msg & "Filas escritas en Base_Comparativo_Detalle: " & gFilasComparativoDetalleEscritas & vbCrLf
        msg = msg & "Etapa comparativo detalle: " & IIf(Len(gEtapaComparativoDetalle) > 0, gEtapaComparativoDetalle, "(no iniciada)") & vbCrLf
        msg = msg & "Operación comparativo detalle: " & IIf(Len(gOperacionComparativoDetalle) > 0, gOperacionComparativoDetalle, "(no disponible)") & vbCrLf
        msg = msg & "Sugerencia: reduzca el mes de cierre o ejecute el reporte en Excel 64 bits con más memoria disponible." & vbCrLf
    End If
    msg = msg & vbCrLf & DiagnosticoRutasActivas() & vbCrLf
    msg = msg & vbCrLf & "Workbooks abiertos:" & vbCrLf & DiagnosticoWorkbooksAbiertos()
    Debug.Print String(100, "-")
    Debug.Print msg
    Debug.Print String(100, "-")
    Application.Cursor = xlDefault
    Application.StatusBar = False
    DoEvents
    MsgBox msg, vbCritical
End Sub
Public Sub Generar_TD_Pesada_GG_Desde_Panel()
    Generar_TD_Detallada_GG_Desde_Panel
End Sub
Private Function CrearResumenDetallado() As Object
    Dim d As Object
    Set d = CreateObject("Scripting.Dictionary")
    d("total_ejecutado_incluido") = 0#
    d("total_asignado_incluido") = 0#
    d("total_comp_actual") = 0#
    d("total_comp_anterior_original") = 0#
    d("total_comp_anterior_actualizado") = 0#
    InicializarContadoresOrigen d, "ejec"
    InicializarContadoresOrigen d, "asig"
    InicializarContadoresOrigen d, "comp_ant"
    Set CrearResumenDetallado = d
End Function
Private Sub InicializarContadoresOrigen(ByVal d As Object, ByVal prefijo As String)
    d(prefijo & "_leidas") = 0&
    d(prefijo & "_incluidas") = 0&
    d(prefijo & "_no_incluidas") = 0&
    d(prefijo & "_llave_no_encontrada") = 0&
End Sub
Private Sub LeerCodigueraDetalleDetallada(ByVal ws As Worksheet, ByRef dictCodDetalle As Object)
    On Error GoTo EH
    Dim arr As Variant
    Dim headers As Object
    Dim i As Long
    Dim clave As String
    Dim info As Variant
    Dim colFinac As Long, colDerF As Long, colPG As Long, colSpg As Long, colProy As Long
    Dim colRubro As Long, colRAux As Long, colUE As Long, colDep As Long, colObra As Long, colDerObra As Long
    Dim colServ As Long, colSniip As Long, colTitular As Long, colN1 As Long, colN2 As Long, colN3 As Long
    Dim colIncluir As Long, colClaveTexto As Long, colIndice As Long
    arr = ws.Range(ws.Cells(1, 1), ws.Cells(UltimaFilaConDatos(ws), UltimaColConDatos(ws))).Value2
    Set headers = MapearEncabezados(arr)
    colFinac = ObtenerColumnaDetallada(headers, Array("finac", "finac código numérico"))
    colDerF = ObtenerColumnaDetallada(headers, Array("der-f", "der-f código numérico"))
    colPG = ObtenerColumnaDetallada(headers, Array("pg", "pg código numérico"))
    colSpg = ObtenerColumnaDetallada(headers, Array("spg", "spg código numérico"))
    colProy = ObtenerColumnaDetallada(headers, Array("proy", "proyecto", "proyecto código numérico", "proy código numérico"))
    colRubro = ObtenerColumnaDetallada(headers, Array("rubro", "rubro código numérico"))
    colRAux = ObtenerColumnaDetallada(headers, Array("r. aux", "r. aux código numérico"))
    colUE = ObtenerColumnaDetallada(headers, Array("ue", "ue código numérico"))
    colDep = ObtenerColumnaDetallada(headers, Array("dep", "dep código numérico"))
    colObra = ObtenerColumnaDetallada(headers, Array("obra", "obra código numérico"))
    colDerObra = ObtenerColumnaDetallada(headers, Array("der. obra", "der. obra código numérico"))
    colServ = ObtenerColumnaDetallada(headers, Array("serv", "serv código numérico"))
    colSniip = ObtenerColumnaDetallada(headers, Array("sniip", "snip", "sniip código numérico", "snip código numérico"))
    colTitular = ObtenerColumna(headers, Array("titular"))
    colN1 = ObtenerColumna(headers, Array("nivel_1"))
    colN2 = ObtenerColumna(headers, Array("nivel_2"))
    colN3 = ObtenerColumna(headers, Array("nivel_3"))
    colIncluir = ObtenerColumna(headers, Array("incluir_en_informe"))
    colClaveTexto = ObtenerColumnaDetallada(headers, Array("clave llave presupuestal"))
    colIndice = ObtenerColumnaDetallada(headers, Array("indice"))
    For i = 2 To UBound(arr, 1)
        If colFinac > 0 And colDerF > 0 And colPG > 0 And colSpg > 0 And colRubro > 0 And colRAux > 0 And colUE > 0 And colDep > 0 And colObra > 0 And colDerObra > 0 And colServ > 0 And colSniip > 0 Then
            clave = ConstruirClaveLlavePresupuestalCodiguera(ValorMatriz(arr, i, colFinac), ValorMatriz(arr, i, colDerF), ValorMatriz(arr, i, colPG), ValorMatriz(arr, i, colSpg), ValorMatriz(arr, i, colProy), ValorMatriz(arr, i, colRubro), ValorMatriz(arr, i, colRAux), ValorMatriz(arr, i, colUE), ValorMatriz(arr, i, colDep), ValorMatriz(arr, i, colObra), ValorMatriz(arr, i, colDerObra), ValorMatriz(arr, i, colServ), ValorMatriz(arr, i, colSniip))
        ElseIf colClaveTexto > 0 Then
            clave = NormalizarClaveTextoDetallada(arr(i, colClaveTexto))
        Else
            clave = ""
        End If
        If Len(clave) > 0 Then
            info = Array( _
                TextoSeguro(ValorMatriz(arr, i, colTitular)), _
                TextoSeguro(ValorMatriz(arr, i, colN1)), _
                TextoSeguro(ValorMatriz(arr, i, colN2)), _
                TextoSeguro(ValorMatriz(arr, i, colN3)), _
                NormalizarIncluirDetallado(ValorMatriz(arr, i, colIncluir)), _
                TextoSeguro(ValorMatriz(arr, i, colIndice)) _
            )
            dictCodDetalle(clave) = info
        End If
    Next i
    Exit Sub
EH:
    Err.Raise Err.Number, "LeerCodigueraDetalleDetallada", "Error leyendo codiguera completa: " & Err.Description
End Sub
Private Sub PrepararHojaDetalleConOriginales(ByVal ws As Worksheet, ByVal wsFuente As Worksheet, ByVal baseHeaders As Variant, ByVal prefijoOriginal As String)
    Dim arr As Variant
    Dim pref As Variant
    Dim allHeaders As Variant
    arr = wsFuente.Range(wsFuente.Cells(1, 1), wsFuente.Cells(UltimaFilaConDatos(wsFuente), UltimaColConDatos(wsFuente))).Value2
    pref = EncabezadosPrefijados(arr, prefijoOriginal)
    allHeaders = UnirEncabezados(baseHeaders, pref)
    EscribirEncabezados ws, allHeaders
End Sub
Private Sub AgregarFilasEjecucionDetallada(ByVal wsDetalle As Worksheet, ByVal wsTD As Worksheet, ByVal wsComp As Worksheet, ByRef filaDetalle As Long, ByRef filaTD As Long, ByRef filaComp As Long, ByVal wsE As Worksheet, ByVal dictCodDetalle As Object, ByVal anio As Long, ByVal mesCierre As Long, ByVal archivoOrigen As String, ByRef resumen As Object, ByRef filasExcluidas As Collection, ByRef dictAggEjec As Object, ByRef dictAggEjecAsig As Object, ByRef dictAggComp As Object)
    Const PROC As String = "AgregarFilasEjecucionDetallada"
    On Error GoTo EH

    Dim arr As Variant, headers As Object, i As Long, fechaValor As Date, importeMN As Double
    Dim clave As String, info As Variant, incluir As String, motivo As String, meses As Variant
    Dim cols As Variant, baseVals As Variant, compVals As Variant, colImporte As Long, colFechaValor As Long
    Dim bufferDetalle As Variant, bufferTD As Variant, bufferComp As Variant
    Dim filasBufferDetalle As Long, filasBufferTD As Long, filasBufferComp As Long
    Dim filaActual As Long, columnaActual As Variant, valorActual As Variant, claveActual As String, pasoInterno As String
    Dim hojaOrigenDiag As String

    pasoInterno = "inicializando lectura de ejecuciones"
    filaActual = 0
    columnaActual = ""
    valorActual = Empty
    claveActual = ""

    meses = MesesES()
    pasoInterno = "mapeando encabezados de ejecuciones"
    Set headers = MapearEncabezados(wsE.Range(wsE.Cells(1, 1), wsE.Cells(1, UltimaColConDatos(wsE))).Value2)
    cols = ColumnasLlaveEjecucion(headers)
    colImporte = ObtenerColumna(headers, Array("importe moneda nacional"))
    colFechaValor = ObtenerColumna(headers, Array("fecha valor"))

    pasoInterno = "leyendo matriz de ejecuciones"
    arr = LeerRangoFuenteRequerido(wsE, MaxColumnaRequerida(cols, colImporte, colFechaValor))
    InicializarBufferDetalle bufferDetalle, UBound(EncabezadosBaseTDDetallada()) + 1
    InicializarBufferDetalle bufferTD, UBound(EncabezadosBaseTDDetallada()) + 1
    If GENERAR_BASE_COMPARATIVO_DETALLE Then InicializarBufferDetalle bufferComp, UBound(EncabezadosBaseComparativoDetallada()) + 1, TAMANO_BLOQUE_COMPARATIVO_DETALLE

    For i = 2 To UBound(arr, 1)
        filaActual = i
        claveActual = ""
        clave = ""

        pasoInterno = "lectura de Fecha Valor"
        columnaActual = "Fecha Valor (col " & CStr(colFechaValor) & ")"
        valorActual = ValorMatriz(arr, i, colFechaValor)
        If Not TryObtenerFechaValorSeguro(valorActual, fechaValor) Then GoTo SiguienteFila
        If Year(fechaValor) <> anio Or Month(fechaValor) > mesCierre Then GoTo SiguienteFila

        pasoInterno = "acumulando contador de ejecuciones leídas"
        columnaActual = "resumen(ejec_leidas)"
        valorActual = resumen("ejec_leidas")
        resumen("ejec_leidas") = CLng(resumen("ejec_leidas")) + 1

        pasoInterno = "lectura de Importe Moneda Nacional"
        columnaActual = "Importe Moneda Nacional (col " & CStr(colImporte) & ")"
        valorActual = ValorMatriz(arr, i, colImporte)
        If Not TryDoubleSeguro(valorActual, importeMN) Then importeMN = 0#

        pasoInterno = "construcción de clave presupuestal"
        columnaActual = "Llave presupuestal"
        valorActual = ComponentesClaveParaDiagnostico(arr, i, cols)
        clave = ClaveDesdeFila(arr, i, cols)
        claveActual = clave

        pasoInterno = "búsqueda en codiguera"
        columnaActual = "Clave Llave presupuestal"
        valorActual = clave
        info = InfoCodigueraParaClave(dictCodDetalle, clave)
        incluir = TextoSeguro(info(IDX_INCLUIR))
        motivo = MotivoExclusion(dictCodDetalle, clave, incluir)
        If Len(motivo) > 0 Then
            pasoInterno = "registrando exclusión"
            columnaActual = "MotivoExclusion"
            valorActual = motivo
            RegistrarExclusion resumen, filasExcluidas, "ejec", ORIGEN_EJECUCION, archivoOrigen, wsE.name, i, anio, Month(fechaValor), meses(Month(fechaValor) - 1), clave, motivo, info, importeMN, importeMN, 0#
            GoTo SiguienteFila
        End If

        pasoInterno = "acumulación en diccionarios"
        columnaActual = "dictAggEjec/dictAggEjecAsig/dictAggComp"
        valorActual = importeMN
        AcumularEjecucionAgrupada dictAggEjec, info, Month(fechaValor), meses(Month(fechaValor) - 1), importeMN
        AcumularEjecAsigAgrupada dictAggEjecAsig, info, importeMN, 0#
        AcumularComparativoAgrupado dictAggComp, info, importeMN, 0#

        pasoInterno = "construcción de BaseValsTD"
        columnaActual = "BaseValsTD"
        valorActual = clave
        baseVals = BaseValsTD(ORIGEN_EJECUCION, archivoOrigen, wsE.name, i, anio, Month(fechaValor), meses(Month(fechaValor) - 1), fechaValor, clave, info, arr, i, cols, importeMN, 0#, importeMN)

        pasoInterno = "agregado a buffer de detalle"
        columnaActual = NOMBRE_HOJA_BASE_EJEC
        valorActual = clave
        AgregarFilaABuffer wsDetalle, bufferDetalle, filasBufferDetalle, filaDetalle, baseVals, NOMBRE_HOJA_BASE_EJEC

        pasoInterno = "agregado a buffer TD"
        columnaActual = NOMBRE_HOJA_BASE_TD
        valorActual = clave
        AgregarFilaABuffer wsTD, bufferTD, filasBufferTD, filaTD, baseVals, NOMBRE_HOJA_BASE_TD

        If GENERAR_BASE_COMPARATIVO_DETALLE Then
            pasoInterno = "construcción de BaseValsComparativo actual"
            columnaActual = "BaseValsComparativo"
            valorActual = clave
            compVals = BaseValsComparativo("ACTUAL", ORIGEN_EJECUCION, archivoOrigen, wsE.name, i, anio, anio, Month(fechaValor), meses(Month(fechaValor) - 1), fechaValor, clave, info, arr, i, cols, importeMN, "", "", "", "", "", "", 1#, importeMN, importeMN, 0#)

            pasoInterno = "agregado a buffer comparativo"
            columnaActual = NOMBRE_HOJA_BASE_COMP
            valorActual = clave
            gEtapaComparativoDetalle = "ACTUAL"
            gOperacionComparativoDetalle = "escribiendo datos"
            ValidarLimiteFilasComparativoDetalle filaComp - 1, "ACTUAL"
            AgregarFilaABuffer wsComp, bufferComp, filasBufferComp, filaComp, compVals, NOMBRE_HOJA_BASE_COMP
            gFilasComparativoDetalleEscritas = filaComp - 2
        End If

        pasoInterno = "actualizando resumen de incluidos"
        columnaActual = "resumen totales ejecución"
        valorActual = importeMN
        resumen("ejec_incluidas") = CLng(resumen("ejec_incluidas")) + 1
        resumen("total_ejecutado_incluido") = CDbl(resumen("total_ejecutado_incluido")) + importeMN
        resumen("total_comp_actual") = CDbl(resumen("total_comp_actual")) + importeMN
SiguienteFila:
    Next i

    pasoInterno = "volcando buffer de detalle"
    columnaActual = NOMBRE_HOJA_BASE_EJEC
    valorActual = filasBufferDetalle
    VolcarBufferDetalle wsDetalle, bufferDetalle, filasBufferDetalle, filaDetalle, NOMBRE_HOJA_BASE_EJEC

    pasoInterno = "volcando buffer TD"
    columnaActual = NOMBRE_HOJA_BASE_TD
    valorActual = filasBufferTD
    Debug.Print "ANTES VolcarBufferDetalle TD | FilasBufferTD=" & filasBufferTD & " | FilaTD=" & filaTD & " | IsArray(bufferTD)=" & IsArray(bufferTD)
    Call VolcarBufferDetalle(wsTD, bufferTD, filasBufferTD, filaTD, NOMBRE_HOJA_BASE_TD)
    Debug.Print "DESPUÉS VolcarBufferDetalle TD | FilaTD=" & filaTD
    Err.Clear
    pasoInterno = "post volcado TD - evaluando comparativo"
    columnaActual = ""
    valorActual = ""
    claveActual = ""

    pasoInterno = "post volcado TD - evaluando GENERAR_BASE_COMPARATIVO_DETALLE"
    Debug.Print pasoInterno & " | Err.Number=" & Err.Number
    If GENERAR_BASE_COMPARATIVO_DETALLE Then
        pasoInterno = "volcando buffer comparativo"
        Debug.Print pasoInterno & " | Err.Number=" & Err.Number
        columnaActual = NOMBRE_HOJA_BASE_COMP
        valorActual = filasBufferComp
        VolcarBufferDetalle wsComp, bufferComp, filasBufferComp, filaComp, NOMBRE_HOJA_BASE_COMP
    End If

    pasoInterno = "limpieza bufferDetalle"
    Debug.Print pasoInterno & " | Err.Number=" & Err.Number
    Call LiberarArrayVariantSeguro(bufferDetalle, "bufferDetalle ejecuciones")

    pasoInterno = "limpieza bufferTD"
    Debug.Print pasoInterno & " | Err.Number=" & Err.Number
    Call LiberarArrayVariantSeguro(bufferTD, "bufferTD ejecuciones")

    pasoInterno = "limpieza bufferComp"
    Debug.Print pasoInterno & " | Err.Number=" & Err.Number
    Call LiberarArrayVariantSeguro(bufferComp, "bufferComp ejecuciones")

    pasoInterno = "limpieza arr ejecuciones"
    Debug.Print pasoInterno & " | Err.Number=" & Err.Number
    Call LiberarArrayVariantSeguro(arr, "arr ejecuciones")

    pasoInterno = "liberando headers"
    Debug.Print pasoInterno & " | Err.Number=" & Err.Number
    Set headers = Nothing

    pasoInterno = "fin AgregarFilasEjecucionDetallada"
    Debug.Print pasoInterno & " | Err.Number=" & Err.Number
    Err.Clear
    Exit Sub

EH:
    Dim n As Long, d As String, src As String
    n = Err.Number
    d = Err.Description
    src = Err.source
    If wsE Is Nothing Then
        hojaOrigenDiag = "(no disponible)"
    Else
        hojaOrigenDiag = wsE.name
    End If
    Err.Raise vbObjectError + 5510, PROC, "Error en " & PROC & ". " & _
        "Paso interno: " & pasoInterno & ". " & _
        "Fila origen: " & IIf(filaActual > 0, CStr(filaActual), "(no disponible)") & ". " & _
        "Campo: " & TextoSeguro(columnaActual) & ". " & _
        "Valor: '" & ValorParaDiagnostico(valorActual) & "'. " & _
        "Clave presupuestal: " & IIf(Len(claveActual) > 0, claveActual, "(no construida)") & ". " & _
        "Hoja origen: " & hojaOrigenDiag & ". " & _
        "Archivo origen: " & archivoOrigen & ". " & _
        "Descripción original: [" & CStr(n) & "] " & d & ". Source original: " & src
End Sub
Private Sub AgregarFilasAsignadoDetallada(ByVal wsDetalle As Worksheet, ByVal wsTD As Worksheet, ByRef filaDetalle As Long, ByRef filaTD As Long, ByVal wsA As Worksheet, ByVal dictCodDetalle As Object, ByVal anio As Long, ByVal archivoOrigen As String, ByRef resumen As Object, ByRef filasExcluidas As Collection, ByRef dictAggEjecAsig As Object)
    Const PROC As String = "AgregarFilasAsignadoDetallada"
    On Error GoTo EH

    Dim arr As Variant, headers As Object, i As Long, monto As Double, clave As String
    Dim info As Variant, incluir As String, motivo As String, usarFila As Boolean, anioFila As Long
    Dim colAnio As Long, colAsignado As Long, cols As Variant, baseVals As Variant
    Dim bufferDetalle As Variant, bufferTD As Variant
    Dim filasBufferDetalle As Long, filasBufferTD As Long
    Dim filaActual As Long, columnaActual As Variant, valorActual As Variant, claveActual As String, pasoInterno As String
    Dim hojaOrigenDiag As String

    pasoInterno = "mapeando encabezados de asignados"
    filaActual = 0
    columnaActual = ""
    valorActual = Empty
    claveActual = ""
    Set headers = MapearEncabezados(wsA.Range(wsA.Cells(1, 1), wsA.Cells(1, UltimaColConDatos(wsA))).Value2)
    colAnio = ObtenerColumnaDetallada(headers, Array("año", "anio", "ejercicio", "ej"))
    colAsignado = ObtenerColumna(headers, Array("asignado"))
    cols = ColumnasLlaveAsignado(headers)

    pasoInterno = "leyendo matriz de asignados"
    arr = LeerRangoFuenteRequerido(wsA, MaxColumnaRequerida(cols, colAsignado, colAnio))
    InicializarBufferDetalle bufferDetalle, UBound(EncabezadosBaseTDDetallada()) + 1
    InicializarBufferDetalle bufferTD, UBound(EncabezadosBaseTDDetallada()) + 1
    For i = 2 To UBound(arr, 1)
        filaActual = i
        claveActual = ""
        clave = ""
        usarFila = True
        If colAnio > 0 Then
            If IsNumeric(arr(i, colAnio)) Then
                anioFila = CLng(arr(i, colAnio))
                usarFila = (anioFila = anio)
            End If
        End If
        If Not usarFila Then GoTo SiguienteFila

        pasoInterno = "acumulando contador de asignados leídos"
        columnaActual = "resumen(asig_leidas)"
        valorActual = resumen("asig_leidas")
        resumen("asig_leidas") = CLng(resumen("asig_leidas")) + 1

        pasoInterno = "lectura de Asignado"
        columnaActual = "Asignado (col " & CStr(colAsignado) & ")"
        valorActual = ValorMatriz(arr, i, colAsignado)
        If Not TryDoubleSeguro(valorActual, monto) Then monto = 0#

        pasoInterno = "construcción de clave presupuestal"
        columnaActual = "Llave presupuestal"
        valorActual = ComponentesClaveParaDiagnostico(arr, i, cols)
        clave = ClaveDesdeFila(arr, i, cols)
        claveActual = clave

        pasoInterno = "búsqueda en codiguera"
        columnaActual = "Clave Llave presupuestal"
        valorActual = clave
        info = InfoCodigueraParaClave(dictCodDetalle, clave)
        incluir = TextoSeguro(info(IDX_INCLUIR))
        motivo = MotivoExclusion(dictCodDetalle, clave, incluir)
        If Len(motivo) > 0 Then
            pasoInterno = "registrando exclusión"
            columnaActual = "MotivoExclusion"
            valorActual = motivo
            RegistrarExclusion resumen, filasExcluidas, "asig", ORIGEN_ASIGNADO, archivoOrigen, wsA.name, i, anio, 0, MES_ASIGNADO_ANUAL, clave, motivo, info, monto, 0#, monto
            GoTo SiguienteFila
        End If

        pasoInterno = "acumulación en diccionario ejecución/asignado"
        columnaActual = "dictAggEjecAsig"
        valorActual = monto
        AcumularEjecAsigAgrupada dictAggEjecAsig, info, 0#, monto

        pasoInterno = "construcción de BaseValsTD"
        columnaActual = "BaseValsTD"
        valorActual = clave
        baseVals = BaseValsTD(ORIGEN_ASIGNADO, archivoOrigen, wsA.name, i, anio, 0, MES_ASIGNADO_ANUAL, "", clave, info, arr, i, cols, 0#, monto, monto)

        pasoInterno = "agregado a buffer de detalle"
        columnaActual = NOMBRE_HOJA_BASE_ASIG
        valorActual = clave
        AgregarFilaABuffer wsDetalle, bufferDetalle, filasBufferDetalle, filaDetalle, baseVals, NOMBRE_HOJA_BASE_ASIG

        pasoInterno = "agregado a buffer TD"
        columnaActual = NOMBRE_HOJA_BASE_TD
        valorActual = clave
        AgregarFilaABuffer wsTD, bufferTD, filasBufferTD, filaTD, baseVals, NOMBRE_HOJA_BASE_TD

        pasoInterno = "actualizando resumen de incluidos"
        columnaActual = "resumen totales asignado"
        valorActual = monto
        resumen("asig_incluidas") = CLng(resumen("asig_incluidas")) + 1
        resumen("total_asignado_incluido") = CDbl(resumen("total_asignado_incluido")) + monto
SiguienteFila:
    Next i

    pasoInterno = "volcando buffer de detalle"
    columnaActual = NOMBRE_HOJA_BASE_ASIG
    valorActual = filasBufferDetalle
    VolcarBufferDetalle wsDetalle, bufferDetalle, filasBufferDetalle, filaDetalle, NOMBRE_HOJA_BASE_ASIG

    pasoInterno = "volcando buffer TD"
    columnaActual = NOMBRE_HOJA_BASE_TD
    valorActual = filasBufferTD
    VolcarBufferDetalle wsTD, bufferTD, filasBufferTD, filaTD, NOMBRE_HOJA_BASE_TD

    Call LiberarArrayVariantSeguro(bufferDetalle, "bufferDetalle asignados")
    Call LiberarArrayVariantSeguro(bufferTD, "bufferTD asignados")
    Call LiberarArrayVariantSeguro(arr, "arr asignados")
    Set headers = Nothing
    Exit Sub

EH:
    Dim n As Long, d As String, src As String
    n = Err.Number
    d = Err.Description
    src = Err.source
    If wsA Is Nothing Then
        hojaOrigenDiag = "(no disponible)"
    Else
        hojaOrigenDiag = wsA.name
    End If
    Err.Raise vbObjectError + 5520, PROC, "Error en " & PROC & ". " & _
        "Paso interno: " & pasoInterno & ". " & _
        "Fila origen: " & IIf(filaActual > 0, CStr(filaActual), "(no disponible)") & ". " & _
        "Campo: " & TextoSeguro(columnaActual) & ". " & _
        "Valor: '" & ValorParaDiagnostico(valorActual) & "'. " & _
        "Clave presupuestal: " & IIf(Len(claveActual) > 0, claveActual, "(no construida)") & ". " & _
        "Hoja origen: " & hojaOrigenDiag & ". " & _
        "Archivo origen: " & archivoOrigen & ". " & _
        "Descripción original: [" & CStr(n) & "] " & d & ". Source original: " & src
End Sub
Private Sub AgregarFilasComparativoAnteriorDetallada(ByVal wsComp As Worksheet, ByRef filaComp As Long, ByVal wsEComp As Worksheet, ByVal dictCodDetalle As Object, ByVal dictIndicePorClave As Object, ByVal anioBase As Long, ByVal anioDestino As Long, ByVal mesCierre As Long, ByVal archivoOrigen As String, ByRef resumen As Object, ByRef filasExcluidas As Collection, ByRef cacheDetallesIndice As Object, ByRef dictAggComp As Object)
    Dim arr As Variant, headers As Object, filaRel As Long, filaOrigen As Long, fechaValor As Date, importeOriginal As Double, importeActualizado As Double
    Dim clave As String, info As Variant, incluir As String, motivo As String, meses As Variant, cols As Variant, compVals As Variant
    Dim colImporte As Long, colFechaValor As Long, tipoIndice As String, det As Variant
    Dim bufferComp As Variant, filasBufferComp As Long, firstRow As Long, endRow As Long, lastRow As Long, lastColReq As Long
    meses = MesesES()
    Set headers = MapearEncabezados(wsEComp.Range(wsEComp.Cells(1, 1), wsEComp.Cells(1, UltimaColConDatos(wsEComp))).Value2)
    cols = ColumnasLlaveEjecucion(headers)
    colImporte = ObtenerColumna(headers, Array("importe moneda nacional"))
    colFechaValor = ObtenerColumna(headers, Array("fecha valor"))
    lastColReq = MaxColumnaRequerida(cols, colImporte, colFechaValor)
    lastRow = UltimaFilaConDatos(wsEComp)
    Debug.Print "Comparativo anual GG | Archivo=" & NombreArchivoDesdeRutaDetallada(archivoOrigen) & " | Filas fuente=" & Application.Max(0, lastRow - 1) & " | Última columna requerida=" & lastColReq & " | Base detalle completa=" & IIf(GENERAR_BASE_COMPARATIVO_DETALLE, "SI", "NO") & " | Detalle externo=NO"
    If GENERAR_BASE_COMPARATIVO_DETALLE Then InicializarBufferDetalle bufferComp, UBound(EncabezadosBaseComparativoDetallada()) + 1, TAMANO_BLOQUE_COMPARATIVO_DETALLE

    For firstRow = 2 To lastRow Step TAMANO_BLOQUE_COMPARATIVO_DETALLE
        endRow = Application.Min(lastRow, firstRow + TAMANO_BLOQUE_COMPARATIVO_DETALLE - 1)
        arr = wsEComp.Range(wsEComp.Cells(firstRow, 1), wsEComp.Cells(endRow, lastColReq)).Value2
        For filaRel = 1 To UBound(arr, 1)
            filaOrigen = firstRow + filaRel - 1
            If Not TryObtenerFechaValorSeguro(arr(filaRel, colFechaValor), fechaValor) Then GoTo SiguienteFila
            If Year(fechaValor) <> anioBase Or Month(fechaValor) > mesCierre Then GoTo SiguienteFila
            resumen("comp_ant_leidas") = CLng(resumen("comp_ant_leidas")) + 1
            If Not TryDoubleSeguro(arr(filaRel, colImporte), importeOriginal) Then importeOriginal = 0#
            clave = ClaveDesdeFila(arr, filaRel, cols)
            info = InfoCodigueraParaClave(dictCodDetalle, clave)
            incluir = CStr(info(IDX_INCLUIR))
            motivo = MotivoExclusion(dictCodDetalle, clave, incluir)
            If Len(motivo) > 0 Then
                RegistrarExclusion resumen, filasExcluidas, "comp_ant", ORIGEN_COMPARATIVO_ANTERIOR, archivoOrigen, wsEComp.name, filaOrigen, anioBase, Month(fechaValor), meses(Month(fechaValor) - 1), clave, motivo, info, importeOriginal, importeOriginal, 0#
                GoTo SiguienteFila
            End If
            tipoIndice = Trim$(TextoSeguro(info(IDX_INDICE)))
            If Len(tipoIndice) = 0 And dictIndicePorClave.Exists(clave) Then tipoIndice = Trim$(TextoSeguro(dictIndicePorClave(clave)))
            If Len(tipoIndice) = 0 Then
                Err.Raise vbObjectError + 5310, "AgregarFilasComparativoAnteriorDetallada", "La llave " & clave & " está incluida en informe pero tiene Indice vacío en codiguera."
            End If
            det = ObtenerDetalleActualizacionIndice(tipoIndice, anioBase, anioDestino, mesCierre, cacheDetallesIndice)
            importeActualizado = importeOriginal * CDbl(det(6))
            AcumularComparativoAgrupado dictAggComp, info, 0#, importeActualizado
            If GENERAR_BASE_COMPARATIVO_DETALLE Then
                compVals = BaseValsComparativo("ANTERIOR_ACTUALIZADO", ORIGEN_COMPARATIVO_ANTERIOR, archivoOrigen, wsEComp.name, filaOrigen, anioBase, anioDestino, Month(fechaValor), meses(Month(fechaValor) - 1), fechaValor, clave, info, arr, filaRel, cols, importeOriginal, det(0), det(1), det(2), det(3), det(4), det(5), det(6), importeActualizado, 0#, importeActualizado)
                gEtapaComparativoDetalle = "ANTERIOR_ACTUALIZADO"
                gOperacionComparativoDetalle = "escribiendo datos"
                ValidarLimiteFilasComparativoDetalle filaComp - 1, "ANTERIOR_ACTUALIZADO"
                AgregarFilaABuffer wsComp, bufferComp, filasBufferComp, filaComp, compVals, NOMBRE_HOJA_BASE_COMP
                gFilasComparativoDetalleEscritas = filaComp - 2
            End If
            resumen("comp_ant_incluidas") = CLng(resumen("comp_ant_incluidas")) + 1
            resumen("total_comp_anterior_original") = CDbl(resumen("total_comp_anterior_original")) + importeOriginal
            resumen("total_comp_anterior_actualizado") = CDbl(resumen("total_comp_anterior_actualizado")) + importeActualizado
SiguienteFila:
        Next filaRel
        LiberarArrayVariantSeguro arr, "bloque comparativo anterior"
    Next firstRow

    If GENERAR_BASE_COMPARATIVO_DETALLE Then VolcarBufferDetalle wsComp, bufferComp, filasBufferComp, filaComp, NOMBRE_HOJA_BASE_COMP
    Call LiberarArrayVariantSeguro(bufferComp, "bufferComp comparativo anterior")
    Set headers = Nothing
End Sub
Private Sub InicializarBufferDetalle(ByRef buffer As Variant, ByVal cantidadColumnas As Long, Optional ByVal tamanoBloque As Long = 0)
    If tamanoBloque <= 0 Then tamanoBloque = TAMANO_BLOQUE_DETALLE
    ReDim buffer(1 To tamanoBloque, 1 To cantidadColumnas)
End Sub
Private Sub LiberarArrayVariantSeguro(ByRef v As Variant, ByVal etiqueta As String)
    On Error GoTo EH

    If IsArray(v) Then
        Erase v
    Else
        v = Empty
    End If

    Err.Clear
    Exit Sub

EH:
    Debug.Print "Advertencia al liberar array/variant | " & etiqueta & " | Err.Number=" & Err.Number & " | Err.Description=" & Err.Description
    Err.Clear
End Sub
Private Sub AgregarFilaABuffer(ByVal ws As Worksheet, ByRef buffer As Variant, ByRef filasBuffer As Long, ByRef filaDestino As Long, ByVal valores As Variant, ByVal nombreHoja As String)
    On Error GoTo EH
    Dim j As Long
    Dim valorCelda As Variant

    If filasBuffer >= UBound(buffer, 1) Then
        VolcarBufferDetalle ws, buffer, filasBuffer, filaDestino, nombreHoja
    End If
    filasBuffer = filasBuffer + 1
    For j = 0 To UBound(valores)
        valorCelda = ValorSeguroParaExcel(valores(j))
        buffer(filasBuffer, j + 1) = valorCelda
    Next j
    Exit Sub

EH:
    Dim n As Long, d As String, src As String
    n = Err.Number
    d = Err.Description
    src = Err.source
    Err.Raise vbObjectError + 5511, "AgregarFilaABuffer", "Error al agregar fila al buffer. Hoja destino: " & nombreHoja & ". Fila destino: " & filaDestino & ". Índice de columna en salida: " & CStr(j + 1) & ". Valor: '" & ValorParaDiagnostico(valorCelda) & "'. TypeName: " & TypeNameSeguro(valorCelda) & ". VarType: " & VarTypeSeguro(valorCelda) & ". Descripción original: [" & CStr(n) & "] " & d & ". Source original: " & src
End Sub
Private Sub ValidarBufferAntesDeVolcar(ByRef buffer As Variant, ByVal filasBuffer As Long, ByVal nombreHoja As String)
    Const PROC As String = "ValidarBufferAntesDeVolcar"

    Dim lb1 As Long, ub1 As Long, lb2 As Long, ub2 As Long
    Dim encabezadosTD As Variant
    Dim cantidadEsperadaTD As Long

    If Not IsArray(buffer) Then
        Err.Raise vbObjectError + 5520, PROC, "Buffer inválido antes de volcar. Hoja destino: " & nombreHoja & ". El argumento buffer no es un array."
    End If

    If filasBuffer <= 0 Then
        Err.Raise vbObjectError + 5521, PROC, "Buffer inválido antes de volcar. Hoja destino: " & nombreHoja & ". FilasBuffer debe ser mayor que cero y vale " & CStr(filasBuffer) & "."
    End If

    On Error GoTo ErrorDimensiones
    lb1 = LBound(buffer, 1)
    ub1 = UBound(buffer, 1)
    lb2 = LBound(buffer, 2)
    ub2 = UBound(buffer, 2)
    On Error GoTo 0

    If lb1 <> 1 Or lb2 <> 1 Then
        Err.Raise vbObjectError + 5522, PROC, "Buffer inválido antes de volcar. Hoja destino: " & nombreHoja & ". LBound dimensión 1=" & CStr(lb1) & ", LBound dimensión 2=" & CStr(lb2) & ". Se esperaba base 1 en ambas dimensiones."
    End If

    If filasBuffer > ub1 Then
        Err.Raise vbObjectError + 5523, PROC, "Buffer inválido antes de volcar. Hoja destino: " & nombreHoja & ". FilasBuffer (" & CStr(filasBuffer) & ") supera UBound dimensión 1 (" & CStr(ub1) & "). LBound dimensión 1=" & CStr(lb1) & "."
    End If

    If nombreHoja = NOMBRE_HOJA_BASE_TD Then
        encabezadosTD = EncabezadosBaseTDDetallada()
        cantidadEsperadaTD = UBound(encabezadosTD) - LBound(encabezadosTD) + 1
        If ub2 <> cantidadEsperadaTD Then
            Err.Raise vbObjectError + 5524, PROC, "Buffer inválido antes de volcar. Hoja destino: " & nombreHoja & ". UBound dimensión 2 (" & CStr(ub2) & ") no coincide con la cantidad esperada de EncabezadosBaseTDDetallada (" & CStr(cantidadEsperadaTD) & "). LBound dimensión 2=" & CStr(lb2) & "."
        End If
    End If

    Exit Sub

ErrorDimensiones:
    Err.Raise vbObjectError + 5525, PROC, "Buffer inválido antes de volcar. Hoja destino: " & nombreHoja & ". No se pudieron leer LBound/UBound de ambas dimensiones. Descripción original: [" & CStr(Err.Number) & "] " & Err.Description
End Sub
Private Sub VolcarBufferDetalle(ByVal ws As Worksheet, ByRef buffer As Variant, ByRef filasBuffer As Long, ByRef filaDestino As Long, ByVal nombreHoja As String)
    Const PROC As String = "VolcarBufferDetalle"
    On Error GoTo EH

    Dim arrOut() As Variant
    Dim i As Long, j As Long, nCols As Long
    Dim filaInicial As Long, modoEscritura As String
    Dim destino As Range

    Debug.Print "ENTRÓ VolcarBufferDetalle | Hoja=" & nombreHoja & " | FilasBuffer=" & filasBuffer & " | FilaDestino=" & filaDestino
    If filasBuffer <= 0 Then Exit Sub
    filaInicial = filaDestino
    ValidarBufferAntesDeVolcar buffer, filasBuffer, nombreHoja
    ValidarFilaSalida filaDestino + filasBuffer - 1, nombreHoja
    nCols = UBound(buffer, 2)
    Set destino = ws.Range(ws.Cells(filaDestino, 1), ws.Cells(filaDestino + filasBuffer - 1, nCols))

    If filasBuffer = UBound(buffer, 1) Then
        modoEscritura = "buffer completo"
        For i = 1 To filasBuffer
            For j = 1 To nCols
                buffer(i, j) = ValorSeguroParaExcel(buffer(i, j))
            Next j
        Next i
        EscribirArrayEnRangoSeguro destino, buffer, nombreHoja, filaInicial, filasBuffer, nCols, modoEscritura
        Err.Clear
    Else
        modoEscritura = "arrOut parcial"
        ReDim arrOut(1 To filasBuffer, 1 To nCols)
        For i = 1 To filasBuffer
            For j = 1 To nCols
                arrOut(i, j) = ValorSeguroParaExcel(buffer(i, j))
                buffer(i, j) = Empty
            Next j
        Next i
        EscribirArrayEnRangoSeguro destino, arrOut, nombreHoja, filaInicial, filasBuffer, nCols, modoEscritura
        Err.Clear
        Erase arrOut
    End If

    filaDestino = filaDestino + filasBuffer
    filasBuffer = 0
    Exit Sub

EH:
    Dim n As Long, d As String, src As String
    n = Err.Number
    d = Err.Description
    src = Err.source
    Err.Raise vbObjectError + 5512, PROC, "Error al volcar buffer." & vbCrLf & _
        "Hoja destino: " & nombreHoja & vbCrLf & _
        "Fila inicial destino: " & CStr(filaInicial) & vbCrLf & _
        "Filas buffer: " & CStr(filasBuffer) & vbCrLf & _
        "Columnas: " & CStr(nCols) & vbCrLf & _
        "Modo escritura: " & modoEscritura & vbCrLf & _
        "Error original: [" & CStr(n) & "] " & d & vbCrLf & _
        "Source original: " & src
End Sub
Private Sub EscribirArrayEnRangoSeguro(ByVal destino As Range, ByRef datos As Variant, ByVal nombreHoja As String, ByVal filaInicial As Long, ByVal filasBuffer As Long, ByVal nCols As Long, ByVal modoEscritura As String)
    Const PROC As String = "EscribirArrayEnRangoSeguro"
    On Error GoTo FalloMasivo

    destino.Value2 = datos
    Err.Clear
    On Error GoTo 0
    Exit Sub

FalloMasivo:
    Dim n As Long, d As String, src As String
    n = Err.Number
    d = Err.Description
    src = Err.source

    Dim filaRel As Long, colRel As Long
    Dim arrFila() As Variant
    Dim valorProblematico As Variant
    Dim encabezado As String
    Dim nFila As Long, dFila As String, srcFila As String

    On Error GoTo FalloFila
    ReDim arrFila(1 To 1, 1 To nCols)
    For filaRel = 1 To filasBuffer
        On Error GoTo FalloFila
        For colRel = 1 To nCols
            arrFila(1, colRel) = ValorSeguroParaExcel(datos(filaRel, colRel))
        Next colRel
        destino.Rows(filaRel).Value2 = arrFila
SiguienteFilaFallback:
    Next filaRel

    Debug.Print "Advertencia escritura array | Hoja=" & nombreHoja & _
        " | FilaInicial=" & CStr(filaInicial) & _
        " | Filas=" & CStr(filasBuffer) & _
        " | Columnas=" & CStr(nCols) & _
        " | Modo=" & modoEscritura & _
        " | Escritura masiva falló pero fallback por filas/celdas completó. Error masivo original=[" & CStr(n) & "] " & d
    Err.Clear
    On Error GoTo 0
    Exit Sub

FalloFila:
    nFila = Err.Number
    dFila = Err.Description
    srcFila = Err.source

    On Error GoTo FalloCelda
    For colRel = 1 To nCols
        valorProblematico = ValorSeguroParaExcel(datos(filaRel, colRel))
        destino.Cells(filaRel, colRel).Value2 = valorProblematico
    Next colRel

    Debug.Print "Advertencia escritura fila | Hoja=" & nombreHoja & _
        " | FilaRelativa=" & CStr(filaRel) & _
        " | FilaExcel=" & CStr(filaInicial + filaRel - 1) & _
        " | Modo=" & modoEscritura & _
        " | Escritura de fila falló pero fallback por celdas completó. Error fila original=[" & CStr(nFila) & "] " & dFila
    Err.Clear
    Resume SiguienteFilaFallback

FalloCelda:
    Dim nCelda As Long, dCelda As String, srcCelda As String
    nCelda = Err.Number
    dCelda = Err.Description
    srcCelda = Err.source
    encabezado = EncabezadoDestinoSeguro(destino.Worksheet, colRel)
    On Error GoTo 0
    Err.Raise vbObjectError + 5516, PROC, "Error al volcar buffer: valor problemático detectado." & vbCrLf & _
        MensajeContextoEscritura(nombreHoja, filaInicial, filasBuffer, nCols, modoEscritura, filaRel, colRel, valorProblematico, nCelda, dCelda, srcCelda) & vbCrLf & _
        "Encabezado: " & encabezado & vbCrLf & _
        "Error fila original: [" & CStr(nFila) & "] " & dFila & vbCrLf & _
        "Error masivo original: [" & CStr(n) & "] " & d
End Sub
Private Sub RegistrarExclusion(ByRef resumen As Object, ByRef filasExcluidas As Collection, ByVal prefijoResumen As String, ByVal origen As String, ByVal archivoOrigen As String, ByVal hojaOrigen As String, ByVal filaOrigen As Long, ByVal anio As Long, ByVal mesNum As Long, ByVal MesNombre As String, ByVal clave As String, ByVal motivo As String, ByVal info As Variant, ByVal importeMN As Double, ByVal ejecutado As Double, ByVal asignado As Double)
    resumen(prefijoResumen & "_no_incluidas") = CLng(resumen(prefijoResumen & "_no_incluidas")) + 1
    If motivo = MOTIVO_LLAVE_NO_ENCONTRADA Then resumen(prefijoResumen & "_llave_no_encontrada") = CLng(resumen(prefijoResumen & "_llave_no_encontrada")) + 1
    If filasExcluidas.count < MAX_FILAS_CONTROL_NO_INCLUIDAS Then
        filasExcluidas.Add Array(origen, NombreArchivoDesdeRutaDetallada(archivoOrigen), hojaOrigen, filaOrigen, anio, mesNum, MesNombre, clave, motivo, info(IDX_INCLUIR), info(IDX_FINANCIAMIENTO), info(IDX_NIVEL1), info(IDX_NIVEL2), info(IDX_NIVEL3), importeMN, ejecutado, asignado)
    End If
End Sub
Private Function MotivoExclusion(ByVal dictCodDetalle As Object, ByVal clave As String, ByVal incluir As String) As String
    If Not dictCodDetalle.Exists(clave) Then
        MotivoExclusion = MOTIVO_LLAVE_NO_ENCONTRADA
    ElseIf NormalizarIncluirDetallado(incluir) <> "SI" Then
        MotivoExclusion = MOTIVO_NO_INCLUIDA
    Else
        MotivoExclusion = ""
    End If
End Function
Private Function InfoCodigueraParaClave(ByVal dictCodDetalle As Object, ByVal clave As String) As Variant
    If dictCodDetalle.Exists(clave) Then
        InfoCodigueraParaClave = dictCodDetalle(clave)
    Else
        InfoCodigueraParaClave = Array("SIN CODIGUERA", "SIN CODIGUERA", "SIN CODIGUERA", "SIN CODIGUERA", "NO", "")
    End If
End Function
Private Function ColumnasLlaveEjecucion(ByVal headers As Object) As Variant
    ColumnasLlaveEjecucion = Array( _
        ObtenerColumna(headers, Array("finac código numérico")), _
        ObtenerColumna(headers, Array("der-f código numérico")), _
        ObtenerColumna(headers, Array("pg código numérico")), _
        ObtenerColumna(headers, Array("spg código numérico")), _
        ObtenerColumna(headers, Array("proyecto", "proy", "proyecto código numérico", "proy código numérico")), _
        ObtenerColumna(headers, Array("rubro código numérico")), _
        ObtenerColumna(headers, Array("r. aux código numérico")), _
        ObtenerColumna(headers, Array("ue código numérico")), _
        ObtenerColumna(headers, Array("dep código numérico")), _
        ObtenerColumna(headers, Array("obra código numérico")), _
        ObtenerColumna(headers, Array("der. obra código numérico")), _
        ObtenerColumna(headers, Array("serv código numérico")), _
        ObtenerColumna(headers, Array("snip código numérico", "sniip código numérico", "snip", "sniip")) _
    )
End Function
Private Function ColumnasLlaveAsignado(ByVal headers As Object) As Variant
    ColumnasLlaveAsignado = Array( _
        ObtenerColumna(headers, Array("finac")), _
        ObtenerColumna(headers, Array("der-f")), _
        ObtenerColumna(headers, Array("pg")), _
        ObtenerColumna(headers, Array("spg")), _
        ObtenerColumna(headers, Array("proy")), _
        ObtenerColumna(headers, Array("rubro")), _
        ObtenerColumna(headers, Array("r. aux")), _
        ObtenerColumna(headers, Array("ue")), _
        ObtenerColumna(headers, Array("dep")), _
        ObtenerColumna(headers, Array("obra")), _
        ObtenerColumna(headers, Array("der. obra")), _
        ObtenerColumna(headers, Array("serv")), _
        ObtenerColumna(headers, Array("sniip", "snip")) _
    )
End Function

Private Function LeerRangoFuenteRequerido(ByVal ws As Worksheet, ByVal lastColRequerida As Long) As Variant
    Dim lastRow As Long
    Dim lastCol As Long
    lastRow = UltimaFilaConDatos(ws)
    lastCol = UltimaColConDatos(ws)
    If lastColRequerida < 1 Then lastColRequerida = lastCol
    If GENERAR_AUDITORIA_COMPLETA_CON_COLUMNAS_ORIGINALES Then lastColRequerida = lastCol
    If lastColRequerida > lastCol Then lastColRequerida = lastCol
    LeerRangoFuenteRequerido = ws.Range(ws.Cells(1, 1), ws.Cells(lastRow, lastColRequerida)).Value2
End Function
Private Function MaxColumnaRequerida(ByVal colsLlave As Variant, ParamArray colsAdicionales() As Variant) As Long
    Dim i As Long
    Dim v As Variant
    Dim colTmp As Long
    On Error GoTo EH
    For i = LBound(colsLlave) To UBound(colsLlave)
        If TryLongSeguro(colsLlave(i), colTmp) Then
            If colTmp > MaxColumnaRequerida Then MaxColumnaRequerida = colTmp
        End If
    Next i
    For Each v In colsAdicionales
        If TryLongSeguro(v, colTmp) Then
            If colTmp > MaxColumnaRequerida Then MaxColumnaRequerida = colTmp
        End If
    Next v
    Exit Function

EH:
    MaxColumnaRequerida = 0
End Function
Private Function ClaveDesdeFila(ByRef arr As Variant, ByVal fila As Long, ByVal cols As Variant) As String
    On Error GoTo EH
    ClaveDesdeFila = ConstruirClaveLlavePresupuestalCodiguera( _
        ValorMatriz(arr, fila, ColumnaLlaveSeguro(cols, 0)), ValorMatriz(arr, fila, ColumnaLlaveSeguro(cols, 1)), _
        ValorMatriz(arr, fila, ColumnaLlaveSeguro(cols, 2)), ValorMatriz(arr, fila, ColumnaLlaveSeguro(cols, 3)), _
        ValorMatriz(arr, fila, ColumnaLlaveSeguro(cols, 4)), ValorMatriz(arr, fila, ColumnaLlaveSeguro(cols, 5)), _
        ValorMatriz(arr, fila, ColumnaLlaveSeguro(cols, 6)), ValorMatriz(arr, fila, ColumnaLlaveSeguro(cols, 7)), _
        ValorMatriz(arr, fila, ColumnaLlaveSeguro(cols, 8)), ValorMatriz(arr, fila, ColumnaLlaveSeguro(cols, 9)), _
        ValorMatriz(arr, fila, ColumnaLlaveSeguro(cols, 10)), ValorMatriz(arr, fila, ColumnaLlaveSeguro(cols, 11)), _
        ValorMatriz(arr, fila, ColumnaLlaveSeguro(cols, 12)))
    Exit Function

EH:
    Err.Raise vbObjectError + 5512, "ClaveDesdeFila", "No se pudo construir la clave presupuestal. Fila origen: " & CStr(fila) & ". Componentes: '" & ComponentesClaveParaDiagnostico(arr, fila, cols) & "'. Descripción original: [" & CStr(Err.Number) & "] " & Err.Description
End Function
Private Function BaseValsTD(ByVal origen As String, ByVal archivoOrigen As String, ByVal hojaOrigen As String, ByVal filaOrigen As Long, ByVal anio As Long, ByVal mesNum As Long, ByVal MesNombre As String, ByVal fechaValor As Variant, ByVal clave As String, ByVal info As Variant, ByRef arr As Variant, ByVal fila As Long, ByVal cols As Variant, ByVal ejecutado As Double, ByVal asignado As Double, ByVal importeMN As Double) As Variant
    On Error GoTo EH
    BaseValsTD = Array(ValorSeguroParaExcel(origen), ValorSeguroParaExcel(NombreArchivoDesdeRutaDetallada(archivoOrigen)), ValorSeguroParaExcel(hojaOrigen), filaOrigen, _
        anio, mesNum, ValorSeguroParaExcel(MesNombre), ValorSeguroParaExcel(fechaValor), ValorSeguroParaExcel(clave), ValorSeguroParaExcel(info(IDX_FINANCIAMIENTO)), ValorSeguroParaExcel(info(IDX_NIVEL1)), _
        ValorSeguroParaExcel(info(IDX_NIVEL2)), ValorSeguroParaExcel(info(IDX_NIVEL3)), ValorMatrizSeguroParaExcel(arr, fila, ColumnaLlaveSeguro(cols, 0)), _
        ValorMatrizSeguroParaExcel(arr, fila, ColumnaLlaveSeguro(cols, 1)), ValorMatrizSeguroParaExcel(arr, fila, ColumnaLlaveSeguro(cols, 2)), _
        ValorMatrizSeguroParaExcel(arr, fila, ColumnaLlaveSeguro(cols, 3)), ValorMatrizSeguroParaExcel(arr, fila, ColumnaLlaveSeguro(cols, 4)), _
        ValorMatrizSeguroParaExcel(arr, fila, ColumnaLlaveSeguro(cols, 5)), ValorMatrizSeguroParaExcel(arr, fila, ColumnaLlaveSeguro(cols, 6)), _
        ValorMatrizSeguroParaExcel(arr, fila, ColumnaLlaveSeguro(cols, 7)), ValorMatrizSeguroParaExcel(arr, fila, ColumnaLlaveSeguro(cols, 8)), _
        ValorMatrizSeguroParaExcel(arr, fila, ColumnaLlaveSeguro(cols, 9)), ValorMatrizSeguroParaExcel(arr, fila, ColumnaLlaveSeguro(cols, 10)), _
        ValorMatrizSeguroParaExcel(arr, fila, ColumnaLlaveSeguro(cols, 11)), ValorMatrizSeguroParaExcel(arr, fila, ColumnaLlaveSeguro(cols, 12)), _
        ejecutado, asignado, importeMN, "SI")
    Exit Function

EH:
    Dim n As Long, d As String, src As String
    n = Err.Number
    d = Err.Description
    src = Err.source
    Err.Raise vbObjectError + 5513, "BaseValsTD", "No se pudo construir BaseValsTD. Fila origen: " & CStr(filaOrigen) & ". Clave presupuestal: " & clave & ". Hoja origen: " & hojaOrigen & ". Archivo origen: " & archivoOrigen & ". Descripción original: [" & CStr(n) & "] " & d & ". Source original: " & src
End Function
Private Function BaseValsComparativo(ByVal periodoComparativo As String, ByVal origen As String, _
        ByVal archivoOrigen As String, ByVal hojaOrigen As String, ByVal filaOrigen As Long, _
        ByVal anioOrigen As Long, ByVal anioDestino As Long, ByVal mesNum As Long, _
        ByVal MesNombre As String, ByVal fechaValor As Variant, ByVal clave As String, _
        ByVal info As Variant, ByRef arr As Variant, ByVal fila As Long, ByVal cols As Variant, _
        ByVal importeOriginal As Double, ByVal tipoIndice As Variant, ByVal archivoIndice As Variant, _
        ByVal periodoIndiceBase As Variant, ByVal valorIndiceBase As Variant, _
        ByVal periodoIndiceDestino As Variant, ByVal valorIndiceDestino As Variant, _
        ByVal factorActualizacion As Variant, ByVal importeActualizado As Double, _
        ByVal ejecutadoActual As Double, ByVal ejecutadoAnteriorActualizado As Double) As Variant
    On Error GoTo EH

    BaseValsComparativo = Array(ValorSeguroParaExcel(periodoComparativo), ValorSeguroParaExcel(origen), ValorSeguroParaExcel(NombreArchivoDesdeRutaDetallada(archivoOrigen)), _
        ValorSeguroParaExcel(hojaOrigen), filaOrigen, anioOrigen, anioDestino, mesNum, ValorSeguroParaExcel(MesNombre), ValorSeguroParaExcel(fechaValor), ValorSeguroParaExcel(clave), _
        ValorSeguroParaExcel(info(IDX_FINANCIAMIENTO)), ValorSeguroParaExcel(info(IDX_NIVEL1)), ValorSeguroParaExcel(info(IDX_NIVEL2)), ValorSeguroParaExcel(info(IDX_NIVEL3)), _
        ValorMatrizSeguroParaExcel(arr, fila, ColumnaLlaveSeguro(cols, 0)), ValorMatrizSeguroParaExcel(arr, fila, ColumnaLlaveSeguro(cols, 1)), _
        ValorMatrizSeguroParaExcel(arr, fila, ColumnaLlaveSeguro(cols, 2)), ValorMatrizSeguroParaExcel(arr, fila, ColumnaLlaveSeguro(cols, 3)), _
        ValorMatrizSeguroParaExcel(arr, fila, ColumnaLlaveSeguro(cols, 4)), ValorMatrizSeguroParaExcel(arr, fila, ColumnaLlaveSeguro(cols, 5)), _
        ValorMatrizSeguroParaExcel(arr, fila, ColumnaLlaveSeguro(cols, 6)), ValorMatrizSeguroParaExcel(arr, fila, ColumnaLlaveSeguro(cols, 7)), _
        ValorMatrizSeguroParaExcel(arr, fila, ColumnaLlaveSeguro(cols, 8)), ValorMatrizSeguroParaExcel(arr, fila, ColumnaLlaveSeguro(cols, 9)), _
        ValorMatrizSeguroParaExcel(arr, fila, ColumnaLlaveSeguro(cols, 10)), ValorMatrizSeguroParaExcel(arr, fila, ColumnaLlaveSeguro(cols, 11)), _
        ValorMatrizSeguroParaExcel(arr, fila, ColumnaLlaveSeguro(cols, 12)), importeOriginal, ValorSeguroParaExcel(tipoIndice), _
        ValorSeguroParaExcel(NombreArchivoDesdeRutaDetallada(CStr(ValorSeguroParaExcel(archivoIndice)))), ValorSeguroParaExcel(periodoIndiceBase), ValorSeguroParaExcel(valorIndiceBase), _
        ValorSeguroParaExcel(periodoIndiceDestino), ValorSeguroParaExcel(valorIndiceDestino), ValorSeguroParaExcel(factorActualizacion), importeActualizado, _
        ejecutadoActual, ejecutadoAnteriorActualizado, "SI")
    Exit Function

EH:
    Dim n As Long, d As String, src As String
    n = Err.Number
    d = Err.Description
    src = Err.source
    Err.Raise vbObjectError + 5517, "BaseValsComparativo", "No se pudo construir BaseValsComparativo. Fila origen: " & CStr(filaOrigen) & ". Clave presupuestal: " & clave & ". Hoja origen: " & hojaOrigen & ". Archivo origen: " & archivoOrigen & ". Descripción original: [" & CStr(n) & "] " & d & ". Source original: " & src
End Function
Private Function ClaveAgrupacionDetallada(ByVal info As Variant, Optional ByVal mesNum As Long = -1, Optional ByVal MesNombre As String = "") As String
    ClaveAgrupacionDetallada = CStr(info(IDX_FINANCIAMIENTO)) & Chr$(30) & _
        CStr(info(IDX_NIVEL1)) & Chr$(30) & CStr(info(IDX_NIVEL2)) & Chr$(30) & _
        CStr(info(IDX_NIVEL3)) & Chr$(30) & CStr(mesNum) & Chr$(30) & MesNombre
End Function
Private Sub AcumularEjecucionAgrupada(ByRef dictAgg As Object, ByVal info As Variant, ByVal mesNum As Long, ByVal MesNombre As String, ByVal ejecutado As Double)
    Dim k As String, item As Variant
    k = ClaveAgrupacionDetallada(info, mesNum, MesNombre)
    If dictAgg.Exists(k) Then
        item = dictAgg(k)
        item(6) = CDbl(item(6)) + ejecutado
        dictAgg(k) = item
    Else
        dictAgg.Add k, Array(info(IDX_FINANCIAMIENTO), info(IDX_NIVEL1), info(IDX_NIVEL2), info(IDX_NIVEL3), mesNum, MesNombre, ejecutado)
    End If
End Sub
Private Sub AcumularEjecAsigAgrupada(ByRef dictAgg As Object, ByVal info As Variant, ByVal ejecutado As Double, ByVal asignado As Double)
    Dim k As String, item As Variant, pct As Double
    k = ClaveAgrupacionDetallada(info)
    If dictAgg.Exists(k) Then
        item = dictAgg(k)
        item(4) = CDbl(item(4)) + ejecutado
        item(5) = CDbl(item(5)) + asignado
        If CDbl(item(5)) <> 0# Then item(6) = CDbl(item(4)) / CDbl(item(5)) Else item(6) = 0#
        dictAgg(k) = item
    Else
        If asignado <> 0# Then pct = ejecutado / asignado Else pct = 0#
        dictAgg.Add k, Array(info(IDX_FINANCIAMIENTO), info(IDX_NIVEL1), info(IDX_NIVEL2), info(IDX_NIVEL3), ejecutado, asignado, pct)
    End If
End Sub
Private Sub AcumularComparativoAgrupado(ByRef dictAgg As Object, ByVal info As Variant, ByVal ejecutadoActual As Double, ByVal ejecutadoAnteriorActualizado As Double)
    Dim k As String, item As Variant, pct As Double
    k = ClaveAgrupacionDetallada(info)
    If dictAgg.Exists(k) Then
        item = dictAgg(k)
        item(4) = CDbl(item(4)) + ejecutadoActual
        item(5) = CDbl(item(5)) + ejecutadoAnteriorActualizado
        If CDbl(item(5)) <> 0# Then item(6) = (CDbl(item(4)) - CDbl(item(5))) / CDbl(item(5)) Else item(6) = 0#
        dictAgg(k) = item
    Else
        If ejecutadoAnteriorActualizado <> 0# Then pct = (ejecutadoActual - ejecutadoAnteriorActualizado) / ejecutadoAnteriorActualizado Else pct = 0#
        dictAgg.Add k, Array(info(IDX_FINANCIAMIENTO), info(IDX_NIVEL1), info(IDX_NIVEL2), info(IDX_NIVEL3), ejecutadoActual, ejecutadoAnteriorActualizado, pct)
    End If
End Sub
Private Sub EscribirBaseEjecucionAgrupada(ByVal ws As Worksheet, ByVal dictAgg As Object)
    EscribirDictionaryEnHoja ws, dictAgg, EncabezadosBaseEjecucionAgrupada(), NOMBRE_HOJA_BASE_EJEC_AGR
End Sub
Private Sub EscribirBaseEjecAsigAgrupada(ByVal ws As Worksheet, ByVal dictAgg As Object)
    EscribirDictionaryEnHoja ws, dictAgg, EncabezadosBaseEjecAsigAgrupada(), NOMBRE_HOJA_BASE_EJEC_ASIG_AGR
End Sub
Private Sub EscribirBaseComparativoAgrupada(ByVal ws As Worksheet, ByVal dictAgg As Object)
    EscribirDictionaryEnHoja ws, dictAgg, EncabezadosBaseComparativoAgrupada(), NOMBRE_HOJA_BASE_COMP_AGR
End Sub
Private Sub EscribirDictionaryEnHoja(ByVal ws As Worksheet, ByVal dictAgg As Object, ByVal headers As Variant, ByVal nombreHoja As String)
    Dim arrOut() As Variant, keys As Variant, item As Variant
    Dim i As Long, j As Long, nRows As Long, nCols As Long
    EscribirEncabezados ws, headers
    nRows = dictAgg.count
    nCols = UBound(headers) + 1
    Debug.Print "Etapa: escribiendo base agregada | Hoja=" & nombreHoja & " | Filas=" & nRows & " | Columnas=" & nCols
    If nRows = 0 Then Exit Sub
    ReDim arrOut(1 To nRows, 1 To nCols)
    keys = dictAgg.keys
    For i = 0 To UBound(keys)
        item = dictAgg(keys(i))
        For j = 0 To UBound(item)
            arrOut(i + 1, j + 1) = ValorSeguroParaExcel(item(j))
        Next j
    Next i
    EscribirArrayEnRangoSeguro ws.Range(ws.Cells(2, 1), ws.Cells(nRows + 1, nCols)), arrOut, nombreHoja, 2, nRows, nCols, "base agregada"
    Erase arrOut
End Sub
Private Sub ValidarBasesDetalladasContraResumen(ByVal wsBaseEjec As Worksheet, ByVal wsBaseAsig As Worksheet, ByVal wsBaseTD As Worksheet, ByVal wsBaseComp As Worksheet, ByVal wsBaseCompAgr As Worksheet, ByVal resumen As Object)
    Dim filasEjec As Long, filasAsig As Long, filasTD As Long, filasComp As Long, filasCompAgr As Long
    Dim filasTDEjec As Long, filasTDAsig As Long
    Dim totalTDEjec As Double, totalTDAsig As Double
    Dim totalCompActual As Double, totalCompAnterior As Double
    Dim filasCompActual As Long, filasCompAnteriorActualizado As Long
    filasEjec = FilasDatosHojaDetallada(wsBaseEjec)
    filasAsig = FilasDatosHojaDetallada(wsBaseAsig)
    filasTD = FilasDatosHojaDetallada(wsBaseTD)
    filasComp = FilasDatosHojaDetallada(wsBaseComp)
    filasCompAgr = FilasDatosHojaDetallada(wsBaseCompAgr)
    If filasEjec <= 0 Then Err.Raise vbObjectError + 5420, "ValidarBasesDetalladasContraResumen", "Base_Detalle_Ejecuciones quedó sin filas de datos. Se detiene para no generar un reporte detallado vacío."
    If filasAsig <= 0 Then Err.Raise vbObjectError + 5421, "ValidarBasesDetalladasContraResumen", "Base_Detalle_Asignados quedó sin filas de datos. Se detiene para no generar un reporte detallado vacío."
    If filasTD <= 0 Then Err.Raise vbObjectError + 5422, "ValidarBasesDetalladasContraResumen", "Base_TD_Ejec_Asig quedó sin filas de datos. Se detiene para no generar TD sin drilldown real."
    If GENERAR_BASE_COMPARATIVO_DETALLE And filasComp <= 0 Then Err.Raise vbObjectError + 5423, "ValidarBasesDetalladasContraResumen", "Base_Comparativo_Detalle quedó sin filas de datos. Se detiene para no generar comparativo vacío."
    If filasCompAgr <= 0 Then Err.Raise vbObjectError + 5423, "ValidarBasesDetalladasContraResumen", "Base_TD_Comparativo_Agrupada quedó sin filas de datos. Se detiene para no generar comparativo vacío."
    filasTDEjec = ContarFilasPorCampo(wsBaseTD, "Origen", ORIGEN_EJECUCION)
    filasTDAsig = ContarFilasPorCampo(wsBaseTD, "Origen", ORIGEN_ASIGNADO)
    If filasTDEjec <> CLng(resumen("ejec_incluidas")) Then Err.Raise vbObjectError + 5424, "ValidarBasesDetalladasContraResumen", "No coincide la cantidad de ejecuciones incluidas en Base_TD_Ejec_Asig. Base=" & filasTDEjec & " | Resumen=" & CLng(resumen("ejec_incluidas"))
    If filasTDAsig <> CLng(resumen("asig_incluidas")) Then Err.Raise vbObjectError + 5425, "ValidarBasesDetalladasContraResumen", "No coincide la cantidad de asignados incluidos en Base_TD_Ejec_Asig. Base=" & filasTDAsig & " | Resumen=" & CLng(resumen("asig_incluidas"))
    If GENERAR_BASE_COMPARATIVO_DETALLE Then
        filasCompActual = ContarFilasPorCampo(wsBaseComp, "PeriodoComparativo", "ACTUAL")
        filasCompAnteriorActualizado = ContarFilasPorCampo(wsBaseComp, "PeriodoComparativo", "ANTERIOR_ACTUALIZADO")
        If filasCompActual <= 0 Then Err.Raise vbObjectError + 5426, "ValidarBasesDetalladasContraResumen", "Base_Comparativo_Detalle no tiene filas ACTUAL. Se detiene para no generar un detalle comparativo incompleto."
        If filasCompAnteriorActualizado <= 0 Then Err.Raise vbObjectError + 5427, "ValidarBasesDetalladasContraResumen", "Base_Comparativo_Detalle no tiene filas ANTERIOR_ACTUALIZADO. Se detiene para no generar un detalle comparativo incompleto."
    End If
    totalTDEjec = SumarCampoHojaDetallada(wsBaseTD, "Ejecutado")
    totalTDAsig = SumarCampoHojaDetallada(wsBaseTD, "Asignado")
    If GENERAR_BASE_COMPARATIVO_DETALLE Then
        totalCompActual = SumarCampoHojaDetallada(wsBaseComp, "Ejecutado_Actual")
        totalCompAnterior = SumarCampoHojaDetallada(wsBaseComp, "Ejecutado_Anterior_Actualizado")
    Else
        totalCompActual = CDbl(resumen("total_comp_actual"))
        totalCompAnterior = CDbl(resumen("total_comp_anterior_actualizado"))
    End If
    ValidarTotalCercano totalTDEjec, CDbl(resumen("total_ejecutado_incluido")), "Base_TD_Ejec_Asig.Ejecutado"
    ValidarTotalCercano totalTDAsig, CDbl(resumen("total_asignado_incluido")), "Base_TD_Ejec_Asig.Asignado"
    ValidarTotalCercano totalCompActual, CDbl(resumen("total_comp_actual")), "Base_Comparativo_Detalle.Ejecutado_Actual"
    ValidarTotalCercano totalCompAnterior, CDbl(resumen("total_comp_anterior_actualizado")), "Base_Comparativo_Detalle.Ejecutado_Anterior_Actualizado"
End Sub
Private Function FilasDatosHojaDetallada(ByVal ws As Worksheet) As Long
    FilasDatosHojaDetallada = Application.Max(0, UltimaFilaConDatos(ws) - 1)
End Function
Private Function ColumnaEncabezadoHojaDetallada(ByVal ws As Worksheet, ByVal nombreCampo As String) As Long
    Dim lastCol As Long, c As Long
    lastCol = UltimaColConDatos(ws)
    For c = 1 To lastCol
        If StrComp(CStr(ws.Cells(1, c).value), nombreCampo, vbBinaryCompare) = 0 Then
            ColumnaEncabezadoHojaDetallada = c
            Exit Function
        End If
    Next c
    Err.Raise vbObjectError + 5426, "ColumnaEncabezadoHojaDetallada", "No existe el campo requerido en " & ws.name & ": " & nombreCampo
End Function
Private Function ContarFilasPorCampo(ByVal ws As Worksheet, ByVal nombreCampo As String, ByVal valor As String) As Long
    Dim lastRow As Long, col As Long, i As Long
    lastRow = UltimaFilaConDatos(ws)
    If lastRow < 2 Then Exit Function
    col = ColumnaEncabezadoHojaDetallada(ws, nombreCampo)
    For i = 2 To lastRow
        If StrComp(CStr(ws.Cells(i, col).value), valor, vbBinaryCompare) = 0 Then ContarFilasPorCampo = ContarFilasPorCampo + 1
    Next i
End Function
Private Function SumarCampoHojaDetallada(ByVal ws As Worksheet, ByVal nombreCampo As String) As Double
    Dim lastRow As Long, col As Long, i As Long
    lastRow = UltimaFilaConDatos(ws)
    If lastRow < 2 Then Exit Function
    col = ColumnaEncabezadoHojaDetallada(ws, nombreCampo)
    For i = 2 To lastRow
        If IsNumeric(ws.Cells(i, col).value) Then SumarCampoHojaDetallada = SumarCampoHojaDetallada + CDbl(ws.Cells(i, col).value)
    Next i
End Function
Private Sub ValidarTotalesAgregados(ByVal resumen As Object, ByVal dictAggEjec As Object, ByVal dictAggEjecAsig As Object, ByVal dictAggComp As Object)
    Dim totalEjecMes As Double, totalEjecEA As Double, totalAsig As Double, totalCompAct As Double, totalCompAnt As Double
    Dim k As Variant, item As Variant
    For Each k In dictAggEjec.keys
        item = dictAggEjec(k)
        totalEjecMes = totalEjecMes + CDbl(item(6))
    Next k
    For Each k In dictAggEjecAsig.keys
        item = dictAggEjecAsig(k)
        totalEjecEA = totalEjecEA + CDbl(item(4))
        totalAsig = totalAsig + CDbl(item(5))
    Next k
    For Each k In dictAggComp.keys
        item = dictAggComp(k)
        totalCompAct = totalCompAct + CDbl(item(4))
        totalCompAnt = totalCompAnt + CDbl(item(5))
    Next k
    Debug.Print "Validación agregados | Ejecutado mensual=" & totalEjecMes & " | Ejecutado resumen=" & CDbl(resumen("total_ejecutado_incluido"))
    Debug.Print "Validación agregados | Ejecutado EA=" & totalEjecEA & " | Asignado EA=" & totalAsig & " | Asignado resumen=" & CDbl(resumen("total_asignado_incluido"))
    Debug.Print "Validación agregados | Comp actual=" & totalCompAct & " | Comp anterior act.=" & totalCompAnt
    ValidarTotalCercano totalEjecMes, CDbl(resumen("total_ejecutado_incluido")), "Base_TD_Ejecucion_Agrupada.Ejecutado"
    ValidarTotalCercano totalEjecEA, CDbl(resumen("total_ejecutado_incluido")), "Base_TD_Ejec_Asig_Agrupada.Ejecutado"
    ValidarTotalCercano totalAsig, CDbl(resumen("total_asignado_incluido")), "Base_TD_Ejec_Asig_Agrupada.Asignado"
    ValidarTotalCercano totalCompAct, CDbl(resumen("total_comp_actual")), "Base_TD_Comparativo_Agrupada.Ejecutado_Actual"
    ValidarTotalCercano totalCompAnt, CDbl(resumen("total_comp_anterior_actualizado")), "Base_TD_Comparativo_Agrupada.Ejecutado_Anterior_Actualizado"
End Sub
Private Sub ValidarTotalCercano(ByVal actual As Double, ByVal esperado As Double, ByVal etiqueta As String)
    If Abs(actual - esperado) > 0.01 Then
        Err.Raise vbObjectError + 5410, "ValidarTotalCercano", "No coincide el total agregado de " & etiqueta & ". Actual=" & actual & " | Esperado=" & esperado
    End If
End Sub
Private Sub CrearDetalleNoIncluidas(ByVal ws As Worksheet, ByVal filasExcluidas As Collection)
    Dim i As Long, j As Long, nCols As Long
    Dim item As Variant, arrOut() As Variant
    If filasExcluidas.count = 0 Then Exit Sub
    item = filasExcluidas(1)
    nCols = UBound(item) + 1
    ReDim arrOut(1 To filasExcluidas.count, 1 To nCols)
    For i = 1 To filasExcluidas.count
        item = filasExcluidas(i)
        ValidarFilaSalida i + 1, NOMBRE_HOJA_CONTROL_NO_INCLUIDAS
        For j = 0 To UBound(item)
            arrOut(i, j + 1) = ValorSeguroParaExcel(item(j))
        Next j
    Next i
    EscribirArrayEnRangoSeguro ws.Range(ws.Cells(2, 1), ws.Cells(filasExcluidas.count + 1, nCols)), arrOut, NOMBRE_HOJA_CONTROL_NO_INCLUIDAS, 2, filasExcluidas.count, nCols, "control no incluidas"
    Erase arrOut
    AjustarColumnasLigero ws
End Sub
Private Sub CrearTablaEnHoja(ByVal ws As Worksheet, ByVal nombreTabla As String, ByVal requerirDatos As Boolean)
    Dim lastRow As Long, lastCol As Long
    Dim lo As ListObject
    lastRow = UltimaFilaConDatos(ws)
    lastCol = UltimaColConDatos(ws)
    If requerirDatos And lastRow < 2 Then Err.Raise vbObjectError + 5200, "CrearTablaEnHoja", "La hoja " & ws.name & " no tiene filas de datos."
    If lastCol < 1 Then lastCol = 1
    Debug.Print "Etapa: creando tabla | Hoja=" & ws.name & " | Tabla=" & nombreTabla & " | Filas=" & Application.Max(0, lastRow - 1) & " | Columnas=" & lastCol
    Set lo = ws.ListObjects.Add(xlSrcRange, ws.Range(ws.Cells(1, 1), ws.Cells(lastRow, lastCol)), , xlYes)
    lo.name = nombreTabla
    lo.TableStyle = "TableStyleMedium2"
    AjustarColumnasLigero ws
End Sub
Private Sub DiagnosticarBaseDetallada(ByVal ws As Worksheet, ByVal nombreHoja As String)
    Dim filas As Long, columnas As Long
    filas = Application.Max(0, UltimaFilaConDatos(ws) - 1)
    columnas = UltimaColConDatos(ws)
    Debug.Print "Diagnóstico base | Etapa=antes de tablas/TD | Hoja=" & nombreHoja & " | Filas=" & filas & " | Columnas=" & columnas
End Sub
Private Sub AjustarColumnasLigero(ByVal ws As Worksheet)
    Dim lastRow As Long, lastCol As Long, c As Long
    lastRow = UltimaFilaConDatos(ws)
    lastCol = UltimaColConDatos(ws)
    If lastCol < 1 Then Exit Sub
    If lastRow <= 500 And lastCol <= 40 Then
        ws.Range(ws.Cells(1, 1), ws.Cells(lastRow, lastCol)).Columns.AutoFit
    Else
        For c = 1 To lastCol
            Select Case c
                Case 1 To 4
                    ws.Columns(c).ColumnWidth = 22
                Case 5 To 8
                    ws.Columns(c).ColumnWidth = 14
                Case Else
                    ws.Columns(c).ColumnWidth = 12
            End Select
        Next c
    End If
End Sub

Private Sub PrepararHojaBaseComparativoDetalleLiviana(ByVal ws As Worksheet)
    On Error Resume Next
    ws.Activate
    ActiveWindow.FreezePanes = False
    ws.Range("A2").Select
    ActiveWindow.FreezePanes = True
    On Error GoTo 0
    AplicarAnchosFijosBaseComparativo ws
End Sub
Private Sub AplicarAnchosFijosBaseComparativo(ByVal ws As Worksheet)
    Dim lastCol As Long, c As Long
    lastCol = UltimaColConDatos(ws)
    If lastCol < 1 Then Exit Sub
    For c = 1 To lastCol
        Select Case c
            Case 1 To 4, 11 To 15
                ws.Columns(c).ColumnWidth = 18
            Case 29 To 39
                ws.Columns(c).ColumnWidth = 14
            Case Else
                ws.Columns(c).ColumnWidth = 11
        End Select
    Next c
End Sub
Private Function EstimarFilasComparativoDesdeEjecuciones(ByVal ws As Worksheet, ByVal anioObjetivo As Long, ByVal mesCierre As Long) As Long
    Dim headers As Object
    Dim colFechaValor As Long
    Dim lastRow As Long, firstRow As Long, endRow As Long, filaRel As Long
    Dim arr As Variant
    Dim fechaValor As Date
    Set headers = MapearEncabezados(ws.Range(ws.Cells(1, 1), ws.Cells(1, UltimaColConDatos(ws))).Value2)
    colFechaValor = ObtenerColumna(headers, Array("fecha valor"))
    lastRow = UltimaFilaConDatos(ws)
    For firstRow = 2 To lastRow Step TAMANO_BLOQUE_COMPARATIVO_DETALLE
        endRow = Application.Min(lastRow, firstRow + TAMANO_BLOQUE_COMPARATIVO_DETALLE - 1)
        arr = ws.Range(ws.Cells(firstRow, colFechaValor), ws.Cells(endRow, colFechaValor)).Value2
        For filaRel = 1 To UBound(arr, 1)
            If TryObtenerFechaValorSeguro(arr(filaRel, 1), fechaValor) Then
                If Year(fechaValor) = anioObjetivo And Month(fechaValor) <= mesCierre Then EstimarFilasComparativoDesdeEjecuciones = EstimarFilasComparativoDesdeEjecuciones + 1
            End If
        Next filaRel
        LiberarArrayVariantSeguro arr, "estimación comparativo"
    Next firstRow
End Function
Private Sub ValidarLimiteFilasComparativoDetalle(ByVal filasDetalle As Long, ByVal etapa As String)
    If filasDetalle > 1048575 Then
        Err.Raise vbObjectError + 5320, "ValidarLimiteFilasComparativoDetalle", _
            "No se puede generar Base_Comparativo_Detalle dentro de Excel porque supera el límite de filas de una hoja. Filas estimadas/generadas: " & Format$(filasDetalle, "#,##0") & ". Etapa: " & etapa & "."
    End If
    If filasDetalle > MAX_FILAS_COMPARATIVO_DETALLE_SEGURIDAD Then
        Err.Raise vbObjectError + 5321, "ValidarLimiteFilasComparativoDetalle", _
            "Base_Comparativo_Detalle supera el límite de seguridad configurable. Filas estimadas/generadas: " & Format$(filasDetalle, "#,##0") & ". Límite: " & Format$(MAX_FILAS_COMPARATIVO_DETALLE_SEGURIDAD, "#,##0") & ". Etapa: " & etapa & ". No se generará CSV ni archivo externo y no se usará base agrupada como fallback."
    End If
End Sub
Private Sub ValidarRangoBasePivotDetallada(ByVal ws As Worksheet, ByVal camposRequeridos As Variant)
    Dim lastRow As Long, campo As Variant
    lastRow = UltimaFilaConDatos(ws)
    If lastRow < 2 Then Err.Raise vbObjectError + 5222, "ValidarRangoBasePivotDetallada", "La hoja base requerida para tabla dinámica no tiene filas de datos. Hoja=" & ws.name
    For Each campo In camposRequeridos
        ColumnaEncabezadoHojaDetallada ws, CStr(campo)
    Next campo
End Sub
Private Function CrearPivotCacheRango(ByVal wb As Workbook, ByVal ws As Worksheet) As PivotCache
    Dim lastRow As Long, lastCol As Long, src As String
    On Error GoTo EH
    lastRow = UltimaFilaConDatos(ws)
    lastCol = UltimaColConDatos(ws)
    ValidarLimiteFilasComparativoDetalle Application.Max(0, lastRow - 1), "creando PivotCache"
    src = ws.Range(ws.Cells(1, 1), ws.Cells(lastRow, lastCol)).Address(ReferenceStyle:=xlR1C1, External:=True)
    Set CrearPivotCacheRango = wb.PivotCaches.Create(SourceType:=xlDatabase, SourceData:=src)
    CrearPivotCacheRango.MissingItemsLimit = xlMissingItemsNone
    Exit Function
EH:
    Err.Raise Err.Number, "CrearPivotCacheRango", _
        "No se pudo crear PivotCache desde " & ws.name & ". Filas=" & Application.Max(0, lastRow - 1) & " | Columnas=" & lastCol & " | Err.Number=" & Err.Number & " | Err.Description=" & Err.Description
End Function

Private Sub CrearTablasDinamicasDetalladas(ByVal wbOut As Workbook)
    On Error GoTo EH
    Dim etapaTD As String
    Dim loEjecAsig As ListObject
    Dim pcEjecAsig As PivotCache, pcComp As PivotCache
    Dim wsComp As Worksheet
    etapaTD = "validando bases detalladas para TD"
    Set loEjecAsig = ObtenerTablaBasePivotDetallada(wbOut, NOMBRE_HOJA_BASE_TD, NOMBRE_TABLA_BASE_TD, _
        Array("Origen", "Incluir_en_Informe", "Financiamiento", "Nivel_1", "Nivel_2", "Nivel_3", "MesNombre", "Ejecutado", "Asignado"))
    Set wsComp = wbOut.Worksheets(NOMBRE_HOJA_BASE_COMP)
    ValidarRangoBasePivotDetallada wsComp, Array("Financiamiento", "Nivel_1", "Nivel_2", "Nivel_3", "Ejecutado_Actual", "Ejecutado_Anterior_Actualizado")
    etapaTD = "creando PivotCache compartido tblBaseTDEjecAsigGG"
    Set pcEjecAsig = CrearPivotCacheTabla(wbOut, loEjecAsig)
    etapaTD = "creando PivotCache Base_Comparativo_Detalle"
    gOperacionComparativoDetalle = "creando PivotCache"
    Set pcComp = CrearPivotCacheRango(wbOut, wsComp)
    etapaTD = "creando TD_Ejecucion_Detalle"
    CrearPivotEjecucionDetallada wbOut, pcEjecAsig
    etapaTD = "creando TD_Ejec_Asig_Detalle"
    CrearPivotCombinadaDetallada wbOut, pcEjecAsig
    etapaTD = "creando TD_Comparativo_Anual"
    CrearPivotComparativoAnualDetalle wbOut, pcComp
    Exit Sub
EH:
    Err.Raise Err.Number, "CrearTablasDinamicasDetalladas", _
        "Falló etapa interna: " & etapaTD & _
        " | Err.Number=" & Err.Number & _
        " | Err.Description=" & Err.Description
End Sub
Private Sub CrearPivotEjecucionDetallada(ByVal wbOut As Workbook, ByVal pc As PivotCache)
    Dim ws As Worksheet, pt As PivotTable
    Set ws = CrearHojaLimpiaDetallada(wbOut, NOMBRE_HOJA_TD_EJEC)
    Set pt = pc.CreatePivotTable(TableDestination:=ws.Range("A3"), TableName:="ptEjecucionDetalleGG")
    ConfigurarPivotLiviano pt, pc
    ConfigurarCampoPivotDetallado pt, "Origen", xlPageField, 1
    FiltrarPivotCampoDetallado pt, "Origen", ORIGEN_EJECUCION
    If PivotFieldExisteDetallado(pt, "Incluir_en_Informe") Then
        ConfigurarCampoPivotDetallado pt, "Incluir_en_Informe", xlPageField, 2
        FiltrarPivotCampoDetallado pt, "Incluir_en_Informe", "SI"
    End If
    ConfigurarFilasClasificacion pt
    ConfigurarCampoPivotDetallado pt, "MesNombre", xlColumnField, 1
    OrdenarMesesPivotDetallado pt, "MesNombre"
    AgregarDataFieldDetallado pt, "Ejecutado", "Suma de Ejecutado", xlSum, "#,##0"
    AjustarColumnasLigero ws
End Sub
Private Sub CrearPivotCombinadaDetallada(ByVal wbOut As Workbook, ByVal pc As PivotCache)
    Dim ws As Worksheet, pt As PivotTable
    Set ws = CrearHojaLimpiaDetallada(wbOut, NOMBRE_HOJA_TD_COMBINADA)
    Set pt = pc.CreatePivotTable(TableDestination:=ws.Range("A3"), TableName:="ptEjecAsigDetalleGG")
    ConfigurarPivotLiviano pt, pc
    If PivotFieldExisteDetallado(pt, "Incluir_en_Informe") Then
        ConfigurarCampoPivotDetallado pt, "Incluir_en_Informe", xlPageField, 1
        FiltrarPivotCampoDetallado pt, "Incluir_en_Informe", "SI"
    End If
    ConfigurarFilasClasificacion pt
    AgregarDataFieldDetallado pt, "Ejecutado", "Suma de Ejecutado", xlSum, "#,##0"
    AgregarDataFieldDetallado pt, "Asignado", "Suma de Asignado", xlSum, "#,##0"
    AgregarFormulaPctEjecutadoAlLadoPivot pt
    AjustarVisualPrestSaludEjecAsigDetallado pt, "Suma de Asignado", "% Ejecutado"
    AjustarColumnasLigero ws
End Sub
Private Sub CrearPivotComparativoAnualDetalle(ByVal wbOut As Workbook, ByVal pc As PivotCache)
    Dim ws As Worksheet, pt As PivotTable
    Set ws = CrearHojaLimpiaDetallada(wbOut, NOMBRE_HOJA_TD_COMP)
    Set pt = pc.CreatePivotTable(TableDestination:=ws.Range("A3"), TableName:="ptComparativoAnualDetalleGG")
    ConfigurarPivotLiviano pt, pc
    pt.EnableDrilldown = True
    If PivotFieldExisteDetallado(pt, "Incluir_en_Informe") Then
        ConfigurarCampoPivotDetallado pt, "Incluir_en_Informe", xlPageField, 1
        FiltrarPivotCampoDetallado pt, "Incluir_en_Informe", "SI"
    End If
    ConfigurarFilasClasificacion pt
    AgregarDataFieldDetallado pt, "Ejecutado_Actual", "Suma de Ejecutado_Actual", xlSum, "#,##0"
    AgregarDataFieldDetallado pt, "Ejecutado_Anterior_Actualizado", "Suma de Ejecutado_Anterior_Actualizado", xlSum, "#,##0"
    AgregarFormulaPctVariacionAlLadoPivot pt
    AjustarColumnasLigero ws
End Sub
Private Function ObtenerTablaBasePivotDetallada(ByVal wbOut As Workbook, ByVal nombreHoja As String, ByVal nombreTabla As String, ByVal camposRequeridos As Variant) As ListObject
    On Error GoTo EH
    Dim ws As Worksheet
    Dim lo As ListObject
    Dim campo As Variant
    Set ws = wbOut.Worksheets(nombreHoja)
    Set lo = ws.ListObjects(nombreTabla)
    If lo.ListRows.count = 0 Then
        Err.Raise vbObjectError + 5220, "ObtenerTablaBasePivotDetallada", _
            "La tabla base requerida para tabla dinámica no tiene filas de datos. Tabla=" & nombreTabla & _
            " | Hoja=" & nombreHoja
    End If
    For Each campo In camposRequeridos
        If Not ListColumnExisteDetallada(lo, CStr(campo)) Then
            Err.Raise vbObjectError + 5221, "ObtenerTablaBasePivotDetallada", _
                "No existe el campo requerido para tabla dinámica. Tabla=" & nombreTabla & _
                " | Hoja=" & nombreHoja & _
                " | Campo=" & CStr(campo) & _
                " | Campos disponibles=" & CamposDisponiblesTablaDetallada(lo)
        End If
    Next campo
    Set ObtenerTablaBasePivotDetallada = lo
    Exit Function
EH:
    Err.Raise Err.Number, "ObtenerTablaBasePivotDetallada", _
        "No se pudo validar la tabla base para tabla dinámica. Tabla=" & nombreTabla & _
        " | Hoja=" & nombreHoja & _
        " | Err.Number=" & Err.Number & _
        " | Err.Description=" & Err.Description
End Function
Private Function ListColumnExisteDetallada(ByVal lo As ListObject, ByVal nombreCampo As String) As Boolean
    Dim lc As ListColumn
    For Each lc In lo.ListColumns
        If StrComp(lc.name, nombreCampo, vbBinaryCompare) = 0 Then
            ListColumnExisteDetallada = True
            Exit Function
        End If
    Next lc
End Function
Private Function CamposDisponiblesTablaDetallada(ByVal lo As ListObject) As String
    Dim lc As ListColumn
    Dim res As String
    For Each lc In lo.ListColumns
        If Len(res) > 0 Then res = res & ", "
        res = res & lc.name
    Next lc
    CamposDisponiblesTablaDetallada = res
End Function
Private Function CrearPivotCacheTabla(ByVal wb As Workbook, ByVal lo As ListObject) As PivotCache
    Dim src As String
    Dim n1 As Long
    Dim d1 As String
    Dim n2 As Long
    Dim d2 As String
    On Error GoTo EH_NOMBRE
    src = lo.name
    Set CrearPivotCacheTabla = wb.PivotCaches.Create(SourceType:=xlDatabase, SourceData:=src)
    Exit Function
EH_NOMBRE:
    n1 = Err.Number
    d1 = Err.Description
    Err.Clear
    On Error GoTo EH_RANGO
    src = lo.Range.Address(ReferenceStyle:=xlR1C1, External:=True)
    Set CrearPivotCacheTabla = wb.PivotCaches.Create(SourceType:=xlDatabase, SourceData:=src)
    Exit Function
EH_RANGO:
    n2 = Err.Number
    d2 = Err.Description
    Err.Raise n2, "CrearPivotCacheTabla", _
        "No se pudo crear PivotCache. Tabla=" & lo.name & _
        " | Hoja=" & lo.parent.name & _
        " | Rango=" & lo.Range.Address(False, False) & _
        " | Filas=" & lo.Range.Rows.count & _
        " | Columnas=" & lo.Range.Columns.count & _
        " | Primer intento con nombre falló: " & n1 & " - " & d1 & _
        " | Segundo intento falló: " & n2 & " - " & d2
End Function
Private Sub ConfigurarPivotLiviano(ByVal pt As PivotTable, ByVal pc As PivotCache)
    On Error Resume Next
    pc.MissingItemsLimit = xlMissingItemsNone
    pt.SaveData = True
    pt.EnableDrilldown = True
    pt.HasAutoFormat = False
    pt.ManualUpdate = False
    On Error GoTo 0
End Sub
Private Sub ConfigurarFilasClasificacion(ByVal pt As PivotTable)
    ConfigurarCampoPivotDetallado pt, "Financiamiento", xlRowField, 1
    ConfigurarCampoPivotDetallado pt, "Nivel_1", xlRowField, 2
    ConfigurarCampoPivotDetallado pt, "Nivel_2", xlRowField, 3
    ConfigurarCampoPivotDetallado pt, "Nivel_3", xlRowField, 4
End Sub
Private Sub ConfigurarCampoPivotDetallado(ByVal pt As PivotTable, ByVal nombreCampo As String, ByVal orientacion As XlPivotFieldOrientation, ByVal posicion As Long)
    On Error GoTo EH
    If Not PivotFieldExisteDetallado(pt, nombreCampo) Then
        Err.Raise vbObjectError + 5230, "ConfigurarCampoPivotDetallado", _
            "No existe el campo de tabla dinámica a configurar. Campo=" & nombreCampo & _
            " | Campos disponibles=" & CamposDisponiblesPivotDetallado(pt)
    End If
    With pt.PivotFields(nombreCampo)
        .Orientation = orientacion
        .Position = posicion
    End With
    Exit Sub
EH:
    Err.Raise Err.Number, "ConfigurarCampoPivotDetallado", _
        "No se pudo configurar campo de tabla dinámica. Campo=" & nombreCampo & _
        " | Campos disponibles=" & CamposDisponiblesPivotDetallado(pt) & _
        " | Err.Number=" & Err.Number & _
        " | Err.Description=" & Err.Description
End Sub
Private Sub FiltrarPivotCampoDetallado(ByVal pt As PivotTable, ByVal nombreCampo As String, ByVal valor As String)
    On Error GoTo EH
    If Not PivotFieldExisteDetallado(pt, nombreCampo) Then
        Err.Raise vbObjectError + 5231, "FiltrarPivotCampoDetallado", _
            "No existe el campo de tabla dinámica a filtrar. Campo=" & nombreCampo & _
            " | Valor=" & valor & _
            " | Campos disponibles=" & CamposDisponiblesPivotDetallado(pt)
    End If
    With pt.PivotFields(nombreCampo)
        .ClearAllFilters
        .CurrentPage = valor
    End With
    Exit Sub
EH:
    Err.Raise Err.Number, "FiltrarPivotCampoDetallado", _
        "No se pudo filtrar campo de tabla dinámica. Campo=" & nombreCampo & _
        " | Valor=" & valor & _
        " | Campos disponibles=" & CamposDisponiblesPivotDetallado(pt) & _
        " | Err.Number=" & Err.Number & _
        " | Err.Description=" & Err.Description
End Sub
Private Sub OrdenarMesesPivotDetallado(ByVal pt As PivotTable, ByVal campoMesNombre As String)
    On Error Resume Next
    Dim meses As Variant, i As Long
    meses = MesesES()
    For i = LBound(meses) To UBound(meses)
        pt.PivotFields(campoMesNombre).PivotItems(CStr(meses(i))).Position = i + 1
    Next i
    On Error GoTo 0
End Sub
Private Sub AgregarDataFieldDetallado(ByVal pt As PivotTable, ByVal sourceFieldName As String, ByVal caption As String, ByVal funcion As XlConsolidationFunction, ByVal formatoNumero As String)
    On Error GoTo EH
    Dim pf As PivotField
    If Not PivotFieldExisteDetallado(pt, sourceFieldName) Then
        Err.Raise vbObjectError + 5232, "AgregarDataFieldDetallado", _
            "No existe el campo de origen para agregar a valores. Campo=" & sourceFieldName & _
            " | Caption=" & caption & _
            " | Campos disponibles=" & CamposDisponiblesPivotDetallado(pt)
    End If
    Set pf = pt.AddDataField(pt.PivotFields(sourceFieldName), caption, funcion)
    FormatearDataField pf, formatoNumero
    Exit Sub
EH:
    Err.Raise Err.Number, "AgregarDataFieldDetallado", _
        "No se pudo agregar campo a valores de tabla dinámica. Campo=" & sourceFieldName & _
        " | Caption=" & caption & _
        " | Campos disponibles=" & CamposDisponiblesPivotDetallado(pt) & _
        " | Err.Number=" & Err.Number & _
        " | Err.Description=" & Err.Description
End Sub

Private Function NormalizarTextoPrest(ByVal v As Variant) As String
    Dim s As String
    If IsError(v) Or IsNull(v) Or IsEmpty(v) Then
        s = vbNullString
    Else
        s = CStr(v)
    End If
    s = UCase$(Trim$(Replace(s, Chr$(160), " ")))
    s = Replace(s, ".", "")
    s = Replace(s, "Á", "A"): s = Replace(s, "À", "A"): s = Replace(s, "Â", "A"): s = Replace(s, "Ä", "A")
    s = Replace(s, "É", "E"): s = Replace(s, "È", "E"): s = Replace(s, "Ê", "E"): s = Replace(s, "Ë", "E")
    s = Replace(s, "Í", "I"): s = Replace(s, "Ì", "I"): s = Replace(s, "Î", "I"): s = Replace(s, "Ï", "I")
    s = Replace(s, "Ó", "O"): s = Replace(s, "Ò", "O"): s = Replace(s, "Ô", "O"): s = Replace(s, "Ö", "O")
    s = Replace(s, "Ú", "U"): s = Replace(s, "Ù", "U"): s = Replace(s, "Û", "U"): s = Replace(s, "Ü", "U")
    Do While InStr(1, s, "  ", vbBinaryCompare) > 0
        s = Replace(s, "  ", " ")
    Loop
    NormalizarTextoPrest = s
End Function

Private Function EsPrestSalud(ByVal v As Variant) As Boolean
    Dim s As String
    s = NormalizarTextoPrest(v)
    EsPrestSalud = (s = "PREST SALUD" Or s = "PRESTACIONES DE SALUD" Or InStr(1, s, "PREST SALUD", vbBinaryCompare) > 0 Or InStr(1, s, "PRESTACIONES DE SALUD", vbBinaryCompare) > 0)
End Function

Private Sub AjustarVisualPrestSaludEjecAsigDetallado(ByVal pt As PivotTable, ByVal captionAsignado As String, ByVal encabezadoPct As String)
    On Error GoTo EH
    Dim rng As Range, ws As Worksheet, dfAsig As PivotField, pctHeader As Range
    Dim colPct As Long, ultimaFila As Long, fila As Long, filasAfectadas As Long, celdasAsig As Long, celdasPct As Long
    Dim enPrest As Boolean, filaPrest As Long, txt As String, inferior As Boolean
    Set rng = pt.TableRange1
    If rng Is Nothing Then Exit Sub
    Set ws = rng.Worksheet
    ultimaFila = rng.row + rng.Rows.count - 1
    Set dfAsig = pt.PivotFields(captionAsignado)
    Set pctHeader = BuscarCeldaExactaEnRango(ws.Range(ws.Cells(rng.row, rng.Column), ws.Cells(ultimaFila, rng.Column + rng.Columns.count)), encabezadoPct)
    If Not pctHeader Is Nothing Then colPct = pctHeader.Column
    For fila = rng.row To ultimaFila
        If IsError(ws.Cells(fila, rng.Column).value) Then
            txt = vbNullString
        Else
            txt = CStr(ws.Cells(fila, rng.Column).value)
        End If
        inferior = False
        If EsPrestSalud(txt) Then
            enPrest = True: filaPrest = fila
        ElseIf enPrest Then
            If Len(NormalizarTextoPrest(txt)) > 0 And ws.Cells(fila, rng.Column).IndentLevel = 0 Then
                enPrest = False
            ElseIf fila > filaPrest Then
                inferior = True
            End If
        End If
        If inferior Then
            If Not dfAsig Is Nothing Then
                If Not dfAsig.DataRange Is Nothing And Not Intersect(ws.Rows(fila), dfAsig.DataRange) Is Nothing Then
                    Intersect(ws.Rows(fila), dfAsig.DataRange).NumberFormat = """0""": celdasAsig = celdasAsig + 1
                End If
            End If
            If colPct > 0 Then ws.Cells(fila, colPct).ClearContents: celdasPct = celdasPct + 1
            filasAfectadas = filasAfectadas + 1
        End If
    Next fila
    pt.PreserveFormatting = True
    Debug.Print "AjustarVisualPrestSaludEjecAsigDetallado | TD=" & pt.name & " | Prest encontrado=" & CStr(filaPrest > 0) & " | Fila Prest=" & filaPrest & " | Filas afectadas=" & filasAfectadas & " | Celdas Asignado 0=" & celdasAsig & " | Celdas % en blanco=" & celdasPct
    Exit Sub
EH:
    Debug.Print "AjustarVisualPrestSaludEjecAsigDetallado ERROR | TD=" & pt.name & " | Fila=" & fila & " | Texto=" & txt & " | Prest encontrado=" & CStr(filaPrest > 0) & " | Filas afectadas=" & filasAfectadas & " | Err=" & Err.Number & " - " & Err.Description
    Err.Raise Err.Number, "AjustarVisualPrestSaludEjecAsigDetallado", Err.Description
End Sub

Private Sub AgregarFormulaPctEjecutadoAlLadoPivot(ByVal pt As PivotTable)
    On Error GoTo EH
    AgregarFormulaPorcentajeAlLadoPivot pt, _
        "Suma de Ejecutado", _
        "Suma de Asignado", _
        "% Ejecutado", _
        "=IF({DEN}=0,"""",{NUM}/{DEN})"
    Exit Sub
EH:
    Err.Raise Err.Number, "AgregarFormulaPctEjecutadoAlLadoPivot", _
        "No se pudo agregar la columna lateral % Ejecutado para la TD " & pt.name & _
        " | Err.Number=" & Err.Number & _
        " | Err.Description=" & Err.Description
End Sub
Private Sub AgregarFormulaPctVariacionAlLadoPivot(ByVal pt As PivotTable)
    On Error GoTo EH
    AgregarFormulaPorcentajeAlLadoPivot pt, _
        "Suma de Ejecutado_Actual", _
        "Suma de Ejecutado_Anterior_Actualizado", _
        "% Variación", _
        "=IF({DEN}=0,"""",({NUM}-{DEN})/{DEN})"
    Exit Sub
EH:
    Err.Raise Err.Number, "AgregarFormulaPctVariacionAlLadoPivot", _
        "No se pudo agregar la columna lateral % Variación para la TD " & pt.name & _
        " | Err.Number=" & Err.Number & _
        " | Err.Description=" & Err.Description
End Sub
Private Sub AgregarFormulaPorcentajeAlLadoPivot(ByVal pt As PivotTable, ByVal encabezadoNumerador As String, ByVal encabezadoDenominador As String, ByVal encabezadoSalida As String, ByVal plantillaFormula As String)
    On Error GoTo EH
    Dim rngPivot As Range
    Dim celdaNumeradorEnc As Range
    Dim celdaDenominadorEnc As Range
    Dim ws As Worksheet
    Dim filaEncabezado As Long
    Dim primeraFilaDatos As Long
    Dim ultimaFilaDatos As Long
    Dim columnaSalida As Long
    Dim formulaR1C1 As String
    Dim offsetNumerador As Long
    Dim offsetDenominador As Long
    Set rngPivot = pt.TableRange1
    Set ws = rngPivot.Worksheet
    Set celdaNumeradorEnc = BuscarCeldaExactaEnRango(rngPivot, encabezadoNumerador)
    Set celdaDenominadorEnc = BuscarCeldaExactaEnRango(rngPivot, encabezadoDenominador)
    If celdaNumeradorEnc Is Nothing Or celdaDenominadorEnc Is Nothing Then
        Err.Raise vbObjectError + 5233, "AgregarFormulaPorcentajeAlLadoPivot", _
            "No se encontraron los encabezados de valores requeridos en la TD " & pt.name & _
            " | Numerador=" & encabezadoNumerador & _
            " | Denominador=" & encabezadoDenominador
    End If
    filaEncabezado = celdaNumeradorEnc.row
    If celdaDenominadorEnc.row > filaEncabezado Then filaEncabezado = celdaDenominadorEnc.row
    primeraFilaDatos = filaEncabezado + 1
    ultimaFilaDatos = rngPivot.row + rngPivot.Rows.count - 1
    columnaSalida = rngPivot.Column + rngPivot.Columns.count
    With ws.Range(ws.Cells(rngPivot.row, columnaSalida), ws.Cells(ultimaFilaDatos, columnaSalida))
        .Clear
        .NumberFormat = "General"
    End With
    ws.Cells(filaEncabezado, columnaSalida).value = encabezadoSalida
    ws.Cells(filaEncabezado, columnaSalida).Font.Bold = True
    If primeraFilaDatos <= ultimaFilaDatos Then
        offsetNumerador = celdaNumeradorEnc.Column - columnaSalida
        offsetDenominador = celdaDenominadorEnc.Column - columnaSalida
        formulaR1C1 = Replace(plantillaFormula, "{NUM}", ReferenciaR1C1RelativaColumna(offsetNumerador))
        formulaR1C1 = Replace(formulaR1C1, "{DEN}", ReferenciaR1C1RelativaColumna(offsetDenominador))
        With ws.Range(ws.Cells(primeraFilaDatos, columnaSalida), ws.Cells(ultimaFilaDatos, columnaSalida))
            .formulaR1C1 = formulaR1C1
            .NumberFormat = "0.0%"
        End With
    End If
    Exit Sub
EH:
    Err.Raise Err.Number, "AgregarFormulaPorcentajeAlLadoPivot", _
        "No se pudo agregar fórmula lateral de porcentaje. TD=" & pt.name & _
        " | Encabezado salida=" & encabezadoSalida & _
        " | Err.Number=" & Err.Number & _
        " | Err.Description=" & Err.Description
End Sub
Private Function ReferenciaR1C1RelativaColumna(ByVal offsetColumna As Long) As String
    If offsetColumna = 0 Then
        ReferenciaR1C1RelativaColumna = "RC"
    Else
        ReferenciaR1C1RelativaColumna = "RC[" & CStr(offsetColumna) & "]"
    End If
End Function
Private Function BuscarCeldaExactaEnRango(ByVal rng As Range, ByVal texto As String) As Range
    On Error GoTo EH
    Set BuscarCeldaExactaEnRango = rng.find(What:=texto, After:=rng.Cells(rng.Cells.count), LookIn:=xlValues, LookAt:=xlWhole, SearchOrder:=xlByRows, SearchDirection:=xlNext, MatchCase:=False)
    Exit Function
EH:
    Set BuscarCeldaExactaEnRango = Nothing
End Function
Private Sub AsegurarCampoCalculadoPctEjecutadoDetalle(ByVal pt As PivotTable)
    Debug.Print "AsegurarCampoCalculadoPctEjecutadoDetalle: sin uso; % Ejecutado se agrega como fórmula lateral fuera de la tabla dinámica."
End Sub
Private Sub AsegurarCampoCalculadoPctVariacionDetalle(ByVal pt As PivotTable)
    Debug.Print "AsegurarCampoCalculadoPctVariacionDetalle: sin uso; % Variación se agrega como fórmula lateral fuera de la tabla dinámica."
End Sub
Private Function PivotFieldExisteDetallado(ByVal pt As PivotTable, ByVal nombreCampo As String) As Boolean
    Dim pf As PivotField
    For Each pf In pt.PivotFields
        If StrComp(pf.name, nombreCampo, vbBinaryCompare) = 0 Then
            PivotFieldExisteDetallado = True
            Exit Function
        End If
    Next pf
End Function
Private Function CamposDisponiblesPivotDetallado(ByVal pt As PivotTable) As String
    On Error GoTo EH
    Dim pf As PivotField
    Dim res As String
    For Each pf In pt.PivotFields
        If Len(res) > 0 Then res = res & ", "
        res = res & pf.name
    Next pf
    CamposDisponiblesPivotDetallado = res
    Exit Function
EH:
    CamposDisponiblesPivotDetallado = "(no se pudieron leer los campos disponibles: " & Err.Number & " - " & Err.Description & ")"
End Function
Private Sub FormatearDataField(ByVal pf As PivotField, ByVal formato As String)
    On Error GoTo EH
    pf.NumberFormat = formato
    Exit Sub
EH:
    Err.Raise Err.Number, "FormatearDataField", _
        "No se pudo aplicar formato al campo de valores. Campo=" & pf.name & _
        " | Formato=" & formato & _
        " | Err.Number=" & Err.Number & _
        " | Err.Description=" & Err.Description
End Sub
Private Function CrearHojaLimpiaDetallada(ByVal wb As Workbook, ByVal nombreHoja As String) As Worksheet
    Application.DisplayAlerts = False
    On Error Resume Next
    wb.Worksheets(nombreHoja).Delete
    On Error GoTo 0
    Application.DisplayAlerts = True
    Set CrearHojaLimpiaDetallada = wb.Worksheets.Add(After:=wb.Worksheets(wb.Worksheets.count))
    CrearHojaLimpiaDetallada.name = nombreHoja
End Function
Private Function ValorResumenControl(ByVal wb As Workbook, ByVal etiqueta As String) As Variant
    Dim ws As Worksheet, lastRow As Long, r As Long
    Set ws = wb.Worksheets(NOMBRE_HOJA_RESUMEN_CONTROL)
    lastRow = UltimaFilaConDatos(ws)
    For r = 1 To lastRow
        If StrComp(Trim$(TextoSeguro(ws.Cells(r, 1).Value2)), etiqueta, vbTextCompare) = 0 Then
            ValorResumenControl = ws.Cells(r, 2).Value2
            Exit Function
        End If
    Next r
    Err.Raise vbObjectError + 5612, "ValorResumenControl", "No se encontr la etiqueta '" & etiqueta & "' en " & NOMBRE_HOJA_RESUMEN_CONTROL & "."
End Function
Private Function NombreHojaUnico(ByVal wb As Workbook, ByVal baseName As String) As String
    Dim candidato As String, i As Long
    candidato = Left$(baseName, 31)
    Do While HojaExisteEnWorkbook(wb, candidato)
        i = i + 1
        candidato = Left$(baseName, 27) & "_" & Format$(i, "00")
    Loop
    NombreHojaUnico = candidato
End Function
Private Function HojaExisteEnWorkbook(ByVal wb As Workbook, ByVal nombreHoja As String) As Boolean
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = wb.Worksheets(nombreHoja)
    HojaExisteEnWorkbook = Not ws Is Nothing
    On Error GoTo 0
End Function

Private Sub CrearResumenControlDetallado(ByVal wbOut As Workbook, ByVal resumen As Object, ByVal archivoEjec As String, ByVal archivoAsignados As String, ByVal archivoEjecComparativo As String, ByVal archivoCod As String, ByVal anio As Long, ByVal mesCierre As Long, ByVal rutaFinal As String, ByVal cantidadExcluidas As Long, ByVal filasBaseCompEstimadas As Long)
    Dim ws As Worksheet
    Set ws = CrearHojaLimpiaDetallada(wbOut, NOMBRE_HOJA_RESUMEN_CONTROL)
    ws.Range("A1").value = "Resumen control TD detallada GG"
    ws.Range("A1").Font.Bold = True
    ws.Range("A1").Font.Size = 14
    ws.Range("A3:B50").Font.name = "Calibri"
    ws.Range("A3").value = "Año": ws.Range("B3").value = anio
    ws.Range("A4").value = "Mes cierre": ws.Range("B4").value = mesCierre
    ws.Range("A5").value = "Archivo ejecuciones actual": ws.Range("B5").value = archivoEjec
    ws.Range("A6").value = "Archivo asignados actual": ws.Range("B6").value = archivoAsignados
    ws.Range("A7").value = "Archivo ejecuciones comparativo": ws.Range("B7").value = archivoEjecComparativo
    ws.Range("A8").value = "Archivo salida": ws.Range("B8").value = rutaFinal
    ws.Range("A9").value = "Archivo codiguera": ws.Range("B9").value = archivoCod
    ws.Range("A11").value = "Total Ejecutado incluido": ws.Range("B11").value = CDbl(resumen("total_ejecutado_incluido"))
    ws.Range("A12").value = "Total Asignado incluido": ws.Range("B12").value = CDbl(resumen("total_asignado_incluido"))
    ws.Range("A13").value = "Total Ejecutado actual para comparativo": ws.Range("B13").value = CDbl(resumen("total_comp_actual"))
    ws.Range("A14").value = "Total Ejecutado anterior original": ws.Range("B14").value = CDbl(resumen("total_comp_anterior_original"))
    ws.Range("A15").value = "Total Ejecutado anterior actualizado": ws.Range("B15").value = CDbl(resumen("total_comp_anterior_actualizado"))
    ws.Range("A17").value = "Cantidad líneas ejecución leídas": ws.Range("B17").value = CLng(resumen("ejec_leidas"))
    ws.Range("A18").value = "Cantidad líneas ejecución incluidas": ws.Range("B18").value = CLng(resumen("ejec_incluidas"))
    ws.Range("A19").value = "Cantidad líneas ejecución no incluidas": ws.Range("B19").value = CLng(resumen("ejec_no_incluidas"))
    ws.Range("A20").value = "Cantidad líneas ejecución con llave no encontrada": ws.Range("B20").value = CLng(resumen("ejec_llave_no_encontrada"))
    ws.Range("A21").value = "Cantidad líneas asignados leídas": ws.Range("B21").value = CLng(resumen("asig_leidas"))
    ws.Range("A22").value = "Cantidad líneas asignados incluidas": ws.Range("B22").value = CLng(resumen("asig_incluidas"))
    ws.Range("A23").value = "Cantidad líneas asignados no incluidas": ws.Range("B23").value = CLng(resumen("asig_no_incluidas"))
    ws.Range("A24").value = "Cantidad líneas asignados con llave no encontrada": ws.Range("B24").value = CLng(resumen("asig_llave_no_encontrada"))
    ws.Range("A25").value = "Cantidad líneas comparativo anterior leídas": ws.Range("B25").value = CLng(resumen("comp_ant_leidas"))
    ws.Range("A26").value = "Cantidad líneas comparativo anterior incluidas": ws.Range("B26").value = CLng(resumen("comp_ant_incluidas"))
    ws.Range("A27").value = "Cantidad líneas comparativo anterior no incluidas": ws.Range("B27").value = CLng(resumen("comp_ant_no_incluidas"))
    ws.Range("A28").value = "Cantidad líneas comparativo anterior con llave no encontrada": ws.Range("B28").value = CLng(resumen("comp_ant_llave_no_encontrada"))
    ws.Range("A30").value = "Detalle compacto de líneas excluidas": ws.Range("B30").value = NOMBRE_HOJA_CONTROL_NO_INCLUIDAS
    ws.Range("A31").value = "Cantidad líneas excluidas registradas": ws.Range("B31").value = cantidadExcluidas
    ws.Range("A32").value = "Advertencia líneas excluidas": ws.Range("B32").value = IIf((CLng(resumen("ejec_no_incluidas")) + CLng(resumen("asig_no_incluidas")) + CLng(resumen("comp_ant_no_incluidas"))) > MAX_FILAS_CONTROL_NO_INCLUIDAS, "Control_No_Incluidas muestra solo las primeras " & MAX_FILAS_CONTROL_NO_INCLUIDAS & " filas; los contadores del resumen son totales.", "Control_No_Incluidas contiene todas las líneas excluidas registradas.")
    ws.Range("A33").value = "Filas Base_Detalle_Ejecuciones": ws.Range("B33").value = FilasDatosHojaDetallada(wbOut.Worksheets(NOMBRE_HOJA_BASE_EJEC))
    ws.Range("A34").value = "Filas Base_Detalle_Asignados": ws.Range("B34").value = FilasDatosHojaDetallada(wbOut.Worksheets(NOMBRE_HOJA_BASE_ASIG))
    ws.Range("A35").value = "Filas Base_TD_Ejec_Asig": ws.Range("B35").value = FilasDatosHojaDetallada(wbOut.Worksheets(NOMBRE_HOJA_BASE_TD))
    ws.Range("A36").value = "Base_Comparativo_Detalle interna": ws.Range("B36").value = "SI"
    ws.Range("A37").value = "Filas Base_Comparativo_Detalle": ws.Range("B37").value = FilasDatosHojaDetallada(wbOut.Worksheets(NOMBRE_HOJA_BASE_COMP))
    ws.Range("A38").value = "Filas Base_TD_Comparativo_Agrupada": ws.Range("B38").value = FilasDatosHojaDetallada(wbOut.Worksheets(NOMBRE_HOJA_BASE_COMP_AGR))
    ws.Range("A39").value = "Fuente TD Ejecución": ws.Range("B39").value = NOMBRE_TABLA_BASE_TD
    ws.Range("A40").value = "Fuente TD Ejec/Asig": ws.Range("B40").value = NOMBRE_TABLA_BASE_TD
    ws.Range("A41").value = "Fuente TD Comparativo": ws.Range("B41").value = NOMBRE_HOJA_BASE_COMP
    ws.Range("A42").value = "Base_Comparativo_Detalle generada": ws.Range("B42").value = IIf(GENERAR_BASE_COMPARATIVO_DETALLE, "SI", "NO")
    ws.Range("A43").value = "Archivo externo comparativo": ws.Range("B43").value = "NO"
    ws.Range("A44").value = "CSV externo": ws.Range("B44").value = "NO"
    ws.Range("A45").value = "Pivot SaveData": ws.Range("B45").value = "Sí"
    ws.Range("A46").value = "TD_Comparativo_Anual usa Base_TD_Comparativo_Agrupada": ws.Range("B46").value = "NO"
    ws.Range("A47").value = "Drilldown comparativo": ws.Range("B47").value = "nativo Excel"
    ws.Range("A48").value = "EnableDrilldown": ws.Range("B48").value = True
    ws.Range("A49").value = "Límite seguridad filas comparativo detalle": ws.Range("B49").value = MAX_FILAS_COMPARATIVO_DETALLE_SEGURIDAD
    ws.Range("A50").value = "Filas Base_Comparativo_Detalle estimadas": ws.Range("B50").value = filasBaseCompEstimadas
    ws.Range("B11:B15").NumberFormat = "#,##0"
    ws.Columns("A:B").AutoFit
End Sub
Private Function GuardarReporteDetalladoGG(ByVal wbOut As Workbook, ByVal anio As Long, ByVal mesNum As Long) As String
    Dim carpetaSalida As String
    Dim fileName As String
    Dim ruta As String
    Dim fechaReporte As Date
    On Error GoTo EH
    fechaReporte = DateSerial(anio, mesNum + 1, 0)
    carpetaSalida = RutaMesReportesGeneradosGG(anio, mesNum)
    fileName = "Informe_GG_Base_Detallada_" & anio & "_" & Format$(mesNum, "00") & "_" & Format$(Now, "yyyymmdd_hhnn") & ".xlsb"
    ruta = CombinarRuta(carpetaSalida, fileName)
    wbOut.SaveAs fileName:=ruta, FileFormat:=xlExcel12
    GuardarReporteDetalladoGG = ruta
    Exit Function
EH:
    Err.Raise Err.Number, "GuardarReporteDetalladoGG", "Error guardando archivo detallado: " & Err.Description & " | Fecha: " & Format$(fechaReporte, "yyyy-mm-dd") & " | Ruta: " & ruta
End Function
Private Function EncabezadosBaseTDDetallada() As Variant
    EncabezadosBaseTDDetallada = Array("Origen", "ArchivoOrigen", "HojaOrigen", "FilaOrigen", "Año", "MesNum", "MesNombre", "FechaValor", "Clave Llave presupuestal", "Financiamiento", "Nivel_1", "Nivel_2", "Nivel_3", "Finac", "Der-F", "PG", "Spg", "Proy", "Rubro", "R. Aux", "UE", "Dep", "Obra", "Der. Obra", "Serv", "SNIIP", "Ejecutado", "Asignado", "ImporteMN", "Incluir_en_Informe")
End Function
Private Function EncabezadosBaseComparativoDetallada() As Variant
    EncabezadosBaseComparativoDetallada = Array("PeriodoComparativo", "Origen", "ArchivoOrigen", "HojaOrigen", "FilaOrigen", "AñoOrigen", "AñoDestino", "MesNum", "MesNombre", "FechaValor", "Clave Llave presupuestal", "Financiamiento", "Nivel_1", "Nivel_2", "Nivel_3", "Finac", "Der-F", "PG", "Spg", "Proy", "Rubro", "R. Aux", "UE", "Dep", "Obra", "Der. Obra", "Serv", "SNIIP", "ImporteOriginalMN", "TipoIndice", "ArchivoIndice", "PeriodoIndiceBase", "ValorIndiceBase", "PeriodoIndiceDestino", "ValorIndiceDestino", "FactorActualizacion", "ImporteActualizadoMN", "Ejecutado_Actual", "Ejecutado_Anterior_Actualizado", "Incluir_en_Informe")
End Function
Private Function EncabezadosBaseEjecucionAgrupada() As Variant
    EncabezadosBaseEjecucionAgrupada = Array("Financiamiento", "Nivel_1", "Nivel_2", "Nivel_3", "MesNum", "MesNombre", "Ejecutado")
End Function
Private Function EncabezadosBaseEjecAsigAgrupada() As Variant
    EncabezadosBaseEjecAsigAgrupada = Array("Financiamiento", "Nivel_1", "Nivel_2", "Nivel_3", "Ejecutado", "Asignado", "PctEjecutado")
End Function
Private Function EncabezadosBaseComparativoAgrupada() As Variant
    EncabezadosBaseComparativoAgrupada = Array("Financiamiento", "Nivel_1", "Nivel_2", "Nivel_3", "Ejecutado_Actual", "Ejecutado_Anterior_Actualizado", "PctVariacion")
End Function
Private Function EncabezadosControlNoIncluidas() As Variant
    EncabezadosControlNoIncluidas = Array("Origen", "ArchivoOrigen", "HojaOrigen", "FilaOrigen", "Año", "MesNum", "MesNombre", "Clave Llave presupuestal", "MotivoExclusion", "Incluir_en_Informe", "Financiamiento", "Nivel_1", "Nivel_2", "Nivel_3", "ImporteMN", "Ejecutado", "Asignado")
End Function
Private Sub EscribirEncabezados(ByVal ws As Worksheet, ByVal headers As Variant)
    ws.Range(ws.Cells(1, 1), ws.Cells(1, UBound(headers) + 1)).Value2 = headers
    ws.Rows(1).Font.Bold = True
End Sub
Private Function EncabezadosPrefijados(ByRef arr As Variant, ByVal prefijo As String) As Variant
    Dim res() As Variant
    Dim j As Long
    ReDim res(0 To UBound(arr, 2) - 1)
    For j = 1 To UBound(arr, 2)
        res(j - 1) = NombreEncabezadoUnico(prefijo & TextoSeguro(arr(1, j)), res, j - 1)
    Next j
    EncabezadosPrefijados = res
End Function
Private Function NombreEncabezadoUnico(ByVal candidato As String, ByRef existentes As Variant, ByVal cantidadExistentes As Long) As String
    Dim base As String, actual As String, suf As Long, i As Long, existe As Boolean
    base = LimpiarTexto(candidato)
    If Len(base) = 0 Then base = "Columna"
    actual = base
    suf = 1
    Do
        existe = False
        For i = 0 To cantidadExistentes - 1
            If StrComp(CStr(existentes(i)), actual, vbTextCompare) = 0 Then existe = True: Exit For
        Next i
        If Not existe Then Exit Do
        suf = suf + 1
        actual = base & "_" & CStr(suf)
    Loop
    NombreEncabezadoUnico = actual
End Function
Private Function UnirEncabezados(ByVal baseHeaders As Variant, ByVal pref As Variant) As Variant
    Dim total As Long, res() As Variant, i As Long, p As Long
    total = UBound(baseHeaders) + 1 + UBound(pref) + 1
    ReDim res(0 To total - 1)
    p = 0
    For i = LBound(baseHeaders) To UBound(baseHeaders): res(p) = baseHeaders(i): p = p + 1: Next i
    For i = LBound(pref) To UBound(pref): res(p) = pref(i): p = p + 1: Next i
    UnirEncabezados = res
End Function
Private Function ObtenerColumnaDetallada(ByVal headers As Object, ByVal aliases As Variant) As Long
    Dim i As Long, k As String
    For i = LBound(aliases) To UBound(aliases)
        k = LimpiarTexto(LCase$(CStr(aliases(i))))
        If headers.Exists(k) Then ObtenerColumnaDetallada = CLng(headers(k)): Exit Function
    Next i
End Function
Private Function ValorMatriz(ByRef arr As Variant, ByVal fila As Long, ByVal col As Long) As Variant
    On Error GoTo EH
    If col <= 0 Then
        ValorMatriz = Empty
    ElseIf fila < LBound(arr, 1) Or fila > UBound(arr, 1) Or col < LBound(arr, 2) Or col > UBound(arr, 2) Then
        ValorMatriz = Empty
    Else
        ValorMatriz = arr(fila, col)
    End If
    Exit Function

EH:
    ValorMatriz = Empty
End Function
Private Function ValorMatrizSeguroParaExcel(ByRef arr As Variant, ByVal fila As Long, ByVal col As Long) As Variant
    ValorMatrizSeguroParaExcel = ValorSeguroParaExcel(ValorMatriz(arr, fila, col))
End Function
Private Function ValorSeguroParaSalida(ByVal valor As Variant) As Variant
    ValorSeguroParaSalida = ValorSeguroParaExcel(valor)
End Function
Private Function ValorSeguroParaExcel(ByVal valor As Variant) As Variant
    On Error GoTo EH

    If IsError(valor) Then
        ValorSeguroParaExcel = ""
    ElseIf IsNull(valor) Then
        ValorSeguroParaExcel = ""
    ElseIf IsEmpty(valor) Then
        ValorSeguroParaExcel = ""
    ElseIf IsObject(valor) Then
        ValorSeguroParaExcel = ""
    ElseIf IsArray(valor) Then
        ValorSeguroParaExcel = ""
    ElseIf VarType(valor) = vbDate Then
        ValorSeguroParaExcel = CDbl(valor)
    ElseIf VarType(valor) = vbString Then
        ValorSeguroParaExcel = TextoLimitadoParaExcel(CStr(valor))
    ElseIf IsNumeric(valor) Then
        ValorSeguroParaExcel = NumeroSeguroParaExcel(valor)
    Else
        ValorSeguroParaExcel = TextoLimitadoParaExcel(CStr(valor))
    End If
    Exit Function

EH:
    Dim n As Long, d As String, src As String
    n = Err.Number
    d = Err.Description
    src = Err.source
    On Error Resume Next
    ValorSeguroParaExcel = TextoLimitadoParaExcel(CStr(valor))
    If Err.Number <> 0 Then ValorSeguroParaExcel = ""
End Function
Private Function NumeroSeguroParaExcel(ByVal valor As Variant) As Variant
    On Error GoTo EH
    Dim numero As Double
    numero = CDbl(valor)
    If Abs(numero) > 9.99999999999999E+307 Then
        NumeroSeguroParaExcel = CStr(valor)
    Else
        NumeroSeguroParaExcel = numero
    End If
    Exit Function

EH:
    NumeroSeguroParaExcel = TextoLimitadoParaExcel(CStr(valor))
End Function
Private Function TextoLimitadoParaExcel(ByVal texto As String) As String
    If Len(texto) > 32767 Then
        TextoLimitadoParaExcel = Left$(texto, 32767)
    Else
        TextoLimitadoParaExcel = texto
    End If
End Function
Private Function TypeNameSeguro(ByVal valor As Variant) As String
    On Error GoTo EH
    TypeNameSeguro = TypeName(valor)
    Exit Function

EH:
    TypeNameSeguro = "(no disponible)"
End Function
Private Function VarTypeSeguro(ByVal valor As Variant) As String
    On Error GoTo EH
    VarTypeSeguro = CStr(VarType(valor))
    Exit Function

EH:
    VarTypeSeguro = "(no disponible)"
End Function
Private Function EncabezadoDestinoSeguro(ByVal ws As Worksheet, ByVal colRel As Long) As String
    On Error GoTo EH
    EncabezadoDestinoSeguro = TextoSeguro(ws.Cells(1, colRel).Value2)
    If Len(EncabezadoDestinoSeguro) = 0 Then EncabezadoDestinoSeguro = "(sin encabezado)"
    Exit Function

EH:
    EncabezadoDestinoSeguro = "(no disponible)"
End Function
Private Function MensajeContextoEscritura(ByVal nombreHoja As String, ByVal filaInicial As Long, ByVal filasBuffer As Long, ByVal nCols As Long, ByVal modoEscritura As String, ByVal filaRel As Long, ByVal colRel As Long, ByVal valor As Variant, ByVal errNum As Long, ByVal errDesc As String, ByVal errSource As String) As String
    Dim filaExcel As String
    If filaRel > 0 Then
        filaExcel = CStr(filaInicial + filaRel - 1)
    Else
        filaExcel = "(no aislada)"
    End If

    MensajeContextoEscritura = "Hoja destino: " & nombreHoja & vbCrLf & _
        "Fila inicial destino: " & CStr(filaInicial) & vbCrLf & _
        "Filas buffer: " & CStr(filasBuffer) & vbCrLf & _
        "Columnas: " & CStr(nCols) & vbCrLf & _
        "Modo escritura: " & modoEscritura & vbCrLf & _
        "Fila relativa buffer: " & IIf(filaRel > 0, CStr(filaRel), "(no aislada)") & vbCrLf & _
        "Fila Excel destino: " & filaExcel & vbCrLf & _
        "Columna: " & IIf(colRel > 0, CStr(colRel), "(no aislada)") & vbCrLf & _
        "Valor: '" & ValorParaDiagnostico(valor) & "'" & vbCrLf & _
        "TypeName: " & TypeNameSeguro(valor) & vbCrLf & _
        "VarType: " & VarTypeSeguro(valor) & vbCrLf & _
        "Error original: [" & CStr(errNum) & "] " & errDesc & vbCrLf & _
        "Source original: " & errSource
End Function
Private Function ColumnaLlaveSeguro(ByVal cols As Variant, ByVal indice As Long) As Long
    On Error GoTo EH
    Dim colOut As Long
    If IsArray(cols) Then
        If indice >= LBound(cols) And indice <= UBound(cols) Then
            If TryLongSeguro(cols(indice), colOut) Then
                ColumnaLlaveSeguro = colOut
                Exit Function
            End If
        End If
    End If
    ColumnaLlaveSeguro = 0
    Exit Function

EH:
    ColumnaLlaveSeguro = 0
End Function
Private Function ComponentesClaveParaDiagnostico(ByRef arr As Variant, ByVal fila As Long, ByVal cols As Variant) As String
    On Error GoTo EH
    Dim partes(0 To 12) As String
    Dim idx As Long
    For idx = 0 To 12
        partes(idx) = ValorParaDiagnostico(ValorMatriz(arr, fila, ColumnaLlaveSeguro(cols, idx)))
    Next idx
    ComponentesClaveParaDiagnostico = Join(partes, "-")
    Exit Function

EH:
    ComponentesClaveParaDiagnostico = "(no disponible)"
End Function
Private Function ValorParaDiagnostico(ByVal valor As Variant) As String
    On Error GoTo EH
    If IsError(valor) Then
        ValorParaDiagnostico = "#ERROR"
    ElseIf IsNull(valor) Then
        ValorParaDiagnostico = "Null"
    ElseIf IsEmpty(valor) Then
        ValorParaDiagnostico = "Empty"
    ElseIf IsObject(valor) Then
        ValorParaDiagnostico = "(objeto)"
    ElseIf IsArray(valor) Then
        ValorParaDiagnostico = "(matriz)"
    Else
        ValorParaDiagnostico = TextoSeguro(valor)
    End If
    Exit Function

EH:
    ValorParaDiagnostico = "(valor no representable)"
End Function
Private Function NormalizarIncluirDetallado(ByVal valor As Variant) As String
    Dim s As String
    s = Replace(UCase$(LimpiarTexto(TextoSeguro(valor))), " ", "")
    If s = "SI" Or s = "SÍ" Then
        NormalizarIncluirDetallado = "SI"
    Else
        NormalizarIncluirDetallado = "NO"
    End If
End Function
Private Function NormalizarClaveTextoDetallada(ByVal valor As Variant) As String
    Dim s As String
    s = TextoSeguro(valor)
    s = Replace(s, "|", "-")
    s = Replace(s, " ", "")
    NormalizarClaveTextoDetallada = s
End Function
Private Function NombreArchivoDesdeRutaDetallada(ByVal rutaArchivo As String) As String
    Dim p As Long
    p = InStrRev(rutaArchivo, "\")
    If p > 0 Then
        NombreArchivoDesdeRutaDetallada = Mid$(rutaArchivo, p + 1)
    Else
        NombreArchivoDesdeRutaDetallada = rutaArchivo
    End If
End Function
Private Sub ValidarFilaSalida(ByVal fila As Long, ByVal nombreHoja As String)
    If fila > Rows.count Then
        Err.Raise vbObjectError + 5400, "ValidarFilaSalida", "La hoja " & nombreHoja & " supera el límite de Excel (" & Format$(Rows.count, "#,##0") & " filas)."
    End If
End Sub
Private Sub ValidarLimiteFilasHoja(ByVal ws As Worksheet, ByVal nombreHoja As String)
    If UltimaFilaConDatos(ws) > Rows.count Then
        Err.Raise vbObjectError + 5401, "ValidarLimiteFilasHoja", "La hoja " & nombreHoja & " supera el límite de Excel."
    End If
End Sub

