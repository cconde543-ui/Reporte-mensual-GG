Attribute VB_Name = "Seguimiento_Pres"
Option Explicit

'==== TYPES & ENUMS ====
'' Definidos en Seguimiento_Pres_Types

'==== GLOBAL CONSTS ====

Private Const REL_PATH_ASIGNADOS As String = "\datos descargados\asignados\"
Private Const REL_PATH_EJEC     As String = "\datos descargados\ejecuciones\"
Private Const REL_PATH_REPORTES As String = "\reportes\"
Private Const NOMBRE_HOJA_REP   As String = "Prestaciones"
Private Const ARCH_CODIGUERA    As String = "Codiguera_Prestaciones.xlsx"
Private Const NOMBRE_HOJA_CODI  As String = "Codiguera"
Private Const PREST_ALIAS_ASIG_EJ As String = "Ej|Ejercicio|Ej Presupuestal"
Private Const PREST_ALIAS_ASIG_FINAC As String = _
    "Finac|Finac Código numérico|Financiamiento|Finac Cod Num|Finac Cod. Num.|Finac Codigo Numerico|Finac Cod Num." & _
    "|Finac Cod." ' admite abreviaturas sin acentos
Private Const PREST_ALIAS_ASIG_DERF As String = _
    "Der-F|Der F|Der-F Código numérico|Derf|Derf Cod Num|Derf Codigo Numerico|Der-F Cod Num"
Private Const PREST_ALIAS_ASIG_PG As String = _
    "PG|PG Código numérico|PG Cod Num|PG Cod. Num.|PG Cod Numero"
Private Const PREST_ALIAS_ASIG_SPG As String = _
    "Spg|Spg Código numérico|SPG|SPG Código numérico|Spg Cod Num|Spg Cod. Num.|SPG Cod Num"
Private Const PREST_ALIAS_ASIG_PROY As String = _
    "Proy|Proyecto|Proyecto Código numérico|Proy Cod Num|Proyecto Cod Num"
Private Const PREST_ALIAS_ASIG_RUBRO As String = _
    "Rubro|Rubro Código numérico|Rubro Cod Num|Rubro Cod. Num"
Private Const PREST_ALIAS_ASIG_RAUX As String = _
    "R. Aux|R.Aux|R.Aux.|R. AUX|R. AUX.|R.AUX|R.AUX.|R. Aux Código numérico|Rubro Auxiliar|R Aux Cod Num|Rubro Aux Cod Num"
Private Const PREST_ALIAS_ASIG_UE As String = _
    "UE|UE Código numérico|Unidad ejecutora|UE Cod Num|UE Cod. Num.|Unidad Ejecutora Cod Num"
Private Const PREST_ALIAS_ASIG_OBRA As String = _
    "Obra|Obra Código numérico|Obra Cod Num|Obra Cod. Num"
Private Const PREST_ALIAS_ASIG_DEROBRA As String = _
    "Der. Obra|Der Obra|Der. Obra Código numérico|DER. OBRA|DER OBRA|Der Obra Cod Num|Der. Obra Cod Num"
Private Const PREST_ALIAS_ASIG_SERV As String = _
    "Serv|Serv Código numérico|Serv Cod Num|Serv Cod. Num"
Private Const PREST_ALIAS_ASIG_SNIP As String = _
    "SNIP|SNIIP|SNIP/SNIIP|SNIIP Código numérico|SNIP Código numérico|SNIP Cod Num|SNIIP Cod Num"
Private Const PREST_ALIAS_ASIG_ASIGNADO As String = _
    "Asignado|Asignado Moneda Nacional|Importe asignado|Asignado MN|Asignado (MN)"
Private Const PREST_ALIAS_ASIG_ASIG_APERTURA As String = "Asignado inicial de apertura"
Private Const PREST_ALIAS_ASIG_AJUSTE_ASIG_APERTURA As String = "Ajuste a asignado inicial"
Private Const PREST_ALIAS_ASIG_ASIG_VIGENTE As String = "Asignado inicial presupuesto vigente"
Private Const PREST_ALIAS_ASIG_AJUSTE_VIGENTE As String = "Ajuste a presupuesto vigente"
Private Const PREST_ALIAS_ASIG_ADECUACIONES As String = "Adecuaciones"
Private Const PREST_ALIAS_ASIG_REASIGNACIONES As String = "Reasignaciones"
Private Const PREST_ALIAS_ASIG_TRASPOSICIONES As String = "Trasposiciones"
Private Const PREST_ALIAS_ASIG_AFECTADO As String = "Afectado"
Private Const PREST_ALIAS_ASIG_COMPROMETIDO As String = "Comprometido"
Private Const PREST_ALIAS_ASIG_EJECUTADO As String = "Ejecutado"
Private Const PREST_ALIAS_ASIG_CRED_DISP As String = "Crédito disponible"
Private Const PREST_ALIAS_ASIG_CRED_NO_LIQ As String = "Crédito comprometido no liquidado"
Private Const PREST_ALIAS_ASIG_CAMBIO_INT As String = "Cambio interno"
Private Const PREST_ALIAS_ASIG_DISMINUCION As String = "Disminución"
Private Const PREST_ALIAS_ASIG_AUMENTO As String = "Aumento"
Private Const PREST_ALIAS_ASIG_DESC_SERV As String = _
    "Descripción Serv.|Descripcion Serv.|Descripción Servicio|DESCRIPCIN SERV.|DESCRIPCIN SERVICIO|Desc Serv"
Private Const PREST_ALIAS_ASIG_DESC_RAUX As String = _
    "Descripción R.Aux.|Descripcion R.Aux.|Descripción Rubro Auxiliar|DESCRIPCIN R.AUX.|DESCRIPCIN RUBRO AUXILIAR|Desc R.Aux"
Private Const PREST_ALIAS_ASIG_DESC_UE As String = _
    "Desc UE|Descripción UE|Descripcion UE|Descripción Unidad Ejecutora|Descripcion Unidad Ejecutora|UE Descripción|UE Descripcion"
Private Const PREST_ALIAS_ASIG_ESTADO As String = "Estado"
Private Const PREST_ALIAS_EJEC_FINAC As String = _
    "Finac Código numérico|Finac|Finac Cod Num|Finac Cod. Num.|Finac Codigo Numerico"
Private Const PREST_ALIAS_EJEC_DERF As String = _
    "Der-F Código numérico|Der-F|Der F|Derf|Derf Cod Num|Der-F Cod Num"
Private Const PREST_ALIAS_EJEC_PG As String = _
    "PG Código numérico|PG|PG Cod Num|PG Cod. Num"
Private Const PREST_ALIAS_EJEC_SPG As String = _
    "Spg Código numérico|Spg|SPG|SPG Código numérico|Spg Cod Num|SPG Cod Num"
Private Const PREST_ALIAS_EJEC_PROY As String = _
    "Proyecto|Proy|Proyecto Código numérico|Proy Cod Num|Proyecto Cod Num"
Private Const PREST_ALIAS_EJEC_RUBRO As String = _
    "Rubro Código numérico|Rubro|Rubro Cod Num|Rubro Cod. Num"
Private Const PREST_ALIAS_EJEC_RAUX As String = _
    "R. Aux Código numérico|R. Aux|R.Aux|R.Aux.|R. AUX|R.AUX|R. AUX.|R.AUX.|R Aux Cod Num|Rubro Aux Cod Num"
Private Const PREST_ALIAS_EJEC_UE As String = _
    "UE Código numérico|UE|UE Cod Num|UE Cod. Num|Unidad Ejecutora Cod Num"
Private Const PREST_ALIAS_EJEC_OBRA As String = _
    "Obra Código numérico|Obra|Obra Cod Num|Obra Cod. Num"
Private Const PREST_ALIAS_EJEC_DEROBRA As String = _
    "Der. Obra Código numérico|Der. Obra|Der Obra|DER. OBRA|DER OBRA|Der Obra Cod Num"
Private Const PREST_ALIAS_EJEC_SERV As String = _
    "Serv Código numérico|Serv|Serv Cod Num|Serv Cod. Num"
Private Const PREST_ALIAS_EJEC_SNIP As String = _
    "SNIP Código numérico|SNIIP Código numérico|SNIIP|SNIP|SNIP/SNIIP|SNIP Cod Num|SNIIP Cod Num"
Private Const PREST_ALIAS_EJEC_EJERCICIO As String = "Ejercicio"
Private Const PREST_ALIAS_EJEC_FECHA_VALOR As String = _
    "Fecha valor|Fecha de valor|Fecha Valor|Fecha"

Private Const PREST_ALIAS_EJEC_IMPORTE As String = _
    "Importe moneda nacional|Importe mon…eda nacional|Importe MN|IMPORTE"
Private Const PREST_ALIAS_EJEC_ESTADO As String = "Estado"
Private Const PREST_ALIAS_EJEC_TIPO_MOV As String = "Tipo de movimiento"
Private Const PREST_ALIAS_EJEC_ID_DOC As String = "Id de documento|ID documento"
Private Const PREST_ALIAS_CODI_FINAC As String = _
    "Finac|Finac Código numérico|Finac Cod Num|Finac Cod. Num.|Finac Codigo Numerico"
Private Const PREST_ALIAS_CODI_DERF As String = _
    "Der-F|Der F|Der-F Código numérico|Derf|Derf Cod Num"
Private Const PREST_ALIAS_CODI_PG As String = _
    "PG|PG Código numérico|PG Cod Num|PG Cod. Num"
Private Const PREST_ALIAS_CODI_SPG As String = _
    "Spg|Spg Código numérico|SPG|SPG Código numérico|Spg Cod Num|SPG Cod Num"
Private Const PREST_ALIAS_CODI_PROY As String = _
    "Proy|Proyecto|Proyecto Código numérico|Proy Cod Num|Proyecto Cod Num"
Private Const PREST_ALIAS_CODI_RUBRO As String = _
    "Rubro|Rubro Código numérico|Rubro Cod Num|Rubro Cod. Num"
Private Const PREST_ALIAS_CODI_RAUX As String = _
    "R. Aux|R.Aux|R.Aux.|R. AUX|R.AUX|R. AUX.|R.AUX.|R. Aux Código numérico|RUBRO AUXILIAR|R Aux Cod Num|Rubro Aux Cod Num"
Private Const PREST_ALIAS_CODI_UE As String = _
    "UE|UE Código numérico|UE Cod Num|UE Cod. Num"
Private Const PREST_ALIAS_CODI_OBRA As String = _
    "Obra|Obra Código numérico|Obra Cod Num|Obra Cod. Num"
Private Const PREST_ALIAS_CODI_DEROBRA As String = _
    "Der. Obra|Der Obra|Der. Obra Código numérico|DER. OBRA|DER OBRA|Der Obra Cod Num"
Private Const PREST_ALIAS_CODI_SERV As String = _
    "Serv|Serv Código numérico|Serv Cod Num|Serv Cod. Num"
Private Const PREST_ALIAS_CODI_SNIP As String = _
    "SNIP|SNIIP|SNIP Código numérico|SNIIP Código numérico|SNIP Cod Num|SNIIP Cod Num"
Private Const PREST_ALIAS_CODI_CLAVE As String = "Llave|Clave|Llave presupuestal|Clave presupuestal"
Private Const PREST_ALIAS_CODI_DESC_SERV As String = "Descripción Serv.|Descripcion Serv.|Descripción Servicio|DESCRIPCIN SERV.|DESCRIPCIN SERVICIO"
Private Const PREST_ALIAS_CODI_DESC_RAUX As String = "Descripción R.Aux.|Descripcion R.Aux.|Descripción Rubro Auxiliar|DESCRIPCIN R.AUX.|DESCRIPCIN RUBRO AUXILIAR"
Private Const PREST_ALIAS_CODI_N1 As String = "Nivel_1|Nivel 1|N1"
Private Const PREST_ALIAS_CODI_N2 As String = "Nivel_2|Nivel 2|N2"
Private Const PREST_ALIAS_CODI_N3 As String = "Nivel_3|Nivel 3|N3"
Private Const PREST_ALIAS_CODI_N4 As String = "Nivel_4|Nivel 4|N4"
Private Const PREST_ALIAS_CODI_N5 As String = "Nivel_5|Nivel 5|N5"
Private Const PREST_ALIAS_CODI_INCLUIR As String = "Incluir|Incluir?|Incluir si|Incluir SI"
Private Const UNC_ASIGNADOS_GASTOS As String = "" ' Legacy deshabilitado: usar SourceFolderByYear("AsignadosGastos", ReportYear()).
Private Const UNC_ASIGNADOS_RECURSOS As String = "" ' Legacy deshabilitado: usar SourceFolderByYear("AsignadosRecursos", ReportYear()).
Private Const UNC_RECAUDACIONES As String = "" ' Legacy deshabilitado: usar SourceFolderByYear("Recaudaciones", ReportYear()).
Private Const NOMBRE_HOJA_SALIDA As String = "reporte prestaciones"
Private Const BASE_UNC As String = "" ' Legacy deshabilitado: ProjectRoot() es ThisWorkbook.Path.
Private Const P_ASIG_GASTOS As String = ""
Private Const P_EJEC As String = ""
Private Const P_EJEC_PREV_FMT As String = ""
Private Const P_CODIGUERA As String = ""
Private Const K_PG As Long = 2
Private Const K_SPG As Long = 95
Private Const PF_PG As String = "PG"
Private Const PF_SPG As String = "Spg"
Private Const PF_PG_NUM As String = "PG Código numérico"
Private Const PF_SPG_NUM As String = "Spg Código numérico"
Private Const PF_ESTADO As String = "Estado"
Private Const ITEM_ACTIVA As String = "activa"
Private Const PREST_PG As Long = 2
Private Const LOG_SHEET As String = "LOG"
Public Const LOG_DIAG_HEADERS As Boolean = True ' poner False para silenciar
Private Const IO_BASE As String = "" ' Legacy deshabilitado: ProjectRoot() es ThisWorkbook.Path.
Private Const IO_P_ASIGNADOS_GASTOS As String = ""
Private Const IO_P_ASIGNADOS_RECURSOS As String = ""
Private Const IO_P_EJEC As String = ""
Private Const IO_P_EJEC_PREV_FMT As String = ""
Private Const IO_P_RECAUDACIONES As String = ""
Private Const IO_P_CODIGUERA As String = ""
Private Const IO_P_REPORTES As String = ""
Private Const MACRO_TODOS As String = "UI_Run_Todos"
Private Const MACRO_DEST As String = "UI_Run_Destajos"
Private Const MACRO_TRANS As String = "UI_Run_Transferencias"
Private Const MACRO_RECURSOS As String = "UI_Run_Recursos"
Private Const MACRO_SUELDOS As String = "UI_Run_Sueldos"
Private Const MACRO_CAJAS As String = "UI_Run_CajasChicas"
Private Const MACRO_LOC_SUELDOS As String = "UI_Run_LocSueldos"
Private Const REPORTE_DESTAJOS As String = "DESTAJOS"
Private Const REPORTE_SUELDOS As String = "SUELDOS"
Private Const REPORTE_LOC_SUELDOS As String = "LOC_SUELDOS"
Private Const MACRO_GE As String = "UI_Run_GastosEstrategicos"
Private Const MACRO_GO As String = "UI_Run_GastosOperativos"
Private Const MACRO_VIA As String = "UI_Run_Viaticos"
Private Const MACRO_INV As String = "UI_Run_Inversiones"
Private Const MACRO_CTRL_PROG_RUBRO As String = "UI_Run_ControlProgramaRubro"
Private Const MACRO_GG As String = "UI_Run_ReporteGG"
Private Const MACRO_GG_TD_DET As String = "UI_Run_TDDetalladaGG"
Private Const MACRO_GRAFICOS_TENDENCIAS As String = "CrearPanelGraficosTendencias"
Private Const NM_ANIO_REPORTE As String = "ui_AnioReporte"
Private Const NM_GG_ANIO_REPORTE As String = "ui_GG_AnioReporte"
Private Const NM_GG_MES_REPORTE As String = "ui_GG_MesReporte"
Private Const VALIDATION_SHEET_NAME As String = "__UI_VALIDATION"
Private Const INTEGRITY_SHEET_NAME As String = "Control_Integridad"
Private Const INTEGRITY_PRIMARY_SHEET As String = "@PRIMARIA"
Private Const INTEGRITY_METRIC_ANY_MONTH As String = "@MES"
Private Const INTEGRITY_ERROR_NUMBER As Long = vbObjectError + 7610
Private mValidationListNextCol As Long
Private mValidationUseFallback As Boolean
Private mEH_Num As Long
Private mEH_Desc As String
Private mEH_Src As String
Private Const GE_PG As Long = 2
Private Const GE_SPG As Long = 93
Private Const GO_PG As Long = 2
Private Const GO_SPG As Long = 92
Private Const VIA_PG As Long = 2
Private Const VIA_SPG As Long = 94
Private Const INV_PG As Long = 3
Private Const ESTADO_EXCLUIR_SUELDOS As String = "inactiva"
Private Const MES_EXCLUIR_SUELDOS As Long = 6
Private Const ANIO_EXCLUIR_SUELDOS As Long = 2025
Private Const LOC_SUELDOS_PG As Long = 2
Private Const LOC_SUELDOS_SPG As Long = 90
' Delimitador ASCII seguro para claves de niveles
Private Const LEVEL_KEY_SEP As String = "|"
Public gLogBook As Workbook
Public dicParametros As Object
Private mRows As Collection
Private mT0 As Double
Private mTitulo As String
Private mAttachedWB As Workbook
Public gMesPrestaciones As Long
Public UseCodiguera As Boolean
Private mPrestUseCodigueraInit As Boolean
' Valor 3 = msoFileDialogFilePicker; 4 = msoFileDialogFolderPicker (evita depender de referencias MSO)
Private Const K_FD_FILE As Long = 3&

Private mPrestAsignadosLeidas As Long
Private mPrestAsignadosFiltradas As Long
Private mPrestAsignadosConClave As Long
Private mPrestEjecLeidas As Long
Private mPrestEjecValidas As Long
Private mPrestAsignadosIncluidos As Long
Private mPrestEjecMeses As Object
Private mPrestAsignadosSample As Collection
Private mPrestEjecSample As Collection
Private mPrestAsignadosFolder As String
Private mPrestEjecFolder As String

' === Estado de ltimo archivo de Recursos (para diagnsticos) ===
Private mRecursosUltCarpeta As String
Private mRecursosUltArchivo As String
Private mRecursosUltMotivo As String

' === Declaraciones de mdulo (OK que estn aqu) ===
Public gProcesarInactivas As VbMsgBoxResult
Public gTieneDecisionInactivas As Boolean
Public gSilent As Boolean                 ' True = ejecucin sin preguntas al usuario
Public gDefaultInactivas As VbMsgBoxResult
Public gProcesarInactivasFromPanel As Boolean

Private gBatchMode As Boolean
Private gBatchWB As Workbook
Private gBatchSummaryWS As Worksheet
Private gBatchSummaryRow As Long
Private gBatchIntegrityWS As Worksheet
Private gBatchIntegrityRow As Long
Private gBatchHasErrors As Boolean
Private gSourceCache As Object
Private gCommittedRunCache As Object
Private gIntegrityLedger As Object
Private gIntegrityIssues As Collection
Private gIntegritySourcesSeen As Object
Private gIntegrityReportName As String
Private gLastIntegrityStatus As String
Private gLastIntegrityMessage As String
Private gLastIntegrityMaxDiff As Currency

Private mSilentDepth As Long
Private mSilentScreenUpdating As Boolean
Private mSilentEnableEvents As Boolean
Private mSilentDisplayAlerts As Boolean
Private mSilentAskToUpdateLinks As Boolean
Private mSilentCalculation As XlCalculation
Private mSilentStatusBar As Variant
Private mSilentCursor As XlMousePointer
Public gLastSavedReportPath As String
Public gMesesConDatos As Long

Private mHdrCache As Object               ' Scripting.Dictionary
Private mStepT0 As Object                 ' Scripting.Dictionary
Private mP As Object                      ' Alias de rutas normalizadas

' === Datos agregables de Prestaciones (por llave) ===
' Mapa: llave -> Array( Asignado As Double, EjMes(1..12) As Variant )
Public dicDatos As Object
Private mPrestAsignadosPath As String
Private mPrestEjecPath As String
Private mPrestCodigueraPath As String
Private mPrestAsignadosKeys As Object
Private mPrestEjecKeys As Object
Private mPrestAsignadosRegistros As Object
Private mPrestEjecRegistros As Object
Private mPrestCodigueraKeys As Object
Private dicPrestInfo As Object
Private mPrestUELogCounters As Object

Private Const PREST_INFO_EJERCICIO As String = "Ejercicio"
Private Const PREST_INFO_DESC_SERV As String = "DescServ"
Private Const PREST_INFO_DESC_RAUX As String = "DescRAux"
Private Const PREST_INFO_DESC_UE As String = "DescUE"
Private Const PREST_INFO_UE_TEXT As String = "UEText"
Private Const PREST_INFO_NIVEL1 As String = "Nivel1"
Private Const PREST_INFO_NIVEL2 As String = "Nivel2"
Private Const PREST_INFO_NIVEL3 As String = "Nivel3"
Private Const PREST_INFO_NIVEL4 As String = "Nivel4"
Private Const PREST_INFO_NIVEL5 As String = "Nivel5"
Private Const PREST_INFO_INCLUIR As String = "Incluir"
Private Const PREST_INFO_CLASIF_CAUSA As String = "ClasifCausa"

'==== WIN32 API DECLARES (zona de declaraciones) ====

#If VBA7 Then
Private Declare PtrSafe Function SetForegroundWindow Lib "user32" _
    (ByVal hWnd As LongPtr) As Long
#Else
Private Declare Function SetForegroundWindow Lib "user32" _
    (ByVal hWnd As Long) As Long
#End If

' === Base elegida por el usuario (override opcional y portable) ===
Private mBaseOverride As String   ' cache en memoria

' === Gestin de carpeta BASE para Seguimiento Presupuestal ===
' Guarda la BASE en un Name del workbook ("SP_BASE") y valida que exista.

' -------- API PBLICA --------
Public Sub SP_PickBase(Optional ByVal force As Boolean = False)
    ' Permite elegir la raz SeguimientoPresupuestal.
    Const K_FD_FOLDER As Long = 4&  ' msoFileDialogFolderPicker, evita dependencia MSO
    Dim cur As String: cur = SP_LoadBase()
    If Not force Then
        If Len(cur) > 0 And FS_FolderExists(cur) Then Exit Sub
    End If

    Dim fd As Object
    Set fd = Application.FileDialog(K_FD_FOLDER)
    With fd
        .title = "Seleccione la carpeta raz 'SeguimientoPresupuestal' (que contiene DatosDescargados, Cupos, Codiguera, etc.)"
        If Len(cur) > 0 Then .InitialFileName = cur
        If .Show <> -1 Then Exit Sub
        SP_SaveBase .SelectedItems(1)
    End With
End Sub

Private Function BuildRowByKey_GE(ws As Worksheet, firstRow As Long, lastRow As Long) As Object
    Dim d As Object: Set d = CreateObject("Scripting.Dictionary")
    d.CompareMode = vbTextCompare

    Dim n As Long: n = lastRow - firstRow + 1
    If n <= 0 Then Set BuildRowByKey_GE = d: Exit Function

    Dim ArrPG As Variant, ArrSPG As Variant, arrR As Variant, arrRA As Variant, ArrUE As Variant, arrP As Variant
    ArrPG = ws.Range(ws.Cells(firstRow, 1), ws.Cells(lastRow, 1)).Value2
    ArrSPG = ws.Range(ws.Cells(firstRow, 2), ws.Cells(lastRow, 2)).Value2
    arrR = ws.Range(ws.Cells(firstRow, 3), ws.Cells(lastRow, 3)).Value2
    arrRA = ws.Range(ws.Cells(firstRow, 4), ws.Cells(lastRow, 4)).Value2
    ArrUE = ws.Range(ws.Cells(firstRow, 7), ws.Cells(lastRow, 7)).Value2
    arrP = ws.Range(ws.Cells(firstRow, 8), ws.Cells(lastRow, 8)).Value2

    Dim i As Long, key As String, pgVal As String, spgVal As String, rVal As String, raVal As String, ueVal As String, pVal As String
    For i = 1 To n
        pgVal = CStr(ArrPG(i, 1))
        spgVal = CStr(ArrSPG(i, 1))
        rVal = CStr(arrR(i, 1))
        raVal = CStr(arrRA(i, 1))
        ueVal = NormalizeUE(ArrUE(i, 1))
        pVal = CStr(arrP(i, 1))
        If Len(pgVal) > 0 And Len(spgVal) > 0 And Len(rVal) > 0 And Len(raVal) > 0 And Len(ueVal) > 0 And Len(pVal) > 0 Then
            key = pgVal & "-" & spgVal & "-" & rVal & "-" & raVal & "-" & ueVal & "-" & pVal
            If Not d.Exists(key) Then d.Add key, i
        End If
    Next i

    Set BuildRowByKey_GE = d
End Function

Public Function SP_Base() As String
    SP_Base = ProjectRoot()
End Function

Public Sub SP_EnsureCWD()
    ' Se asegura de que la carpeta activa sea la BASE (evita Error 52 en I/O).
    Dim b As String: b = SP_Base()
    If Len(b) = 0 Then Exit Sub
    On Error Resume Next
    ChDrive Left$(b, 1)
    ChDir b
End Sub

Public Sub SP_EnvCheck()
    ' Mini diagnstico para ver si las rutas clave existen.
    Dim msg As String
    msg = "BASE: " & SP_Base() & vbCrLf & vbCrLf
    msg = msg & LabelCheck("Asignados_Gasto", RutaAlias("Asignados_Gasto"))
    msg = msg & LabelCheck("EjecucionesDir", RutaAlias("EjecucionesDir"))
    msg = msg & LabelCheck("Codiguera", RutaAlias("Codiguera"))
    msg = msg & LabelCheck("Cupos", RutaAlias("Cupos"))
    MsgBox msg, vbInformation, "Chequeo de entorno"
End Sub

' -------- IMPLEMENTACIN / HELPERS --------
Private Sub SP_SaveBase(ByVal basePath As String)
    Dim p As String: p = EnsureSlash(basePath)
    On Error Resume Next
    ThisWorkbook.names("SP_BASE").Delete
    ThisWorkbook.names.Add name:="SP_BASE", RefersTo:="=""" & p & """"
End Sub

Private Function SP_LoadBase() As String
    On Error Resume Next
    Dim n As name: Set n = ThisWorkbook.names("SP_BASE")
    If Not n Is Nothing Then
        SP_LoadBase = CleanRefersTo(n.RefersTo)
    Else
        SP_LoadBase = ""
    End If
End Function

Private Function PreferWorkbookBase(ByVal currentBase As String, ByVal workbookBase As String) As Boolean
    Dim curExists As Boolean, wbExists As Boolean
    workbookBase = EnsureSlash(workbookBase)
    If Len(workbookBase) = 0 Then Exit Function

    wbExists = FS_FolderExists(workbookBase)
    If Not wbExists Then Exit Function

    curExists = FS_FolderExists(currentBase)
    If Len(currentBase) = 0 Then
        PreferWorkbookBase = True
        Exit Function
    End If

    If Not curExists Then
        PreferWorkbookBase = True
        Exit Function
    End If

    If StrComp(EnsureSlash(currentBase), workbookBase, vbTextCompare) = 0 Then Exit Function

    If FolderHasReportStructure(workbookBase) Then PreferWorkbookBase = True
End Function

Private Function FolderHasReportStructure(ByVal basePath As String) As Boolean
    Dim root As String
    root = EnsureSlash(basePath)
    If Len(root) = 0 Then Exit Function

    If FS_FolderExists(CombinePathsStrict(root, "DatosDescargados")) Then
        FolderHasReportStructure = True
        Exit Function
    End If

    If FS_FolderExists(CombinePathsStrict(root, "Reportes")) Then
        FolderHasReportStructure = True
        Exit Function
    End If

    If FS_FolderExists(CombinePathsStrict(root, "ReportesGenerados")) Then
        FolderHasReportStructure = True
    End If
End Function

Private Function CleanRefersTo(ByVal s As String) As String
    ' Quita = y comillas de RefersTo
    Dim t As String: t = s
    t = Replace(t, "=", "")
    t = Replace(t, """", "")
    CleanRefersTo = t
End Function

Private Function EnsureSlash(ByVal p As String) As String
    If Len(p) = 0 Then Exit Function
    If Right$(p, 1) = "\" Or Right$(p, 1) = "/" Then
        EnsureSlash = p
    Else
        EnsureSlash = p & "\"
    End If
End Function

Public Function ProjectRoot() As String
    ProjectRoot = EnsureSlash(ThisWorkbook.path)
End Function

Public Function SourceRoot() As String
    SourceRoot = CombinePathsStrict(ProjectRoot(), "DatosDescargados")
End Function

Public Function ReportOutputRoot() As String
    ReportOutputRoot = CombinePathsStrict(ProjectRoot(), "ReportesGenerados")
End Function

Public Function reportYear() As Long
    Dim nm As name, v As Variant
    reportYear = Year(Date)
    On Error Resume Next
    Set nm = ThisWorkbook.names(NM_ANIO_REPORTE)
    If Not nm Is Nothing Then v = nm.RefersToRange.Value2
    If Err.Number <> 0 Then Err.Clear
    On Error GoTo 0
    If IsNumeric(v) Then If CLng(v) >= 1900 And CLng(v) <= 9999 Then reportYear = CLng(v)
End Function

Public Function SourceFolderByYear(ByVal sourceKind As String, ByVal anioReporte As Long) As String
    Dim rel As String
    Select Case UCase$(Trim$(sourceKind))
        Case "ASIGNADOSGASTOS": rel = "Asignados\Gastos"
        Case "ASIGNADOSRECURSOS": rel = "Asignados\Recursos"
        Case "EJECUCIONES": rel = "DetalleRegistros\Ejecuciones"
        Case "COMPROMISOS": rel = "DetalleRegistros\Compromisos"
        Case "RECAUDACIONES": rel = "DetalleRegistros\Recaudaciones"
        Case Else: Err.Raise vbObjectError + 7300, "SourceFolderByYear", "Tipo de fuente no reconocido: " & sourceKind
    End Select
    SourceFolderByYear = CombinePathsStrict(CombinePathsStrict(SourceRoot(), rel), CStr(anioReporte))
    If Not FS_FolderExists(SourceFolderByYear) Then
        Err.Raise vbObjectError + 7301, "SourceFolderByYear", _
            "No existe la carpeta anual para la fuente '" & sourceKind & "'." & vbCrLf & _
            "A" & ChrW(241) & "o reporte: " & CStr(anioReporte) & vbCrLf & _
            "Carpeta buscada: " & SourceFolderByYear
    End If
End Function



Private Function DownloaderRunIdFromPath(ByVal fullPath As String) As String
    Const RUN_MARKER As String = "__RUN__"
    Dim fso As Object, nm As String, runPos As Long
    Set fso = CreateObject("Scripting.FileSystemObject")
    nm = fso.GetBaseName(fullPath)
    runPos = InStr(1, nm, RUN_MARKER, vbTextCompare)
    If runPos > 0 Then DownloaderRunIdFromPath = Mid$(nm, runPos + Len(RUN_MARKER))
End Function

Private Function DownloaderScope(ByVal annualFolder As String, _
                                 ByRef dataRoot As String, _
                                 ByRef reportYear As String) As Boolean
    Dim fso As Object, sourceFolder As String, categoryFolder As String
    Dim categoryName As String
    On Error GoTo InvalidScope
    Set fso = CreateObject("Scripting.FileSystemObject")
    reportYear = fso.GetFileName(annualFolder)
    sourceFolder = fso.GetParentFolderName(annualFolder)
    categoryFolder = fso.GetParentFolderName(sourceFolder)
    categoryName = LCase$(fso.GetFileName(categoryFolder))
    If categoryName <> "asignados" And categoryName <> "detalleregistros" Then Exit Function
    dataRoot = fso.GetParentFolderName(categoryFolder)
    DownloaderScope = (Len(dataRoot) > 0 And Len(reportYear) > 0)
    Exit Function

InvalidScope:
    DownloaderScope = False
End Function

Private Function CommittedDownloaderRunForFolder(ByVal annualFolder As String) As String
    Const CONTROL_PREFIX As String = "control_descarga_seguimiento_"
    Dim fso As Object, rootFolder As Object, f As Object
    Dim dataRoot As String, reportYear As String, key As String
    Dim prefix As String, nm As String, runId As String, bestRun As String
    Dim dt As Date, bestDt As Date, bestName As String

    If Not DownloaderScope(annualFolder, dataRoot, reportYear) Then Exit Function
    If gCommittedRunCache Is Nothing Then _
        Set gCommittedRunCache = CreateObject("Scripting.Dictionary")
    key = LCase$(dataRoot) & "|" & reportYear
    If gCommittedRunCache.Exists(key) Then
        CommittedDownloaderRunForFolder = CStr(gCommittedRunCache(key))
        Exit Function
    End If

    Set fso = CreateObject("Scripting.FileSystemObject")
    prefix = CONTROL_PREFIX & reportYear & "_"
    On Error GoTo CacheResult
    Set rootFolder = fso.GetFolder(dataRoot)
    For Each f In rootFolder.Files
        nm = CStr(f.name)
        If LCase$(fso.GetExtensionName(nm)) = "json" And _
           StrComp(Left$(nm, Len(prefix)), prefix, vbTextCompare) = 0 Then
            runId = Mid$(fso.GetBaseName(nm), Len(prefix) + 1)
            If Len(runId) > 0 Then
                dt = 0
                On Error Resume Next
                dt = f.DateCreated
                If Err.Number <> 0 Or dt = 0 Then Err.Clear: dt = FileDateTime(CStr(f.path))
                On Error GoTo CacheResult
                If dt > bestDt Or _
                   (dt = bestDt And StrComp(nm, bestName, vbTextCompare) > 0) Then
                    bestDt = dt
                    bestName = nm
                    bestRun = runId
                End If
            End If
        End If
    Next f

CacheResult:
    gCommittedRunCache(key) = bestRun
    CommittedDownloaderRunForFolder = bestRun
End Function

Private Function IsEligibleSourceFile(ByVal fullPath As String, ByVal committedRun As String) As Boolean
    Dim fileRun As String
    fileRun = DownloaderRunIdFromPath(fullPath)
    If Len(fileRun) = 0 Then
        ' Las descargas manuales se consideran aunque exista una corrida automatica.
        IsEligibleSourceFile = True
    ElseIf Len(committedRun) > 0 Then
        IsEligibleSourceFile = (StrComp(fileRun, committedRun, vbTextCompare) = 0)
    End If
End Function

Public Function LatestExcelByCreation(ByVal folder As String, _
                                      Optional ByVal pattern As String = "*.xls*") As String
    Dim fso As Object, fldr As Object, f As Object
    Dim bestPath As String, committedRun As String, nm As String
    Dim bestCreated As Date, bestModified As Date, created As Date, modified As Date

    If Len(folder) = 0 Then Exit Function
    Set fso = CreateObject("Scripting.FileSystemObject")
    On Error Resume Next
    Set fldr = fso.GetFolder(folder)
    On Error GoTo 0
    If fldr Is Nothing Then Exit Function

    committedRun = CommittedDownloaderRunForFolder(folder)
    For Each f In fldr.Files
        nm = CStr(f.name)
        If Left$(nm, 2) = "~$" Or Not IsExcelFile(nm) Then GoTo SiguienteArchivo
        If Len(pattern) > 0 And Not (LCase$(nm) Like LCase$(pattern)) Then GoTo SiguienteArchivo
        If f.Size = 0 Then GoTo SiguienteArchivo
        If Not IsEligibleSourceFile(CStr(f.path), committedRun) Then GoTo SiguienteArchivo

        created = 0
        modified = 0
        On Error Resume Next
        created = f.DateCreated
        modified = f.DateLastModified
        On Error GoTo 0
        If created = 0 Then created = modified

        If Len(bestPath) = 0 Or created > bestCreated Or _
           (created = bestCreated And modified > bestModified) Then
            bestPath = CStr(f.path)
            bestCreated = created
            bestModified = modified
        End If
SiguienteArchivo:
    Next f
    LatestExcelByCreation = bestPath
End Function

Private Function SourceCacheKey(ByVal sourceKind As String, ByVal anioReporte As Long, _
                                ByVal pattern As String) As String
    SourceCacheKey = UCase$(Trim$(sourceKind)) & "|" & CStr(anioReporte) & "|" & LCase$(pattern)
End Function

Public Function ResolveLatestSource(ByVal reportName As String, ByVal sourceKind As String, Optional ByVal pattern As String = "*.xls*", Optional ByVal anioReporte As Long = 0) As String
    Dim folder As String, key As String
    If anioReporte = 0 Then anioReporte = reportYear()
    If gSourceCache Is Nothing Then Set gSourceCache = CreateObject("Scripting.Dictionary")
    key = SourceCacheKey(sourceKind, anioReporte, pattern)
    If gSourceCache.Exists(key) Then
        ResolveLatestSource = CStr(gSourceCache(key))
        Exit Function
    End If
    folder = SourceFolderByYear(sourceKind, anioReporte)
    ResolveLatestSource = LatestExcelByCreation(folder, pattern)
    If Len(ResolveLatestSource) = 0 Then
        Err.Raise vbObjectError + 7302, "ResolveLatestSource", _
            "No se encontr" & ChrW(243) & " archivo fuente para el reporte '" & reportName & "'." & vbCrLf & _
            "Tipo de fuente: " & sourceKind & vbCrLf & _
            "A" & ChrW(241) & "o reporte: " & CStr(anioReporte) & vbCrLf & _
            "Carpeta anual buscada: " & folder & vbCrLf & _
            "Patr" & ChrW(243) & "n usado: " & pattern
    End If
    gSourceCache(key) = ResolveLatestSource
End Function

Public Sub ResetSourceCache()
    Set gSourceCache = CreateObject("Scripting.Dictionary")
    Set gCommittedRunCache = CreateObject("Scripting.Dictionary")
End Sub

Public Sub BeginSilentMode()
    If mSilentDepth = 0 Then
        mSilentScreenUpdating = Application.ScreenUpdating
        mSilentEnableEvents = Application.EnableEvents
        mSilentDisplayAlerts = Application.DisplayAlerts
        mSilentAskToUpdateLinks = Application.AskToUpdateLinks
        mSilentCalculation = Application.Calculation
        mSilentStatusBar = Application.StatusBar
        mSilentCursor = Application.Cursor
        Application.ScreenUpdating = False
        Application.EnableEvents = False
        Application.DisplayAlerts = False
        Application.AskToUpdateLinks = False
        Application.Calculation = xlCalculationManual
        Application.StatusBar = "Procesando reporte... Espere."
        DoEvents
    End If
    mSilentDepth = mSilentDepth + 1
End Sub

Public Sub EndSilentMode()
    If mSilentDepth <= 0 Then Exit Sub
    mSilentDepth = mSilentDepth - 1
    If mSilentDepth = 0 Then
        Application.Calculation = mSilentCalculation
        Application.StatusBar = False
        Application.ScreenUpdating = True
        Application.EnableEvents = True
        Application.DisplayAlerts = True
        Application.AskToUpdateLinks = True
        Application.Cursor = xlDefault
        Application.CutCopyMode = False
        DoEvents
    End If
End Sub

Private Function TrimTrailingSlash(ByVal p As String) As String
    Dim result As String
    result = Trim$(p)
    Do While Len(result) > 0 And (Right$(result, 1) = "\" Or Right$(result, 1) = "/")
        ' Mantener races de unidad ("C:\") y recursos compartidos UNC ("\\servidor\")
        If Len(result) = 1 Then Exit Do
        If Len(result) = 2 And Left$(result, 2) = "\\" Then Exit Do
        If Len(result) = 3 And Mid$(result, 2, 1) = ":" Then Exit Do
        If Left$(result, 2) = "\\" Then
            If InStr(3, result, "\") = 0 Then Exit Do
        End If
        result = Left$(result, Len(result) - 1)
    Loop
    TrimTrailingSlash = result
End Function

Private Function PathCombine(ByVal base As String, ByVal rel As String) As String
    PathCombine = EnsureSlash(base) & rel
End Function

Private Function FS_FolderExists(ByVal p As String) As Boolean
    On Error Resume Next
    FS_FolderExists = (Len(Dir$(p, vbDirectory)) > 0)
End Function

Private Function LabelCheck(ByVal lbl As String, ByVal path As String) As String
    Dim ok As Boolean: ok = (Len(path) > 0 And FS_FolderExists(path))
    LabelCheck = " " & lbl & ": " & IIf(ok, "OK  ", "FALTA  ") & path & vbCrLf
End Function

' ========= Helpers extensiones y bsqueda =========

Private Function IsExcelFile(ByVal fname As String) As Boolean
    Dim t As String: t = LCase$(fname)
    IsExcelFile = (Right$(t, 4) = ".xls" Or Right$(t, 5) = ".xlsx" Or _
                   Right$(t, 5) = ".xlsm" Or Right$(t, 5) = ".xlsb")
End Function

Private Function LatestExcelByPatterns(ByVal folder As String, ParamArray patterns() As Variant) As String
    Dim i As Long, candidate As String
    On Error GoTo Fallback
    For i = LBound(patterns) To UBound(patterns)
        candidate = LatestExcelByCreation(folder, CStr(patterns(i)))
        If Len(candidate) > 0 Then
            If Len(LatestExcelByPatterns) = 0 Or FileCreationDate(candidate) > FileCreationDate(LatestExcelByPatterns) Then LatestExcelByPatterns = candidate
        End If
    Next i
    If Len(LatestExcelByPatterns) = 0 Then LatestExcelByPatterns = LatestExcelByCreation(folder, "*.xls*")
    Exit Function
Fallback:
    LatestExcelByPatterns = LatestExcelByCreation(folder, "*.xls*")
End Function

Private Function PickExcelFile(Optional ByVal title As String = "Seleccione archivo Excel") As String
    ' Dilogo manual por si no encuentra automticamente
    With Application.FileDialog(K_FD_FILE)
        .title = title
        .Filters.Clear
        .Filters.Add "Excel", "*.xls; *.xlsx; *.xlsm; *.xlsb"
        .AllowMultiSelect = False
        If .Show = -1 Then
            PickExcelFile = .SelectedItems(1)
        End If
    End With
End Function


' -------- TEST RPIDO (opcional) --------
Public Sub TEST_ArchivosPrest()
    ' Imprime en la ventana Inmediato la carpeta y el ltimo archivo por fecha de creacin.
    Dim da As String, dE As String, pA As String, pE As String
    da = RutaAlias("Asignados_Gasto")
    dE = RutaAlias("EjecucionesDir")
    Debug.Print "Asignados dir:", da
    Debug.Print "Ejecuciones dir:", dE
    pA = ResolveLatestSource("TEST_ArchivosPrest", "AsignadosGastos", "*.xls*", reportYear())
    pE = LastFileByCreate(dE, "*.xls*")
    Debug.Print "ltimo ASIG:", pA
    Debug.Print "ltimo EJEC:", pE
End Sub

' Usa tu propia LastFileByCreate si ya la tens. Dejo una versin mnima por si falta.
Public Function LastFileByCreate(ByVal folder As String, ByVal pattern As String) As String
    LastFileByCreate = LatestExcelByCreation(folder, pattern)
End Function

Public Sub SP_ClearBaseOverride()
    On Error Resume Next
    ThisWorkbook.names("SP_BASE_OVERRIDE").Delete
    mBaseOverride = ""
    On Error GoTo 0
End Sub

Private Function OpenLatestWB(ByVal folder As String, Optional ByVal pattern As String = "*.xls*") As Workbook
    Dim p As String: p = LastFileByCreate(folder, pattern)
    If Len(p) = 0 Then Err.Raise vbObjectError + 7201, "OpenLatestWB", _
        "No encontr archivos '" & pattern & "' en: " & folder
    Set OpenLatestWB = Workbooks.Open(fileName:=p, readOnly:=True, UpdateLinks:=0, AddToMru:=False)
End Function

' Abre el ltimo archivo y devuelve el Workbook y su NICA hoja (la primera)
Private Sub OpenLatestPair(ByVal folder As String, ByVal pattern As String, _
                           ByRef wb As Workbook, ByRef ws As Worksheet)
    Dim p As String
    p = LastFileByCreate(folder, pattern)
    If Len(p) = 0 Then Err.Raise vbObjectError + 7201, "OpenLatestPair", _
        "No encontr archivos '" & pattern & "' en: " & folder

    On Error Resume Next
    Set wb = Workbooks.Open(fileName:=p, readOnly:=True, UpdateLinks:=0, AddToMru:=False)
    On Error GoTo 0
    If wb Is Nothing Then Err.Raise vbObjectError + 7202, "OpenLatestPair", _
        "No pude abrir: " & p

    If wb.Worksheets.count = 0 Then Err.Raise vbObjectError + 7203, "OpenLatestPair", _
        "El libro no tiene hojas: " & wb.name
    Set ws = wb.Worksheets(1)
End Sub

' Atajo para chequear condiciones
Private Sub Must(ByVal ok As Boolean, ByVal msg As String)
    If Not ok Then Err.Raise vbObjectError + 9000, "Seguimiento", msg
End Sub

Private Function GetCarpetaExport() As String
    Dim sh As Object: Set sh = CreateObject("Shell.Application")
    Dim fld As Object: Set fld = sh.BrowseForFolder(0, "Eleg carpeta de exportacin", 0)
    If Not fld Is Nothing Then GetCarpetaExport = fld.Self.path
End Function

' ============================================
' PASO 7: Agregar por Niveles (devuelve Dictionary)
'   - mesSel: solo se usa en Paso 8; ac sumo [1..12]
'   - dicDatos: key = Clave canonizada, value = Variant(0..12) -> [0]=Asignado, [1..12]=Ene..Dic
'   - dicCodig: key = Clave canonizada, value = Array(N1..N5)
' ============================================
Public Function Paso7_AgregarPorNiveles(ByVal mesSel As Long, _
                                        ByRef dicDatos As Object, _
                                        ByRef dicCodig As Object) As Object
    Dim agg As Object: Set agg = CreateObject("Scripting.Dictionary")
    Dim k As Variant, row13 As Variant, niv As Variant, b As Variant
    Dim key As String, i As Long
    Dim kc As String, kc0 As String

    For Each k In dicDatos.keys
        row13 = dicDatos(k)

        ' 1) Clave canonizada tal cual viene del diccionario
        kc = CanonKey(CStr(k))

        ' 2) Match directo con codiguera
        If dicCodig.Exists(kc) Then
            niv = dicCodig(kc)
        Else
            ' 3) Reintento: para comparar contra codiguera, reemplazo vacos por "0"
            kc0 = CanonKey_ZerosForMatch(CStr(k))
            If dicCodig.Exists(kc0) Then
                niv = dicCodig(kc0)
            Else
                ' 4) Sin clasificar (fallback)
                niv = Array("Sin clasificar", "", "", "", "")
            End If
        End If

        key = Join(Array(CStr(niv(0)), CStr(niv(1)), CStr(niv(2)), CStr(niv(3)), CStr(niv(4))), LEVEL_KEY_SEP)

        If agg.Exists(key) Then
            b = agg(key)
        Else
            ReDim b(0 To 17) ' [0..4]=Niveles, [5]=Asignado, [6..17]=Ene..Dic
            b(0) = CStr(niv(0)): b(1) = CStr(niv(1)): b(2) = CStr(niv(2))
            b(3) = CStr(niv(3)): b(4) = CStr(niv(4))
            For i = 5 To 17: b(i) = 0#: Next
        End If

        ' Sumas
        b(5) = NzD(b(5)) + NzD(row13(0))         ' Asignado
        For i = 1 To 12
            b(5 + i) = NzD(b(5 + i)) + NzD(row13(i))
        Next i

        agg(key) = b
    Next k

    Set Paso7_AgregarPorNiveles = agg
End Function

' Devuelve v si trae algo; si no, el valor por defecto (def).
Public Function Nz(ByVal v As Variant, Optional ByVal def As Variant = 0) As Variant
    If IsError(v) Or IsNull(v) Or VarType(v) = vbEmpty Then
        Nz = def
    Else
        Nz = v
    End If
End Function

' Igual que Nz pero asegurando Double (tolerante a errores/conversin)
Public Function NzD(ByVal v As Variant) As Double
    If IsError(v) Or IsNull(v) Or VarType(v) = vbEmpty Then Exit Function
    On Error Resume Next
    NzD = CDbl(v)
    If Err.Number <> 0 Then
        Err.Clear
        NzD = 0#
    End If
    On Error GoTo 0
End Function

' ============================================
' PASO 8: Volcar agregacin a wsOut
'   - agg: Dictionary con items [0..17] como se arm en Paso7
'   - mesSel: limita las columnas de meses que se muestran (hasta mesSel)
'   - anioSel: ao del reporte actual (para buscar el anterior = anioSel - 1)
' ============================================
Public Sub Paso8_VolcarAgregacion( _
    ByVal agg As Object, _
    ByVal mesSel As Long, _
    ByVal wsOut As Worksheet, _
    ByVal anioSel As Long, _
    ByRef dicDatos As Object)
    Dim prevNoClasif As Object
    Dim wsDbg As Worksheet
    Dim rD As Long
    Dim c As Long

    Dim k As Variant, r As Long, b As Variant, i As Long, maxR As Long
    Dim headers() As Variant, mesesNombres As Variant, lastCol As Long
    Dim acum As Double, asig As Double, pct As Double
    Dim mesVal As Double, prevVal As Double, varPct As Double
    Dim aggPrev As Object, rutaPrev As String, dicCodig As Object
    Dim keyN As String
    Dim hits As Long

    If mesSel < 1 Or mesSel > 12 Then mesSel = 12

    wsOut.Cells.Clear

    ' Encabezados dinmicos
    mesesNombres = Array("Ene", "Feb", "Mar", "Abr", "May", "Jun", "Jul", "Ago", "Set", "Oct", "Nov", "Dic")
    ' Antes tenamos 3 columnas nuevas; ahora son 4 (se agrega la del mes del ao anterior)
    ReDim headers(0 To 9 + mesSel)

    headers(0) = "Nivel 1"
    headers(1) = "Nivel 2"
    headers(2) = "Nivel 3"
    headers(3) = "Nivel 4"
    headers(4) = "Nivel 5"
    headers(5) = "Asignado"

    For i = 1 To mesSel
        headers(5 + i) = mesesNombres(i - 1)
    Next i

    headers(6 + mesSel) = "Ejec. Acum"
    headers(7 + mesSel) = "% Ejec. Acum / Asignado"
    headers(8 + mesSel) = "Ejec. " & mesesNombres(mesSel - 1) & " " & CStr(anioSel - 1) ' NUEVA
    headers(9 + mesSel) = "Variac. " & mesesNombres(mesSel - 1) & " " & Right$(CStr(anioSel), 2) & " / " & _
                          mesesNombres(mesSel - 1) & " " & Right$(CStr(anioSel - 1), 2)

    wsOut.Cells(1, 1).Resize(1, UBound(headers) + 1).value = headers

    ' === Cargar EJECUCIONES del ao anterior (detalle) y agregar por Niveles para mesSel ===
    Set aggPrev = CreateObject("Scripting.Dictionary")
    Set dicCodig = GetCodiguera()

    rutaPrev = ResolveLatestSource("Prestaciones ao anterior", "Ejecuciones", "*.xls*", anioSel - 1)

    If LenB(rutaPrev) > 0 Then
        On Error Resume Next
        Set aggPrev = Prev_LoadPrevExecByNiv_Agg(rutaPrev, mesSel, anioSel - 1, dicCodig)
        On Error GoTo 0
    End If

    Dim dicAllPrev As Object, dicAllCurr As Object
    Dim dicNoClasPrev As Object, dicNoClasCurr As Object
    Dim wbOut As Workbook
    Set wbOut = wsOut.parent

    ' Ao anterior
    If LenB(rutaPrev) > 0 Then
         Set dicAllPrev = LoadMonthly_AllCodes(rutaPrev, anioSel - 1, dicCodig)
        Set dicNoClasPrev = Load_Unclassified_Monthly(rutaPrev, anioSel - 1, dicCodig)
    End If

    Dim wsDbgSC As Worksheet
    Dim tot As Double, kSC As Variant, a As Variant

    Set wsDbgSC = EnsureSheetInBook(wbOut, "PREST_DEBUG_SinClasif")
    wsDbgSC.Cells.Clear

    ' ----- Seccin A: Ao ANTERIOR -----
    wsDbgSC.Cells(1, 1).value = "SIN CLASIFICAR - A" & ChrW(241) & "o " & (anioSel - 1)
    wsDbgSC.Cells(2, 1).value = "Clave (CanonKey)"
    wsDbgSC.Cells(2, 2).value = "Ejercicio"
    For c = 1 To 12
        wsDbgSC.Cells(2, 2 + c).value = mesesNombres(c - 1)
    Next c
    wsDbgSC.Cells(2, 15).value = "Total"

    rD = 3
    If Not dicNoClasPrev Is Nothing Then
        For Each kSC In dicNoClasPrev.keys
            a = dicNoClasPrev(kSC)
            wsDbgSC.Cells(rD, 1).value = CStr(kSC)
            wsDbgSC.Cells(rD, 2).value = a(0)
            tot = 0#
            For c = 1 To 12
                wsDbgSC.Cells(rD, 2 + c).value = NzD(a(c))
                tot = tot + NzD(a(c))
            Next c
            wsDbgSC.Cells(rD, 15).value = tot
            rD = rD + 1
        Next kSC
    End If

    ' ----- Seccin B: Ao ACTUAL -----
    rD = rD + 1
    wsDbgSC.Cells(rD, 1).value = "SIN CLASIFICAR - A" & ChrW(241) & "o " & anioSel
    wsDbgSC.Cells(rD + 1, 1).value = "Clave (CanonKey)"
    wsDbgSC.Cells(rD + 1, 2).value = "Ejercicio"
    For c = 1 To 12
        wsDbgSC.Cells(rD + 1, 2 + c).value = mesesNombres(c - 1)
    Next c
    wsDbgSC.Cells(rD + 1, 15).value = "Total"

    rD = rD + 2
    If Not dicNoClasCurr Is Nothing Then
        For Each kSC In dicNoClasCurr.keys
            a = dicNoClasCurr(kSC)
            wsDbgSC.Cells(rD, 1).value = CStr(kSC)
            wsDbgSC.Cells(rD, 2).value = a(0)
            tot = 0#
            For c = 1 To 12
                wsDbgSC.Cells(rD, 2 + c).value = NzD(a(c))
                tot = tot + NzD(a(c))
            Next c
            wsDbgSC.Cells(rD, 15).value = tot
            rD = rD + 1
        Next kSC
    End If
    Dim wsDbgDD As Worksheet
    Dim rM As Long, kDD As Variant

Set wsDbgDD = EnsureSheetInBook(wbOut, "PREST_DEBUG_DicDatos")
    wsDbgDD.Cells.Clear

    ' ----- Encabezados NICOS -----
    wsDbgDD.Cells(1, 1).value = "DicDatos"
    wsDbgDD.Cells(2, 1).value = "Clave (CanonKey)"
    wsDbgDD.Cells(2, 2).value = "Ejercicio"
    For c = 1 To 12
        wsDbgDD.Cells(2, 2 + c).value = mesesNombres(c - 1)
    Next c
    wsDbgDD.Cells(2, 15).value = "Total"

    rM = 3

    ' ----- Filtrar: solo PG=2 y SPG en {51,55,57,59} -----
    ' Ao ANTERIOR (si existe)
    If Not dicAllPrev Is Nothing Then
        For Each kDD In dicAllPrev.keys
            If IsPrestacionPG2SPG(CStr(kDD)) Then
                If CodigueraDebeIncluir(dicCodig, CStr(kDD)) Then
                    a = dicAllPrev(kDD)
                    wsDbgDD.Cells(rM, 1).value = CStr(kDD)
                    wsDbgDD.Cells(rM, 2).value = a(0)
                    tot = 0#
                    For c = 1 To 12
                        wsDbgDD.Cells(rM, 2 + c).value = NzD(a(c))
                        tot = tot + NzD(a(c))
                    Next c
                    wsDbgDD.Cells(rM, 15).value = tot
                    rM = rM + 1
                End If
            End If
        Next kDD
    End If

    ' Ao ACTUAL (derivado de dicDatos ya cargado; no se reabre el archivo)
    If Not dicDatos Is Nothing Then
       For Each kDD In dicDatos.keys
            If IsPrestacionPG2SPG(CStr(kDD)) Then
                If CodigueraDebeIncluir(dicCodig, CStr(kDD)) Then
                    a = dicDatos(kDD) ' [0]=Asignado (no se usa aqu), [1..12]=Ene..Dic
                    wsDbgDD.Cells(rM, 1).value = CStr(kDD)
                    wsDbgDD.Cells(rM, 2).value = anioSel
                    tot = 0#
                    For c = 1 To 12
                        wsDbgDD.Cells(rM, 2 + c).value = NzD(a(c))
                        tot = tot + NzD(a(c))
                    Next c
                    wsDbgDD.Cells(rM, 15).value = tot
                    rM = rM + 1
                End If
            End If
        Next kDD
    End If

    ' Formato
    If rM > 3 Then
        wsDbgDD.Range("C3:O" & rM - 1).NumberFormat = "#,##0.00"
    End If
    wsDbgDD.Columns.AutoFit

    ' ---- Debug: tamaos de diccionarios ----
    If Not agg Is Nothing Then Debug.Print "agg:", agg.count Else Debug.Print "agg: 0"
    If Not aggPrev Is Nothing Then Debug.Print "aggPrev:", aggPrev.count Else Debug.Print "aggPrev: 0"
    hits = 0

    ' ---- Datos (volcar agg actual) ----
    r = 2
    If Not agg Is Nothing Then
        If agg.count > 0 Then
            For Each k In agg.keys
                b = agg(k)   ' b(0..4)=Niveles, b(5)=Asignado, b(6..)=Ene..Dic

                ' Niveles
                wsOut.Cells(r, 1).value = b(0)
                wsOut.Cells(r, 2).value = b(1)
                wsOut.Cells(r, 3).value = b(2)
                wsOut.Cells(r, 4).value = b(3)
                wsOut.Cells(r, 5).value = b(4)

                ' Asignado
                wsOut.Cells(r, 6).value = NzD(b(5))

                ' Meses (1..mesSel)
                For i = 1 To mesSel
                    wsOut.Cells(r, 6 + i).value = NzD(b(5 + i))
                Next i

                ' Ejec. Acum = suma meses volcados
                If mesSel > 0 Then
                    acum = Application.WorksheetFunction.Sum(wsOut.Range(wsOut.Cells(r, 7), wsOut.Cells(r, 6 + mesSel)))
                Else
                    acum = 0
                End If
                wsOut.Cells(r, 6 + mesSel + 1).value = acum

                ' % Ejec. Acum / Asignado
                asig = NzD(wsOut.Cells(r, 6).value)
                If Abs(asig) > 0# Then
                    pct = acum / asig
                Else
                    pct = 0#
                End If
                wsOut.Cells(r, 6 + mesSel + 2).value = pct

                ' === Ejecutado del MES del AO ANTERIOR (col nueva antes de la variacin)
                mesVal = NzD(wsOut.Cells(r, 6 + mesSel).value)   ' este ao, mesSel
                keyN = KeyFromLevels(CStr(b(0)), CStr(b(1)), CStr(b(2)), CStr(b(3)), CStr(b(4)))

                If Not aggPrev Is Nothing And aggPrev.Exists(keyN) Then
                    prevVal = NzD(aggPrev(keyN)): hits = hits + 1
                Else
                    prevVal = 0#
                End If

                ' Escribimos la nueva columna de ejecutado previo
                wsOut.Cells(r, 6 + mesSel + 3).value = prevVal

                ' Variacin interanual
                If Abs(prevVal) > 0# Then
                    varPct = (mesVal / prevVal) - 1#
                Else
                    varPct = 0#
                End If
                wsOut.Cells(r, 6 + mesSel + 4).value = varPct

                ' debug cada 200 filas
                If (r Mod 200) = 0 Then Debug.Print "hits:", hits

                r = r + 1
            Next k
        End If
    End If

    ' ---- Formato ----
    maxR = r - 1
    lastCol = UBound(headers) + 1
    If maxR >= 2 Then
        ' Asignado + Meses + Ejec. Acum
        wsOut.Range(wsOut.Cells(2, 6), wsOut.Cells(maxR, 6 + mesSel + 1)).NumberFormat = "#,##0.00"
        ' % Ejec. Acum / Asignado
        wsOut.Range(wsOut.Cells(2, 6 + mesSel + 2), wsOut.Cells(maxR, 6 + mesSel + 2)).NumberFormat = "0.00%"
        ' Ejecutado del mes del ao anterior (nueva)
        wsOut.Range(wsOut.Cells(2, 6 + mesSel + 3), wsOut.Cells(maxR, 6 + mesSel + 3)).NumberFormat = "#,##0.00"
        ' Variacin interanual
        wsOut.Range(wsOut.Cells(2, 6 + mesSel + 4), wsOut.Cells(maxR, 6 + mesSel + 4)).NumberFormat = "0.00%"

        wsOut.Range(wsOut.Cells(1, 1), wsOut.Cells(maxR, lastCol)).Columns.AutoFit
    End If

    ' Debug final
    Debug.Print "hits final:", hits
End Sub

'==================== Helpers robustos ====================

Private Function ExtraerAsignado(ByVal rec As Variant) As Double
    On Error Resume Next
    Dim v As Variant

    ' Caso B (2D): rec(1,0) como Asignado
    Err.Clear: v = rec(1, 0)
    If Err.Number = 0 Then ExtraerAsignado = NzD(v): Exit Function

    ' Caso A (1D + array meses): rec(0) = Asignado
    Err.Clear: v = rec(0)
    If Err.Number = 0 Then ExtraerAsignado = NzD(v): Exit Function

    ExtraerAsignado = 0#
End Function

Private Function ExtraerEjArray(ByVal rec As Variant) As Variant
    On Error Resume Next
    Dim v As Variant
    Dim lb As Long, ub As Long, m As Long
    Dim arr1D() As Double

    On Error Resume Next
    ' Caso A: rec(1) es array de 12 meses
    Err.Clear: v = rec(1)
    If Err.Number = 0 Then
        If IsArray(v) Then
            On Error GoTo 0
            ExtraerEjArray = v
            Exit Function
        End If
    End If

    ' Caso nuevo: array 1D (0..12)
    If IsArray(rec) Then
        Err.Clear: lb = LBound(rec): ub = UBound(rec)
        If Err.Number = 0 Then
            If lb = 0 And ub >= 12 Then
                On Error GoTo 0
                ReDim arr1D(1 To 12)
                For m = 1 To 12
                    If m <= ub Then arr1D(m) = NzD(rec(m)) Else arr1D(m) = 0#
                Next m
                ExtraerEjArray = arr1D
                Exit Function
            End If
        End If
        On Error GoTo 0
    End If

    On Error Resume Next
    ' Caso B: 2D: construimos array meses leyendo rec(0,mes)
    Dim arr() As Double, tmp As Variant
    ReDim arr(1 To 12)
    Dim ok As Boolean: ok = True
    For m = 1 To 12
        Err.Clear: tmp = rec(0, m)
        If Err.Number <> 0 Then ok = False: Exit For
        arr(m) = NzD(tmp)
    Next m
    On Error GoTo 0

    If ok Then
        ExtraerEjArray = arr
    Else
        ExtraerEjArray = Empty ' sin info
    End If
End Function

Private Function SafeEjValue(ByVal ejArr As Variant, ByVal mes As Long, ByVal lb As Long, ByVal ub As Long) As Double
    ' tolera arrays 0..11 o 1..12
    Dim idx As Long
    If lb = 1 And ub >= 12 Then
        idx = mes
    ElseIf lb = 0 And ub >= 11 Then
        idx = mes - 1
    Else
        idx = mes ' mejor intento
    End If
    SafeEjValue = NzD(ejArr(idx))
End Function

Private Function MesAbrev(ByVal m As Long) As String
    Select Case m
        Case 1: MesAbrev = "Ene"
        Case 2: MesAbrev = "Feb"
        Case 3: MesAbrev = "Mar"
        Case 4: MesAbrev = "Abr"
        Case 5: MesAbrev = "May"
        Case 6: MesAbrev = "Jun"
        Case 7: MesAbrev = "Jul"
        Case 8: MesAbrev = "Ago"
        Case 9: MesAbrev = "Set" ' Uruguay
        Case 10: MesAbrev = "Oct"
        Case 11: MesAbrev = "Nov"
        Case 12: MesAbrev = "Dic"
        Case Else: MesAbrev = "M" & CStr(m)
    End Select
End Function

Private Function NzS(ByVal v As Variant) As String
    If IsError(v) Or IsNull(v) Then
        NzS = ""
    Else
        NzS = Trim$(CStr(v))
    End If
End Function

Private Function SafeStr(ByVal value As Variant) As String
    If IsError(value) Or IsNull(value) Or IsEmpty(value) Then
        SafeStr = ""
    Else
        SafeStr = CStr(value)
    End If
End Function

Private Function SafeArrVal(ByRef source As Variant, ByVal rowIndex As Long, Optional ByVal colIndex As Long = 1) As Variant
    If IsArray(source) Then
        SafeArrVal = source(rowIndex, colIndex)
    ElseIf rowIndex = 1 And colIndex = 1 Then
        SafeArrVal = source
    Else
        SafeArrVal = Empty
    End If
End Function

Private Function SafeArrStr(ByRef source As Variant, ByVal rowIndex As Long, Optional ByVal colIndex As Long = 1) As String
    SafeArrStr = SafeStr(SafeArrVal(source, rowIndex, colIndex))
End Function

' Diagnostica duplicados de Paso7 sin requerir referencias VBIDE
Sub DiagnosticarPaso7_SinReferencia()
    Dim vbProj As Object, vbcomp As Object, cm As Object
    Dim i As Long, s As String

    On Error GoTo TrustErr
    Set vbProj = Application.VBE.ActiveVBProject
    On Error GoTo 0

    Debug.Print String(60, "=")
    For Each vbcomp In vbProj.VBComponents
        Set cm = vbcomp.CodeModule
        For i = 1 To cm.CountOfLines
            s = LCase$(cm.lines(i, 1))
            If InStr(s, "sub paso7_agregarporniveles(") > 0 _
            Or InStr(s, "function paso7_agregarporniveles(") > 0 _
            Or InStr(s, "sub paso7_agregarporniveles_sub(") > 0 Then
                Debug.Print vbcomp.name & "  L" & i & "  ->  " & Trim$(cm.lines(i, 1))
            End If
        Next i
    Next vbcomp
    Debug.Print String(60, "=")
    Exit Sub
TrustErr:
    MsgBox "Para ejecutar el diagnstico, activ:" & vbCrLf & vbCrLf & _
           "Archivo > Opciones > Centro de confianza > Configuracin del Centro de confianza > Configuracin de macros > " & _
           "tildar 'Confiar en el acceso al modelo de proyectos de VBA'.", vbExclamation
End Sub

Sub DiagnosticarPaso8_SinReferencia()
    Dim vbProj As Object, vbcomp As Object, cm As Object
    Dim i As Long, s As String
    On Error Resume Next
    Set vbProj = Application.VBE.ActiveVBProject
    If vbProj Is Nothing Then
        MsgBox "Activ 'Confiar en el acceso al modelo de proyectos de VBA' para correr el diagnstico.", vbExclamation
        Exit Sub
    End If
    On Error GoTo 0

    Debug.Print String(60, "=")
    For Each vbcomp In vbProj.VBComponents
        Set cm = vbcomp.CodeModule
        For i = 1 To cm.CountOfLines
            s = LCase$(cm.lines(i, 1))
            If InStr(s, "sub paso8_volcaragregacion(") > 0 Or InStr(s, "function paso8_volcaragregacion(") > 0 Then
                Debug.Print vbcomp.name & "  L" & i & "  ->  " & Trim$(cm.lines(i, 1))
            End If
            If InStr(s, "paso8_volcaragregacion") > 0 And InStr(s, "sub ") = 0 And InStr(s, "function ") = 0 Then
                Debug.Print "[CALL] "; vbcomp.name & "  L" & i & "  ->  " & Trim$(cm.lines(i, 1))
            End If
        Next i
    Next vbcomp
    Debug.Print String(60, "=")
End Sub

' ==== CORE REAL ====

Private Function AgregarPorNiveles_Core(ByVal mesesConDatos As Long, _
                                        ByVal dicDatos As Object, _
                                        ByVal dicCodig As Object) As Object
    ' Validaciones defensivas para evitar 450 por tipos raros
    Debug.Assert IsObject(dicDatos)
    Debug.Assert IsObject(dicCodig) Or dicCodig Is Nothing
    If mesesConDatos < 0 Or mesesConDatos > 12 Then mesesConDatos = Application.Min(Application.Max(mesesConDatos, 0), 12)

    Dim agg As Object: Set agg = CreateObject("Scripting.Dictionary")

    Dim llave As Variant, rec As Variant
    Dim asig As Double, m As Long, ejVal As Double
    Dim ejArr As Variant, lb As Long, ub As Long
    Dim n1$, n2$, n3$, n4$, n5$, k$
    Dim niveles As Variant, bucket As Variant

    For Each llave In dicDatos.keys
        rec = dicDatos(llave)

        '--- niveles desde codiguera
        If Not dicCodig Is Nothing And dicCodig.Exists(CStr(llave)) Then
            niveles = dicCodig(CStr(llave)) ' Array(N1..N5[, Incluir])
            If Not CodigueraRecordDebeIncluir(niveles) Then GoTo NextLlave
            n1 = NzS(niveles(0)): n2 = NzS(niveles(1)): n3 = NzS(niveles(2))
            n4 = NzS(niveles(3)): n5 = NzS(niveles(4))
        Else
            ' Si no existe en la codiguera, lo consideramos "sin clasificar"
            n1 = "Sin clasificar": n2 = "": n3 = "": n4 = "": n5 = ""
        End If

        k = n1 & "|" & n2 & "|" & n3 & "|" & n4 & "|" & n5

        '--- extraer asignado + ejecuciones por mes de forma tolerante
        asig = ExtraerAsignado(rec)
        ejArr = ExtraerEjArray(rec)

        ' inicializar bucket: [N1..N5, Asig, Ej1..Ej12]
        If Not agg.Exists(k) Then
            ReDim bucket(0 To 17)
            bucket(0) = n1: bucket(1) = n2: bucket(2) = n3: bucket(3) = n4: bucket(4) = n5
            bucket(5) = 0#
            For m = 1 To 12: bucket(5 + m) = 0#: Next m
            agg.Add k, bucket
        End If

        ' sumar asignado
        agg(k)(5) = NzD(agg(k)(5)) + NzD(asig)

        ' sumar ejecuciones 1..mesesConDatos
        If IsArray(ejArr) Then
            lb = LBound(ejArr): ub = UBound(ejArr)
            For m = 1 To mesesConDatos
                ejVal = NzD(SafeEjValue(ejArr, m, lb, ub))
                agg(k)(5 + m) = NzD(agg(k)(5 + m)) + ejVal
            Next m
        End If
NextLlave:
    Next llave

    Set AgregarPorNiveles_Core = agg
End Function

' ==== HELPERS (idnticos a los que te pas) ====

'----------------- Helpers livianos -----------------

' Une los primeros n elementos de v() con sep
Private Function JoinN(ByRef v() As String, ByVal n As Long, ByVal sep As String) As String
    Dim i As Long, tmp() As String
    ReDim tmp(1 To n)
    For i = 1 To n: tmp(i) = v(i): Next
    JoinN = Join(tmp, sep)
End Function

' ltimo nivel no vaco (1..5) o 0 si todos vacos
Private Function Profundidad(ByRef v() As String) As Long
    Dim i As Long
    For i = 5 To 1 Step -1
        If Len(Trim$(v(i))) > 0 Then Profundidad = i: Exit Function
    Next
    Profundidad = 0
End Function

' Copia un arreglo de meses cualquiera (base 0 o 1) a ej(1..12)
Private Sub CopyEj(ByVal ejSrc As Variant, ByRef ej() As Double)
    Dim i As Long, lb As Long, ub As Long, idx As Long
    On Error Resume Next
    lb = LBound(ejSrc): ub = UBound(ejSrc)
    On Error GoTo 0
    For i = 1 To 12
        idx = lb + (i - 1)
        If idx >= lb And idx <= ub Then
            ej(i) = CDbl(ejSrc(idx))
        Else
            ej(i) = 0
        End If
    Next
End Sub

' Inicializa una fila agregada como Variant(1..18):
' 1..5 = niveles, 6..17 = Ene..Dic, 18 = Asignado
Private Function InitRow(ByRef niveles() As String, ByVal n As Long) As Variant
    Dim v(1 To 18) As Variant, i As Long
    For i = 1 To 5: v(i) = IIf(i <= n, niveles(i), ""): Next
    For i = 6 To 17: v(i) = 0: Next
    v(18) = 0
    InitRow = v
End Function
' suma un registro (asig + ej) a un grupo de niveles 1..n
Private Sub Agg_Add(ByRef dic As Object, ByRef niveles() As String, ByVal n As Long, _
                    ByVal asig As Double, ByRef ej() As Double)
    Dim key As String, i As Long
    key = "L" & CStr(n) & "|" & JoinN(niveles, n, "")   ' clave nica por corte

    Dim bucket As Variant  ' <- en lugar de TAgg
    If dic.Exists(key) Then
        bucket = dic(key)
    Else
        bucket = NewAggRow(niveles, n)   ' crea el row como Variant()
    End If

    ' sumar asignado
    bucket(5) = NzD(bucket(5)) + NzD(asig)

    ' sumar ejecuciones 1..12
    For i = 1 To 12
        bucket(5 + i) = NzD(bucket(5 + i)) + NzD(ej(i))
    Next

    dic(key) = bucket
End Sub

' Crea una fila de agregacin como Variant() con esta forma:
' [0]=N1, [1]=N2, [2]=N3, [3]=N4, [4]=N5, [5]=Asignado, [6..17]=Ej1..Ej12
Private Function NewAggRow(ByRef niveles() As String, ByVal n As Long) As Variant
    Dim a() As Variant, i As Long
    ReDim a(0 To 17)
    For i = 0 To 4
        a(i) = IIf(i + 1 <= n, niveles(i + 1), "")
    Next
    a(5) = 0#
    For i = 1 To 12
        a(5 + i) = 0#
    Next
    NewAggRow = a
End Function

' Devuelve el ltimo mes (1..12) que tenga ejecucin <> 0 en algn rengln
' dicDatos: por llave -> Array(Asignado, EjMeses)
' Devuelve el ltimo mes (1..12) con ejecucin <> 0 en algn rengln
' dicDatos: key -> Variant(0..12)  [0=Asignado; 1..12=Ene..Dic]
Public Function DetectarMesesConDatos(ByVal dicDatos As Object) As Long
    Dim k As Variant, a As Variant
    Dim lb As Long, ub As Long, m As Long, maxMes As Long
    maxMes = 0
    For Each k In dicDatos.keys
        a = dicDatos(k)
        If IsArray(a) Then
            On Error Resume Next
            lb = LBound(a): ub = UBound(a)
            On Error GoTo 0
            For m = 12 To 1 Step -1
                If m >= lb And m <= ub Then
                    If NzD(a(m)) <> 0 Then
                        If m > maxMes Then maxMes = m
                        Exit For
                    End If
                End If
            Next m
        End If
    Next k
    If maxMes <= 0 Then maxMes = 1
    DetectarMesesConDatos = maxMes
End Function

' Devuelve la fila de encabezados (asumo 1; ajust si uss otra)
Private Function headerRow() As Long
    headerRow = 1
End Function

' Busca el ndice de columna por nombre exacto (case-insensitive). 0 si no la encuentra.
Private Function FindCol(ByVal ws As Worksheet, ByVal headerName As String) As Long
    Dim r As Long, c As Long, lastCol As Long
    r = headerRow()
    lastCol = ws.Cells(r, ws.Columns.count).End(xlToLeft).Column
    For c = 1 To lastCol
        If StrComp(Trim$(CStr(ws.Cells(r, c).value)), headerName, vbTextCompare) = 0 Then
            FindCol = c
            Exit Function
        End If
    Next
    FindCol = 0
End Function

' Lee texto seguro de una celda
Private Function CellText(ByVal ws As Worksheet, ByVal r As Long, ByVal c As Long) As String
    If c <= 0 Then CellText = "": Exit Function
    CellText = Trim$(CStr(ws.Cells(r, c).value))
End Function

' Lee nmero seguro de una celda
Private Function CellNum(ByVal ws As Worksheet, ByVal r As Long, ByVal c As Long) As Double
    If c <= 0 Then CellNum = 0: Exit Function
    CellNum = CDbl(val(ws.Cells(r, c).value))
End Function

' Normaliza encabezados quitando espacios, puntos, guiones y subrayados (en maysculas)
Private Function NormalizeHeader(ByVal raw As Variant) As String
    Dim s As String, i As Long, ch As String, o As String
    s = UCase$(Trim$(CStr(raw)))
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If (ch >= "A" And ch <= "Z") Or (ch >= "0" And ch <= "9") Then
            o = o & ch
        End If
    Next i
    NormalizeHeader = o
End Function

' Busca encabezado tolerando variantes de espacios/puntos
Private Function FindHeaderFlex(ByVal ws As Worksheet, ParamArray aliases() As Variant) As Long
    Dim target As Variant, n As String
    Dim r As Long, lastCol As Long, c As Long
    r = headerRow()
    lastCol = ws.Cells(r, ws.Columns.count).End(xlToLeft).Column
    For Each target In aliases
        n = NormalizeHeader(target)
        If Len(n) = 0 Then GoTo NextAlias
        For c = 1 To lastCol
            If NormalizeHeader(ws.Cells(r, c).value) = n Then
                FindHeaderFlex = c
                Exit Function
            End If
        Next c
NextAlias:
    Next target
End Function

Private Function CleanKeyPart(ByVal raw As String) As String
    Dim s As String
    s = Trim$(CStr(raw))
    If Len(s) = 0 Then s = "0"
    CleanKeyPart = s
End Function

#If 0 Then
Private Function Prest_NormalizeClave(ByVal raw As Variant) As String
    Dim txt As String
    Dim tokens As Variant
    Dim cleaned() As String
    Dim i As Long
    Dim token As String
    Dim digits As String

    txt = TrimSafe(raw)
    If Len(txt) = 0 Then Exit Function

    txt = Replace$(txt, ChrW$(160), " ")
    txt = Replace$(txt, vbTab, " ")
    tokens = Split(txt, "-")
    ReDim cleaned(LBound(tokens) To UBound(tokens))

    For i = LBound(tokens) To UBound(tokens)
        If (i - LBound(tokens)) = 7 Then
            token = Prest_NormalizeUE(tokens(i))
        Else
            token = NormalizeKeyTokenZero(tokens(i))
        End If
        cleaned(i) = token
    Next i

    Prest_NormalizeClave = Join(cleaned, "-")

    Do While Len(Prest_NormalizeClave) > 0 And Left$(Prest_NormalizeClave, 1) = "-"
        Prest_NormalizeClave = Mid$(Prest_NormalizeClave, 2)
    Loop

    Do While Len(Prest_NormalizeClave) > 0 And Right$(Prest_NormalizeClave, 1) = "-"
        Prest_NormalizeClave = Left$(Prest_NormalizeClave, Len(Prest_NormalizeClave) - 1)
    Loop
End Function
#End If

Private Function Prest_RemoveAccents(ByVal txt As String) As String
    Dim accented As Variant, replacement As Variant
    Dim i As Long

    accented = Array("Á", "À", "Â", "Ã", "Ä", "á", "à", "â", "ã", "ä", _
                     "É", "È", "Ê", "Ë", "é", "è", "ê", "ë", _
                     "Í", "Ì", "Î", "Ï", "í", "ì", "î", "ï", _
                     "Ó", "Ò", "Ô", "Õ", "Ö", "ó", "ò", "ô", "õ", "ö", _
                     "Ú", "Ù", "Û", "Ü", "ú", "ù", "û", "ü", _
                     "Ñ", "ñ")
    replacement = Array("A", "A", "A", "A", "A", "a", "a", "a", "a", "a", _
                        "E", "E", "E", "E", "e", "e", "e", "e", _
                        "I", "I", "I", "I", "i", "i", "i", "i", _
                        "O", "O", "O", "O", "O", "o", "o", "o", "o", "o", _
                        "U", "U", "U", "U", "u", "u", "u", "u", _
                        "N", "n")

    For i = LBound(accented) To UBound(accented)
        txt = Replace$(txt, accented(i), replacement(i))
    Next i

    Prest_RemoveAccents = txt
End Function

Private Function Prest_IsAllZeros(ByVal txt As String) As Boolean
    txt = Replace$(txt, " ", "")
    txt = Replace$(txt, ChrW$(160), "")
    txt = Replace$(txt, "-", "")
    txt = Replace$(txt, "0", "")
    Prest_IsAllZeros = (Len(txt) = 0)
End Function

Private Function NormalizeKeyTokenZero(ByVal raw As Variant, Optional ByVal useDigitos4 As Boolean = False) As String
    Dim txt As String
    txt = TrimSafe(raw)
    If Len(txt) = 0 Then
        NormalizeKeyTokenZero = "0"
        Exit Function
    End If

    txt = Prest_RemoveAccents(txt)
    txt = Replace$(txt, vbTab, " ")
    txt = Replace$(txt, ChrW$(160), " ")
    txt = Replace$(txt, " ", "")

    If Len(txt) = 0 Then
        NormalizeKeyTokenZero = "0"
        Exit Function
    End If

    Dim digits As String
    digits = OnlyDigits(txt)
    If Len(digits) > 0 Then
        If Prest_IsAllZeros(digits) Then
            NormalizeKeyTokenZero = "0"
        ElseIf useDigitos4 Then
            NormalizeKeyTokenZero = Digitos4(digits)
        Else
            NormalizeKeyTokenZero = digits
        End If
        Exit Function
    End If

    txt = UCase$(txt)
    If Prest_IsAllZeros(txt) Then
        NormalizeKeyTokenZero = "0"
    Else
        NormalizeKeyTokenZero = txt
    End If
End Function

Private Sub Prest_SortVariantArray(ByRef arr As Variant)
    If Not IsArrayInitialized(arr) Then Exit Sub
    Dim lb As Long, ub As Long
    lb = LBound(arr)
    ub = UBound(arr)
    Dim i As Long, j As Long
    For i = lb To ub - 1
        For j = i + 1 To ub
            If Prest_CompareValues(arr(j), arr(i)) < 0 Then
                Dim tmp As Variant
                tmp = arr(i)
                arr(i) = arr(j)
                arr(j) = tmp
            End If
        Next j
    Next i
End Sub

Private Function Prest_CompareValues(ByVal a As Variant, ByVal b As Variant) As Long
    If IsNumeric(a) And IsNumeric(b) Then
        Dim na As Double, nb As Double
        na = CDbl(a)
        nb = CDbl(b)
        If na < nb Then
            Prest_CompareValues = -1
        ElseIf na > nb Then
            Prest_CompareValues = 1
        End If
    Else
        Dim sa As String, sb As String
        sa = CStr(a)
        sb = CStr(b)
        If sa < sb Then
            Prest_CompareValues = -1
        ElseIf sa > sb Then
            Prest_CompareValues = 1
        End If
    End If
End Function

Private Function Prest_JoinValues(ByVal values As Variant, Optional ByVal maxItems As Long = -1) As String
    If Not IsArray(values) Then Exit Function
    If Not IsArrayInitialized(values) Then Exit Function

    Dim lb As Long, ub As Long
    lb = LBound(values)
    ub = UBound(values)
    Dim limit As Long
    If maxItems >= 0 Then
        limit = lb + maxItems - 1
        If limit < lb Then limit = lb - 1
        If limit > ub Then limit = ub
    Else
        limit = ub
    End If

    Dim parts() As String
    Dim count As Long: count = limit - lb + 1
    If count <= 0 Then Exit Function
    ReDim parts(0 To count - 1)

    Dim i As Long
    For i = lb To limit
        parts(i - lb) = CStr(values(i))
    Next i

    Prest_JoinValues = Join(parts, ", ")
End Function

Private Sub Prest_AddSeenSPG(ByVal dic As Object, ByVal spg As String)
    If dic Is Nothing Then Exit Sub
    If Len(spg) = 0 Then Exit Sub
    If dic.Exists(spg) Then Exit Sub
    If dic.count >= 10 Then Exit Sub
    dic(spg) = True
End Sub

Private Function Prest_SourceWithCreation(ByVal filePath As String) As String
    Dim result As String
    result = filePath
    If Len(filePath) = 0 Then
        Prest_SourceWithCreation = result
        Exit Function
    End If

    On Error Resume Next
    Dim created As Date
    created = FileCreationDate(filePath)
    If Err.Number = 0 Then
        result = result & " | Created=" & Format$(created, "yyyy-mm-dd hh:nn:ss")
    End If
    Err.Clear
    Dim modified As Date
    modified = FileModificationDate(filePath)
    If Err.Number = 0 Then
        result = result & " | Modified=" & Format$(modified, "yyyy-mm-dd hh:nn:ss")
    End If
    On Error GoTo 0

    Prest_SourceWithCreation = result
End Function

Private Function BuildPrestacionesKeyFromRow(ByVal ws As Worksheet, ByVal r As Long, _
                                             ByRef cols As Variant, ByVal ueIndex As Long, _
                                             ByRef hasData As Boolean) As String
    Dim parts() As String, tmp() As String
    Dim i As Long, raw As String
    Dim idx As Long

    hasData = False
    ReDim parts(1 To 12)

    For i = 1 To 12
        If cols(i) > 0 Then
            raw = Trim$(CStr(ws.Cells(r, cols(i)).text))
            If Len(raw) > 0 Then hasData = True
            If i = ueIndex Then
                parts(i) = CleanKeyPart(Prest_NormalizeUE(ws.Cells(r, cols(i)).text))
            Else
                parts(i) = CleanKeyPart(raw)
            End If
        Else
            parts(i) = "0"
        End If
    Next i

    If Not hasData Then Exit Function

    ReDim tmp(0 To 11)
    For i = 1 To 12
        idx = i - 1
        tmp(idx) = parts(i)
    Next i

    BuildPrestacionesKeyFromRow = Prest_CanonizeKeyString(Join(tmp, "-"))
End Function

Private Function NewPrestRecord() As Variant
    Dim arr(0 To 12) As Double
    NewPrestRecord = arr
End Function

Private Function GetPrestRecord(ByRef dicDatos As Object, ByVal llave As String) As Variant
    Dim rec As Variant, m As Long

    If dicDatos.Exists(llave) Then
        rec = dicDatos(llave)
    End If

    If IsArray(rec) Then
        On Error Resume Next
        Dim lb As Long, ub As Long
        lb = LBound(rec)
        ub = UBound(rec)
        If Err.Number = 0 Then
            If lb = 0 And ub >= 12 Then
                On Error GoTo 0
                GetPrestRecord = rec
                Exit Function
            ElseIf ub >= 1 Then
                Dim tmp As Variant
                tmp = rec(1)
                If IsArray(tmp) Then
                    Dim arr(0 To 12) As Double
                    arr(0) = NzD(rec(0))
                    For m = 1 To 12
                        On Error Resume Next
                        arr(m) = NzD(tmp(m))
                        On Error GoTo 0
                    Next m
                    GetPrestRecord = arr
                    Exit Function
                End If
            End If
        End If
        On Error GoTo 0
    End If

    GetPrestRecord = NewPrestRecord()
End Function

Private Function Prestaciones_NormalizeYesNo(ByVal v As Variant) As String
    Dim s As String

    On Error GoTo salir
    s = UCase$(Trim$(CStr(v)))
    If LenB(s) = 0 Then GoTo salir

    s = Replace(s, "", "A")
    s = Replace(s, "", "A")
    s = Replace(s, "", "A")
    s = Replace(s, "", "A")
    s = Replace(s, "", "E")
    s = Replace(s, "", "E")
    s = Replace(s, "", "E")
    s = Replace(s, "", "E")
    s = Replace(s, "", "I")
    s = Replace(s, "", "I")
    s = Replace(s, "", "I")
    s = Replace(s, "", "I")
    s = Replace(s, "", "O")
    s = Replace(s, "", "O")
    s = Replace(s, "", "O")
    s = Replace(s, "", "O")
    s = Replace(s, "", "U")
    s = Replace(s, "", "U")
    s = Replace(s, "", "U")
    s = Replace(s, "", "U")
    s = Replace(s, "", "N")

    s = Replace(s, " ", "")
    s = Replace(s, ".", "")
    s = Replace(s, ",", "")
    s = Replace(s, ";", "")
    s = Replace(s, "-", "")
    s = Replace(s, "_", "")
    s = Replace(s, "/", "")
    s = Replace(s, "\", "")
    s = Replace(s, "", "")
    s = Replace(s, "!", "")
    s = Replace(s, "?", "")
    s = Replace(s, Chr$(34), "")

salir:
    Prestaciones_NormalizeYesNo = s
End Function

Private Function Prest_IncluirFromValue(ByVal raw As Variant, Optional ByVal defaultValue As Boolean = True) As Boolean
    Dim token As String

    token = Prestaciones_NormalizeYesNo(raw)
    token = Replace$(token, "", "I")
    If LenB(token) = 0 Then
        Prest_IncluirFromValue = defaultValue
        Exit Function
    End If

    If IsNumeric(token) Then
        Prest_IncluirFromValue = (val(token) <> 0)
        Exit Function
    End If

    Select Case token
        Case "NO", "N", "FALSE", "FALSO"
            Prest_IncluirFromValue = False
        Case "SI", "S", "TRUE", "VERDADERO", "YES", "Y"
            Prest_IncluirFromValue = True
        Case Else
            Prest_IncluirFromValue = defaultValue
    End Select
End Function

Private Function CodigueraRecordDebeIncluir(ByVal niveles As Variant, Optional ByVal defaultValue As Boolean = True) As Boolean
    On Error GoTo salir

    If IsArray(niveles) Then
        If UBound(niveles) >= 5 Then
            Select Case VarType(niveles(5))
                Case vbBoolean
                    CodigueraRecordDebeIncluir = CBool(niveles(5))
                    Exit Function
                Case vbString
                    CodigueraRecordDebeIncluir = Prest_IncluirFromValue(CStr(niveles(5)), defaultValue)
                    Exit Function
                Case vbByte, vbInteger, vbLong, vbSingle, vbDouble, vbCurrency
                    CodigueraRecordDebeIncluir = (NzD(niveles(5)) <> 0)
                    Exit Function
                Case Else
                    If Not IsEmpty(niveles(5)) Then
                        CodigueraRecordDebeIncluir = Prest_IncluirFromValue(niveles(5), defaultValue)
                        Exit Function
                    End If
            End Select
        End If
    End If

salir:
    CodigueraRecordDebeIncluir = defaultValue
End Function

Private Function CodigueraDebeIncluir(ByVal dicCodig As Object, ByVal key As String, Optional ByVal defaultValue As Boolean = True) As Boolean
    Dim niveles As Variant
    Dim key0 As String

    CodigueraDebeIncluir = defaultValue
    If dicCodig Is Nothing Then Exit Function
    If LenB(key) = 0 Then Exit Function

    If dicCodig.Exists(key) Then
        niveles = dicCodig(key)
        CodigueraDebeIncluir = CodigueraRecordDebeIncluir(niveles, defaultValue)
        Exit Function
    End If

    key0 = CanonKey_ZerosForMatch(key)
    If dicCodig.Exists(key0) Then
        niveles = dicCodig(key0)
        CodigueraDebeIncluir = CodigueraRecordDebeIncluir(niveles, defaultValue)
    End If
End Function

Private Function MonthFromValue(ByVal v As Variant) As Long
    Dim m As Long, s As String
    On Error Resume Next
    m = Month(CDate(v))
    If Err.Number <> 0 Then
        Err.Clear
        s = Trim$(CStr(v))
        If Len(s) > 0 Then m = Month(CDate(s))
    End If
    On Error GoTo 0
    MonthFromValue = m
End Function

' ltima fila con datos en una columna
Private Function LastRowIn(ByVal ws As Worksheet, ByVal c As Long) As Long
    If c <= 0 Then
        LastRowIn = ws.Cells(ws.Rows.count, 1).End(xlUp).row
    Else
        LastRowIn = ws.Cells(ws.Rows.count, c).End(xlUp).row
    End If
End Function

' Intenta construir la Llave presupuestal: primero Llave; si no, combina columnas comunes.
Private Sub AppendLlavePart(ByRef s As String, ByVal v As String)
    If Len(v) = 0 Then Exit Sub
    If Len(s) = 0 Then
        s = v
    Else
        s = s & "-" & v
    End If
End Sub

Private Function CleanUECode(ByVal raw As String) As String
    Dim i As Long, ch As String, tmp As String
    raw = Trim$(raw)
    For i = 1 To Len(raw)
        ch = Mid$(raw, i, 1)
        If ch >= "0" And ch <= "9" Then
            tmp = tmp & ch
        ElseIf Len(tmp) > 0 Then
            Exit For
        End If
    Next i
    If Len(tmp) > 0 Then
        CleanUECode = tmp
    Else
        CleanUECode = raw
    End If
End Function

Private Function CellMonth(ByVal ws As Worksheet, ByVal r As Long, ByVal c As Long) As Long
    Dim v As Variant, s As String
    If c <= 0 Then Exit Function
    v = ws.Cells(r, c).value
    If IsDate(v) Then
        CellMonth = Month(CDate(v))
        Exit Function
    End If
    s = Trim$(CStr(v))
    If Len(s) = 0 Then Exit Function
    s = Replace(s, "T", " ")
    s = Replace(s, "/", "-")
    If Len(s) >= 10 Then
        If Mid$(s, 5, 1) = "-" Then
            CellMonth = val(Mid$(s, 6, 2))
        ElseIf Mid$(s, 3, 1) = "-" Then
            CellMonth = val(Mid$(s, 4, 2))
        End If
    End If
End Function

Private Function BuildLlaveFromRow(ByVal ws As Worksheet, ByVal r As Long, _
                                   ByVal colLlave As Long, _
                                   ByVal colFinac As Long, ByVal colDerF As Long, _
                                   ByVal colPG As Long, ByVal colSpg As Long, _
                                   ByVal colProy As Long, ByVal colRubro As Long, _
                                   ByVal colRAux As Long, ByVal colUE As Long, _
                                   ByVal colObra As Long, ByVal colDerObra As Long, _
                                   ByVal colServ As Long, ByVal colSNIP As Long) As String
    Dim L As String
    If colLlave > 0 Then
        L = CellText(ws, r, colLlave)
        If Len(L) > 0 Then BuildLlaveFromRow = L: Exit Function
    End If

    Dim s As String
    AppendLlavePart s, CellText(ws, r, colFinac)
    AppendLlavePart s, CellText(ws, r, colDerF)
    AppendLlavePart s, CellText(ws, r, colPG)
    AppendLlavePart s, CellText(ws, r, colSpg)
    AppendLlavePart s, CellText(ws, r, colProy)
    AppendLlavePart s, CellText(ws, r, colRubro)
    AppendLlavePart s, CellText(ws, r, colRAux)
    If colUE > 0 Then AppendLlavePart s, CleanUECode(CellText(ws, r, colUE))
    AppendLlavePart s, CellText(ws, r, colObra)
    AppendLlavePart s, CellText(ws, r, colDerObra)
    AppendLlavePart s, CellText(ws, r, colServ)
    AppendLlavePart s, CellText(ws, r, colSNIP)

    If Len(s) = 0 Then s = "LLAVE_SIN_DATOS_" & r
    BuildLlaveFromRow = s
End Function

Private Function TryCols(ByVal ws As Worksheet, ParamArray names() As Variant) As Long
    Dim v As Variant, col As Long
    For Each v In names
        col = FindCol(ws, CStr(v))    ' usa tu FindCol existente
        If col > 0 Then
            TryCols = col
            Exit Function
        End If
    Next v
End Function

'================ PASO 3  CODIGUERA ========================
Public Function Paso3_CargarCodiguera(ByRef dicDatos As Object, ByVal dicCodig As Object) As Long
    Dim llave As Variant, rec As Variant, k As String
    If dicDatos Is Nothing Then Exit Function
    If dicCodig Is Nothing Then Exit Function

    For Each llave In dicCodig.keys
        k = Trim$(CStr(llave))
        If Len(k) > 0 Then
            rec = GetPrestRecord(dicDatos, k)
            dicDatos(k) = rec
            Paso3_CargarCodiguera = Paso3_CargarCodiguera + 1
        End If
    Next llave
End Function

' ======================
' PASO 4: Asignados  (respeta "procesar inactivas")
' ======================
Public Sub Paso4_CargarAsignados(ByVal ws As Worksheet, ByRef dicDatos As Object, _
                                 ByRef contUsados As Long, ByRef contIgnorados As Long, _
                                 ByVal procesarInactivas As Boolean, _
                                 ByVal dicCodig As Object)
    Dim data As Variant, nR As Long, nC As Long
    Dim cAsig As Long, cUE As Long, cPG As Long, cSpg As Long, cFinac As Long, cDerF As Long
    Dim cProy As Long, cRubro As Long, cRAux As Long, cObra As Long, cDerObra As Long
    Dim cServ As Long, cSniip As Long, cEstado As Long   ' <<--- AQUI
    Dim r As Long, k As String, v As Double, ue As String
    Dim row13 As Variant

    contUsados = 0: contIgnorados = 0

    With ws.UsedRange
        data = .Value2
    End With
    If IsEmpty(data) Then Exit Sub
    nR = UBound(data, 1): nC = UBound(data, 2)

    ' --- Resolver ndices ---
    cAsig = HIdx(data, nC, "Asignado", "Crdito inicial", "Monto asignado")
    cUE = HIdx(data, nC, "UE", "Unidad ejecutora")
    cPG = HIdx(data, nC, "PG", "PG Código numérico")
    cSpg = HIdx(data, nC, "Spg", "Spg Código numérico")
    cFinac = HIdx(data, nC, "Finac", "Finac Código numérico")
    cDerF = HIdx(data, nC, "Der F", "Der-F", "Der-F Código numérico")
    cProy = HIdx(data, nC, "Proyecto", "Proy")
    cRubro = HIdx(data, nC, "Rubro", "Rubro Código numérico")
    cRAux = HIdx(data, nC, "R. Aux", "R.Aux", "R. Aux Código numérico")
    cObra = HIdx(data, nC, "Obra", "Obra Código numérico")
    cDerObra = HIdx(data, nC, "Der. Obra", "Der Obra", "Der. Obra Código numérico")
    cServ = HIdx(data, nC, "Serv", "Serv Código numérico")
    cSniip = HIdx(data, nC, "SNIP", "SNIIP", "SNIP Código numérico")

    ' --- Validar headers ---
    EnsureHeader ws, cAsig, "Asignado", "Crdito inicial", "Monto asignado"
    EnsureHeader ws, cUE, "UE", "Unidad ejecutora"
    EnsureHeader ws, cPG, "PG", "PG Código numérico"
    EnsureHeader ws, cSpg, "Spg", "Spg Código numérico"
    EnsureHeader ws, cFinac, "Finac", "Finac Código numérico"
    EnsureHeader ws, cDerF, "Der F", "Der-F", "Der-F Código numérico"
    EnsureHeader ws, cProy, "Proyecto", "Proy"
    EnsureHeader ws, cRubro, "Rubro", "Rubro Código numérico"
    EnsureHeader ws, cRAux, "R. Aux", "R.Aux", "R. Aux Código numérico"
    EnsureHeader ws, cObra, "Obra", "Obra Código numérico"
    EnsureHeader ws, cDerObra, "Der. Obra", "Der Obra", "Der. Obra Código numérico"
    EnsureHeader ws, cServ, "Serv", "Serv Código numérico"
    EnsureHeader ws, cSniip, "SNIP", "SNIIP", "SNIP Código numérico"

    ' === 3) Loop de carga ===
    For r = 2 To nR
        v = NzD(data(r, cAsig))
        If v <> 0 Then
            ' 3.2 Prestaciones: PG=2 y SPG?{51,55,57,59}
            If Not EsPrestacion(data(r, cPG), data(r, cSpg)) Then
                contIgnorados = contIgnorados + 1: GoTo NextA
            End If
            ' 3.3 UE viene con texto: quedarnos con los dgitos
            ue = OnlyDigits(CStr(data(r, cUE)))
            ' 3.4 Clave y suma al diccionario
            k = BuildKeyPrest( _
                    data(r, cFinac), data(r, cDerF), data(r, cPG), data(r, cSpg), _
                    data(r, cProy), data(r, cRubro), data(r, cRAux), ue, _
                    data(r, cObra), data(r, cDerObra), data(r, cServ), data(r, cSniip))
            k = CanonKey(k)

                        If Not CodigueraDebeIncluir(dicCodig, k) Then
                contIgnorados = contIgnorados + 1
                GoTo NextA
            End If

            row13 = GetPrestRecord(dicDatos, k)   ' Variant(0..12): [0]=Asignado, [1..12]=Ene..Dic
            row13(0) = NzD(row13(0)) + NzD(v)
            dicDatos(k) = row13

            contUsados = contUsados + 1
        Else
            contIgnorados = contIgnorados + 1
        End If
NextA:
        If (r And &H3FF) = 0 Then DoEvents
    Next r
End Sub

' ======================
' PASO 5: Ejecuciones (respeta mesCorte e inactivas)
' ======================
Public Sub Paso5_CargarEjecuciones(ByVal ws As Worksheet, ByRef dicDatos As Object, _
                                   ByRef mesesConDatos As Long, ByRef contUsados As Long, _
                                   ByRef contIgnorados As Long, ByVal mesCorte As Long, _
                                   ByVal procesarInactivas As Boolean, _
                                   ByVal dicCodig As Object)
    Dim data As Variant, nR As Long, nC As Long
    Dim cFinac As Long, cDerF As Long, cPG As Long, cSpg As Long, cProy As Long
    Dim cRubro As Long, cRAux As Long, cUE As Long, cObra As Long, cDerObra As Long
    Dim cServ As Long, cSniip As Long, cFecVal As Long, cImp As Long, cEstado As Long
    Dim r As Long, k As String, v As Double, m As Long
    Dim row13 As Variant

    ' Inicializacin de contadores
    mesesConDatos = 0: contUsados = 0: contIgnorados = 0

    With ws.UsedRange
        data = .Value2
    End With
    If IsEmpty(data) Then Exit Sub
    nR = UBound(data, 1): nC = UBound(data, 2)

    ' --- Resolver ndices (HIdx) ---
    cFinac = HIdx(data, nC, "Finac Código numérico", "Finac")
    cDerF = HIdx(data, nC, "Der-F Código numérico", "Der-F", "Der F")
    cPG = HIdx(data, nC, "PG Código numérico", "PG")
    cSpg = HIdx(data, nC, "Spg Código numérico", "Spg")
    cProy = HIdx(data, nC, "Proyecto", "Proy", "Proyecto Código numérico")
    cRubro = HIdx(data, nC, "Rubro Código numérico", "Rubro")
    cRAux = HIdx(data, nC, "R. Aux Código numérico", "R. Aux", "R.Aux")
    cUE = HIdx(data, nC, "UE Código numérico", "UE Cod num", "UE")
    cObra = HIdx(data, nC, "Obra Código numérico", "Obra")
    cDerObra = HIdx(data, nC, "Der. Obra Código numérico", "Der. Obra", "Der Obra")
    cServ = HIdx(data, nC, "Serv Código numérico", "Serv")
    cSniip = HIdx(data, nC, "SNIP Código numérico", "SNIIP", "SNIP")
    cFecVal = HIdx(data, nC, "Fecha valor", "Fecha de valor", "Fecha Valor")
    cImp = HIdx(data, nC, "Importe moneda nacional", "Importe en moneda nacional", "Importe MN", "Importe")
    cEstado = HIdx(data, nC, "Estado del registro", "Estado", "Situacin", "Situacin", "Vigencia")

    ' --- Validar headers (EnsureHeader es Sub) ---
    EnsureHeader ws, cFinac, "Finac Código numérico", "Finac"
    EnsureHeader ws, cDerF, "Der-F Código numérico", "Der-F", "Der F"
    EnsureHeader ws, cPG, "PG Código numérico", "PG"
    EnsureHeader ws, cSpg, "Spg Código numérico", "Spg"
    EnsureHeader ws, cProy, "Proyecto", "Proy"
    EnsureHeader ws, cRubro, "Rubro Código numérico", "Rubro"
    EnsureHeader ws, cRAux, "R. Aux Código numérico", "R. Aux", "R.Aux"
    EnsureHeader ws, cUE, "UE Código numérico", "UE Cod num", "UE"
    EnsureHeader ws, cObra, "Obra Código numérico", "Obra"
    EnsureHeader ws, cDerObra, "Der. Obra Código numérico", "Der. Obra", "Der Obra"
    EnsureHeader ws, cServ, "Serv Código numérico", "Serv"
    EnsureHeader ws, cSniip, "SNIP Código numérico", "SNIIP", "SNIP"
    EnsureHeader ws, cFecVal, "Fecha valor", "Fecha de valor", "Fecha Valor"
    EnsureHeader ws, cImp, "Importe moneda nacional", "Importe en moneda nacional", "Importe MN", "Importe"
    EnsureHeader ws, cEstado, "Estado del registro", "Estado", "Situacin", "Situacin", "Vigencia"

    For r = 2 To nR
        ' 1) Mes vlido
        m = MesDe(data(r, cFecVal))
        If m < 1 Or m > 12 Then contIgnorados = contIgnorados + 1: GoTo NextR

        ' 2) Corte por mes del panel
        If m > mesCorte Then GoTo NextR

        ' 3) Prestaciones: PG=2 y SPG?{51,55,57,59}
        If Not EsPrestacion(data(r, cPG), data(r, cSpg)) Then
            contIgnorados = contIgnorados + 1: GoTo NextR
        End If

        ' 4) Inactivas (si corresponde)
        If Not procesarInactivas And cEstado > 0 Then
            If EsInactivoText(data(r, cEstado)) Then
                contIgnorados = contIgnorados + 1: GoTo NextR
            End If
        End If

        ' 5) Importe
        v = NzD(data(r, cImp))
        If v = 0 Then contIgnorados = contIgnorados + 1: GoTo NextR

        ' 6) Clave y suma
        k = BuildKeyPrest( _
                data(r, cFinac), data(r, cDerF), data(r, cPG), data(r, cSpg), _
                data(r, cProy), data(r, cRubro), data(r, cRAux), data(r, cUE), _
                data(r, cObra), data(r, cDerObra), data(r, cServ), data(r, cSniip))
        k = CanonKey(k)

        If Not CodigueraDebeIncluir(dicCodig, k) Then
            contIgnorados = contIgnorados + 1
            GoTo NextR
        End If

        row13 = GetPrestRecord(dicDatos, k)      ' [0]=Asignado, [1..12]=Ene..Dic
        row13(m) = NzD(row13(m)) + v
        dicDatos(k) = row13

        If m > mesesConDatos Then mesesConDatos = m
        contUsados = contUsados + 1
NextR:
        If (r And &H3FF) = 0 Then DoEvents
    Next r

    '(Opcional) Debug si no se us nada:
    If contUsados = 0 Then
        On Error Resume Next
        Dim dbg As Worksheet, rr As Long, maxR As Long
        Set dbg = ws.parent.Worksheets.Add(After:=ws): dbg.name = "Debug_Paso5"
        dbg.Range("A1:F1").value = Array("Fila", "Fecha valor (raw)", "Mes", "Importe MN", "UE", "Obs")
        rr = 2: maxR = nR: If maxR > 200 Then maxR = 200
        For r = 2 To maxR
            dbg.Cells(rr, 1).value = r
            dbg.Cells(rr, 2).value = data(r, cFecVal)
            dbg.Cells(rr, 3).value = MesDe(data(r, cFecVal))
            dbg.Cells(rr, 4).value = NzD(data(r, cImp))
            dbg.Cells(rr, 5).value = data(r, cUE)
            dbg.Cells(rr, 6).value = IIf(NzD(data(r, cImp)) = 0, "IMP=0", IIf(MesDe(data(r, cFecVal)) = 0, "MES=0", "OK"))
            rr = rr + 1
        Next r
        On Error GoTo 0
    End If

' --- DEBUG (temporal) ---
If contUsados > 0 Then
    On Error Resume Next
    Dim wsDbg As Worksheet, cnt As Long: cnt = 0
    Set wsDbg = ws.parent.Worksheets.Add(After:=ws): wsDbg.name = "DEBUG_dicDatos"
    wsDbg.[A1:D1].value = Array("Clave", "Asignado", "Ene", "Feb")

    Dim kdbg As Variant
    For Each kdbg In dicDatos.keys
        row13 = dicDatos(kdbg)
        If NzD(row13(0)) <> 0 Or NzD(row13(1)) <> 0 Or NzD(row13(2)) <> 0 Then
            cnt = cnt + 1
            wsDbg.Cells(cnt + 1, 1).value = CStr(kdbg)
            wsDbg.Cells(cnt + 1, 2).value = NzD(row13(0))
            wsDbg.Cells(cnt + 1, 3).value = NzD(row13(1))
            wsDbg.Cells(cnt + 1, 4).value = NzD(row13(2))
            If cnt >= 100 Then Exit For
        End If
    Next kdbg
    On Error GoTo 0
End If
End Sub

Private Function BuildKeyPrest(ByVal finac As Variant, ByVal derf As Variant, _
                               ByVal pg As Variant, ByVal spg As Variant, _
                               ByVal proy As Variant, ByVal rubro As Variant, _
                               ByVal raux As Variant, ByVal ue2 As Variant, _
                               ByVal obra As Variant, ByVal derObra As Variant, _
                               ByVal serv As Variant, ByVal sniip As Variant) As String
    BuildKeyPrest = Prest_CanonKey(finac, derf, pg, spg, proy, rubro, raux, ue2, obra, derObra, serv, sniip)
End Function

Private Function IsPrestacionPG2SPG(ByVal kc As String) As Boolean
    On Error GoTo FIN
    Dim p() As String
    p = Split(kc, "-")
    If UBound(p) >= 3 Then
        If p(2) = "2" Then
            Select Case p(3)
                Case "51", "55", "57", "59"
                    IsPrestacionPG2SPG = True
            End Select
        End If
    End If
FIN:
End Function

Private Sub EnsureHeader(ByVal ws As Worksheet, ByVal idx As Long, ParamArray labels())
    If idx <> 0 Then Exit Sub
    Must False, HeaderMissingMessage(ws, labels)
End Sub

Private Function HeaderMissingMessage(ByVal ws As Worksheet, ByVal labels As Variant) As String
    HeaderMissingMessage = "No encontre columna " & HeaderLabelList(labels) & " en la hoja " & ws.name
End Function

Private Function HeaderLabelList(ByVal labels As Variant) As String
    Dim i As Long, first As Long, last As Long
    Dim buf As String
    first = LBound(labels)
    last = UBound(labels)
    For i = first To last
        If i > first Then buf = buf & " / "
        buf = buf & "'" & CStr(labels(i)) & "'"
    Next i
    HeaderLabelList = buf
End Function

Private Function Canon(ByVal s As String) As String
    s = Trim$(s)
    s = Replace$(s, ChrW$(160), " ")
    Do While InStr(s, "  ") > 0: s = Replace$(s, "  ", " "): Loop
    s = Replace$(s, ChrW$(8211), "-")
    s = Replace$(s, ChrW$(8212), "-")
    s = Replace$(s, ChrW$(8209), "-")
    s = Replace$(s, ChrW$(8230), "")
    s = LCase$(s)

    s = Replace$(s, "á", "a"): s = Replace$(s, "é", "e")
    s = Replace$(s, "í", "i"): s = Replace$(s, "ó", "o")
    s = Replace$(s, "ú", "u"): s = Replace$(s, "ü", "u")
    s = Replace$(s, "ñ", "n")

    Canon = s
End Function

Private Function HIdx(ByRef data As Variant, ByVal nC As Long, ParamArray labels()) As Long
    Dim j As Long, lbl As Variant, head As String
    For j = 1 To nC
        head = Canon(CStr(data(1, j)))
        For Each lbl In labels
            If head = Canon(CStr(lbl)) Then
                HIdx = j
                Exit Function
            End If
        Next lbl
    Next j
    HIdx = 0
End Function

Public Function AddOrClearSheet(ByVal wb As Workbook, ByVal name As String) As Worksheet
    On Error Resume Next
    Set AddOrClearSheet = wb.Worksheets(name)
    On Error GoTo 0
    If AddOrClearSheet Is Nothing Then
        Set AddOrClearSheet = wb.Worksheets.Add(After:=wb.Worksheets(wb.Worksheets.count))
        AddOrClearSheet.name = name
    Else
        AddOrClearSheet.Cells.Clear
    End If
End Function

'-----------------------------------------
' Carga/expone un diccionario: Llave -> Array(Nivel_1..Nivel_5)
' Busca la hoja "Codiguera" en:
'   1) Este libro (ThisWorkbook)
'   2) Cualquier libro abierto (si se llama Codiguera_Prestaciones*.xls*)
'   3) Archivo "Codiguera_Prestaciones.xlsx" junto al .xlsm o en \DatosDescargados\
'-----------------------------------------

Public Function GetCodiguera() As Object
    Static cache As Object
    If Not cache Is Nothing Then Set GetCodiguera = cache: Exit Function

    Dim d As String: d = SP_Base() & "\Codiguera"
    If Dir$(d, vbDirectory) = "" Then Err.Raise vbObjectError + 7401, "GetCodiguera", "No existe carpeta Codiguera: " & d

    Dim p As String: p = LastFileByCreate(d, "*.xls*")
    If Len(p) = 0 Then Err.Raise vbObjectError + 7402, "GetCodiguera", "No hay archivos de codiguera en: " & d

    Dim wb As Workbook, ws As Worksheet
    Set wb = Workbooks.Open(fileName:=p, readOnly:=True, UpdateLinks:=0, AddToMru:=False)
    Set ws = wb.Worksheets(1)

    Dim keyCol As Long, n1Col As Long, n2Col As Long, n3Col As Long, n4Col As Long, n5Col As Long
    Dim incCol As Long
    keyCol = Codi_FindCol(ws, Array("Clave", "Código", "Codigo")): If keyCol = 0 Then keyCol = 1
    n1Col = Codi_FindCol(ws, Array("Nivel_1", "Nivel1", "N1")):    If n1Col = 0 Then n1Col = 2
    n2Col = Codi_FindCol(ws, Array("Nivel_2", "Nivel2", "N2")):    If n2Col = 0 Then n2Col = 3
    n3Col = Codi_FindCol(ws, Array("Nivel_3", "Nivel3", "N3")):    If n3Col = 0 Then n3Col = 4
    n4Col = Codi_FindCol(ws, Array("Nivel_4", "Nivel4", "N4")):    If n4Col = 0 Then n4Col = 5
    n5Col = Codi_FindCol(ws, Array("Nivel_5", "Nivel5", "N5")):    If n5Col = 0 Then n5Col = 6
    incCol = Codi_FindCol(ws, Array("Incluir", "Incluir?", "Incluir_si", "Incluir si", "Incluir?", "Inclur"))

    Dim r As Long, rMax As Long: rMax = ws.Cells(ws.Rows.count, keyCol).End(xlUp).row
    Dim dic As Object: Set dic = CreateObject("Scripting.Dictionary")
    Dim k As String, v As Variant
    Dim incluirFlag As Boolean

    For r = 2 To rMax
        k = Trim$(CStr(ws.Cells(r, keyCol).value))
        If Len(k) > 0 Then
            incluirFlag = True
            If incCol > 0 Then incluirFlag = Prest_IncluirFromValue(ws.Cells(r, incCol).value, True)
            v = Array( _
                CStr(ws.Cells(r, n1Col).value), _
                CStr(ws.Cells(r, n2Col).value), _
                CStr(ws.Cells(r, n3Col).value), _
                CStr(ws.Cells(r, n4Col).value), _
                CStr(ws.Cells(r, n5Col).value), _
                incluirFlag)
            dic(k) = v
        End If
    Next

    wb.Close saveChanges:=False
    Set cache = dic
    Set GetCodiguera = cache
End Function

Private Function Codi_FindCol(ByVal ws As Worksheet, ByVal names As Variant) As Long
    Dim v As Variant, c As Range
    For Each v In names
        Set c = ws.Rows(1).find(What:=CStr(v), LookAt:=xlWhole, LookIn:=xlValues, MatchCase:=False)
        If Not c Is Nothing Then Codi_FindCol = c.Column: Exit Function
        Set c = ws.Rows(1).find(What:=CStr(v), LookAt:=xlPart, LookIn:=xlValues, MatchCase:=False)
        If Not c Is Nothing Then Codi_FindCol = c.Column: Exit Function
    Next
End Function

Private Sub LoadCodigueraFromSheet(ByVal ws As Worksheet, ByVal dict As Object)
    Dim hdr As Range, cKey As Long, c1 As Long, c2 As Long, c3 As Long, c4 As Long, c5 As Long
    Dim lastRow As Long, i As Long, k As String
    Dim n1 As String, n2 As String, n3 As String, n4 As String, n5 As String

    Set hdr = ws.Rows(1)
    cKey = FindCol(hdr, Array("Llave", "Llave_Presupuestal", "Clave", "Key"))
    c1 = FindCol(hdr, Array("Nivel_1", "Nivel 1", "N1"))
    c2 = FindCol(hdr, Array("Nivel_2", "Nivel 2", "N2"))
    c3 = FindCol(hdr, Array("Nivel_3", "Nivel 3", "N3"))
    c4 = FindCol(hdr, Array("Nivel_4", "Nivel 4", "N4"))
    c5 = FindCol(hdr, Array("Nivel_5", "Nivel 5", "N5"))
    
    If cKey = 0 Or c1 = 0 Then Exit Sub ' sin llave o sin nivel mnimo, no cargamos
    
    lastRow = ws.Cells(ws.Rows.count, cKey).End(xlUp).row
    For i = 2 To lastRow
        k = Trim$(CStr(ws.Cells(i, cKey).value))
        If Len(k) > 0 Then
            n1 = NzS(ws.Cells(i, c1).value)
            n2 = IIf(c2 > 0, NzS(ws.Cells(i, c2).value), "")
            n3 = IIf(c3 > 0, NzS(ws.Cells(i, c3).value), "")
            n4 = IIf(c4 > 0, NzS(ws.Cells(i, c4).value), "")
            n5 = IIf(c5 > 0, NzS(ws.Cells(i, c5).value), "")
            dict(k) = Array(n1, n2, n3, n4, n5)
        End If
    Next i
End Sub

Private Function FileExists(ByVal path As String) As Boolean
    On Error Resume Next
    FileExists = (Len(Dir$(path)) > 0)
    On Error GoTo 0
End Function

Private Function IO_CargarEntradas() As TEntradasPrest
    Dim t As TEntradasPrest

    ' Asegura contexto base y resolucin de fuentes comunes
    InitReportContext True

    ' Rutas desde modFuentes
    t.rutaAsignados = rutaAsignados()
    t.rutaEjecuciones = rutaEjecuciones()

    ' Nombres de hoja por defecto (ajustar si difieren)
    t.nombreHojaAsignados = "Datos"
    t.nombreHojaEjecuciones = "VistaGlobal"

    ' === Periodo (por ahora: fecha actual; si luego tens una celda/selector, lo seteamos desde ah) ===
    t.anio = Year(Date)
    t.ao = t.anio
    t.mes = Month(Date)

    IO_CargarEntradas = t
End Function

Public Function lastRow(ByVal ws As Worksheet, Optional ByVal col As Long = 1) As Long
    On Error Resume Next
    lastRow = ws.Cells(ws.Rows.count, col).End(xlUp).row
    If lastRow < 1 Then lastRow = 1
    On Error GoTo 0
End Function

Private Function EnsureSheet(ByVal name As String) As Worksheet
    On Error Resume Next
    Set EnsureSheet = ThisWorkbook.Worksheets(name)
    On Error GoTo 0
    If EnsureSheet Is Nothing Then
        Set EnsureSheet = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Sheets(ThisWorkbook.Sheets.count))
        EnsureSheet.name = name
    End If
End Function

' === Utilitarios ===

' Devuelve la PRIMER ruta existente (carpeta o archivo). Si falla, muestra qu intent.
Private Function ResolverRuta(ByVal candidatos As Variant, ByVal etiqueta As String) As String
    Dim i As Long, p As String, intentos As String
    For i = LBound(candidatos) To UBound(candidatos)
        p = CStr(candidatos(i))
        If Len(p) > 0 Then
            If (Dir$(p, vbDirectory) <> "") Or (Len(Dir$(p))) > 0 Then
                ResolverRuta = p
                Exit Function
            End If
            intentos = intentos & vbCrLf & "  - " & p
        End If
    Next
    Err.Raise vbObjectError + 530, "ResolverRuta", _
              "No se encontr carpeta/archivo de " & etiqueta & " bajo la BASE = " & SP_Base() & vbCrLf & _
              "Intent:" & intentos
End Function

' Devuelve el archivo ms nuevo por **fecha de creacin** (no modificacin)
Public Function UltimoArchivoPorCreacion(ByVal folder As String, _
                                         Optional ByVal patron As String = "*.xls*") As String
    UltimoArchivoPorCreacion = LatestExcelByCreation(folder, patron)
End Function

' Devuelve la fecha de creacin del archivo (fallback a modificacin si falla)
Private Function FileCreationDate(ByVal filePath As String) As Date
    On Error GoTo Fallback
    Dim fso As Object
    Set fso = CreateObject("Scripting.FileSystemObject")
    FileCreationDate = fso.GetFile(filePath).DateCreated
    Exit Function
Fallback:
    On Error GoTo 0
    FileCreationDate = FileDateTime(filePath)
End Function

' Devuelve la fecha de ltima modificacin del archivo (fallback a FileDateTime)
Private Function FileModificationDate(ByVal filePath As String) As Date
    On Error GoTo FALLBACK_MOD
    Dim fso As Object
    Set fso = CreateObject("Scripting.FileSystemObject")
    FileModificationDate = fso.GetFile(filePath).DateLastModified
    Exit Function
FALLBACK_MOD:
    On Error GoTo 0
    FileModificationDate = FileDateTime(filePath)
End Function

' ASIGNADOS (Gasto)  ltimo por creacin en \DatosDescargados\Asignados\Gasto
Public Function AbrirUltimoAsignadoGasto() As Workbook
    Dim f As String: f = ResolveLatestSource("Asignados", "AsignadosGastos", "*.xls*", reportYear())
    Set AbrirUltimoAsignadoGasto = Workbooks.Open(f, readOnly:=True)
End Function

' EJECUCIONES  ltimo por creacin en \DatosDescargados\DetalleRegistros\Ejecuciones
Public Function AbrirUltimoEjecuciones() As Workbook
    Dim f As String: f = ResolveLatestSource("Ejecuciones", "Ejecuciones", "*.xls*", reportYear())
    If Len(f) > 0 Then LogAdd "EJEC_DEBUG", "ARCHIVO", Prest_SourceWithCreation(f)
    Set AbrirUltimoEjecuciones = Workbooks.Open(f, readOnly:=True)
End Function

' COMPROMISOS  ltimo por creacin en \DatosDescargados\DetalleRegistros\Compromisos
Public Function AbrirUltimoCompromisos() As Workbook
    Dim f As String: f = ResolveLatestSource("Compromisos", "Compromisos", "*.xls*", reportYear())
    Set AbrirUltimoCompromisos = Workbooks.Open(f, readOnly:=True)
End Function

' CUPOS  paths fijos
Public Function PathCupoCajasChicas() As String: PathCupoCajasChicas = RutaAlias("Cupo_CajasChicas"): End Function
Public Function PathCupoLocSueldos() As String: PathCupoLocSueldos = RutaAlias("Cupo_Loc_Sueldos"): End Function
Public Function PathCupoDestajos() As String: PathCupoDestajos = RutaAlias("Cupo_Destajos"): End Function
Public Function PathCupoViaticos() As String: PathCupoViaticos = RutaAlias("Cupo_Viaticos"): End Function

' CODIGUERA  path fijo
Public Function PathCodigueraPrestaciones() As String: PathCodigueraPrestaciones = RutaAlias("Codiguera_Prestaciones"): End Function

' === Wrappers de compatibilidad (devuelven ruta o "") ===

Public Function rutaAsignados() As String
    rutaAsignados = ResolveLatestSource("Asignados", "AsignadosGastos", "*.xls*", reportYear())
End Function

Public Function rutaEjecuciones() As String
    rutaEjecuciones = ResolveLatestSource("Ejecuciones", "Ejecuciones", "*.xls*", reportYear())
End Function

Public Function rutaCompromisos() As String
    rutaCompromisos = ResolveLatestSource("Compromisos", "Compromisos", "*.xls*", reportYear())
End Function

Public Function SafeWBPath(ByVal o As Object) As String
    On Error Resume Next
    If Not o Is Nothing Then
        If TypeOf o Is Workbook Then
            SafeWBPath = CStr(o.FullName)
        ElseIf TypeOf o Is Worksheet Then
            SafeWBPath = CStr(o.parent.FullName)
        End If
    End If
    If Len(SafeWBPath) = 0 Then SafeWBPath = "(no disponible)"
    On Error GoTo 0
End Function

Public Function MesNombre(ByVal m As Long) As String
    Select Case m
        Case 1: MesNombre = "Enero"
        Case 2: MesNombre = "Febrero"
        Case 3: MesNombre = "Marzo"
        Case 4: MesNombre = "Abril"
        Case 5: MesNombre = "Mayo"
        Case 6: MesNombre = "Junio"
        Case 7: MesNombre = "Julio"
        Case 8: MesNombre = "Agosto"
        Case 9: MesNombre = "Setiembre"
        Case 10: MesNombre = "Octubre"
        Case 11: MesNombre = "Noviembre"
        Case 12: MesNombre = "Diciembre"
        Case Else: MesNombre = "Mes " & CStr(m)
    End Select
End Function

Private Function ReplaceCI(ByVal text As String, ByVal find As String, ByVal repl As String) As String
    If Len(find) = 0 Then
        ReplaceCI = text
    Else
        ReplaceCI = Replace(text, find, repl, 1, -1, vbTextCompare)
    End If
End Function

Private Function FixAccentsString(ByVal text As Variant) As String
    If IsError(text) Or IsNull(text) Then Exit Function

    Dim t As String
    t = CStr(text)
    If Len(t) = 0 Then
        FixAccentsString = t
        Exit Function
    End If

    t = ReplaceCI(t, "Código", "C" & ChrW$(243) & "digo")
    t = ReplaceCI(t, "código", "c" & ChrW$(243) & "digo")
    t = ReplaceCI(t, "numérico", "num" & ChrW$(233) & "rico")
    t = ReplaceCI(t, "Numrico", "Num" & ChrW$(233) & "rico")
    t = ReplaceCI(t, "Duracin", "Duraci" & ChrW$(243) & "n")
    t = ReplaceCI(t, "Generacin", "Generaci" & ChrW$(243) & "n")
    t = ReplaceCI(t, "Ejecucin", "Ejecuci" & ChrW$(243) & "n")
    t = ReplaceCI(t, "Operacin", "Operaci" & ChrW$(243) & "n")
    t = ReplaceCI(t, "Asignacin", "Asignaci" & ChrW$(243) & "n")
    t = ReplaceCI(t, "Observacin", "Observaci" & ChrW$(243) & "n")
    t = ReplaceCI(t, "Informacin", "Informaci" & ChrW$(243) & "n")
    t = ReplaceCI(t, "Descripcin", "Descripci" & ChrW$(243) & "n")
    t = ReplaceCI(t, "Seleccin", "Selecci" & ChrW$(243) & "n")
    t = ReplaceCI(t, "Funcin", "Funci" & ChrW$(243) & "n")
    t = ReplaceCI(t, "Vacacin", "Vacaci" & ChrW$(243) & "n")
    t = ReplaceCI(t, "Aplicacin", "Aplicaci" & ChrW$(243) & "n")
    t = ReplaceCI(t, "Reunin", "Reuni" & ChrW$(243) & "n")
    t = ReplaceCI(t, "ltimo", ChrW$(250) & "ltimo")
    t = ReplaceCI(t, "Ltimo", "L" & ChrW$(250) & "timo")
    t = ReplaceCI(t, "Anlisis", "An" & ChrW$(225) & "lisis")
    t = ReplaceCI(t, "Transaccin", "Transacci" & ChrW$(243) & "n")

    FixAccentsString = t
End Function

' Si no pass workbook, loguea a la Ventana Inmediato
Public Sub LogInitLegacy(Optional ByVal attachTo As Workbook = Nothing)
    On Error Resume Next
    If attachTo Is Nothing Then
        Set gLogBook = Nothing
    Else
        Set gLogBook = attachTo
        If gLogBook.Worksheets(LOG_SHEET) Is Nothing Then
            gLogBook.Worksheets.Add(After:=gLogBook.Worksheets(gLogBook.Worksheets.count)).name = LOG_SHEET
            With gLogBook.Worksheets(LOG_SHEET)
                .Range("A1:D1").value = Array("FechaHora", "Paso", "Detalle", "Observaciones")
            End With
        End If
    End If
    On Error GoTo 0
End Sub

' Acepta 3 o 4 parmetros
Public Sub LogAdd(ByVal paso As String, ByVal detalle As String, Optional ByVal observ As String = "", Optional ByVal tipo As String = "")
    On Error Resume Next
    paso = FixAccentsString(paso)
    detalle = FixAccentsString(detalle)
    observ = FixAccentsString(observ)
    tipo = FixAccentsString(tipo)
    Dim ws As Worksheet, r As Long
    If gLogBook Is Nothing Then
        Debug.Print Now, paso, detalle, observ & IIf(tipo <> "", " [" & tipo & "]", "")
        Exit Sub
    End If
    Set ws = gLogBook.Worksheets(LOG_SHEET)
    If ws Is Nothing Then
        Debug.Print Now, paso, detalle, observ & IIf(tipo <> "", " [" & tipo & "]", "")
        Exit Sub
    End If
    r = ws.Cells(ws.Rows.count, 1).End(xlUp).row + 1
    ws.Cells(r, 1).value = Now
    ws.Cells(r, 2).value = paso
    ws.Cells(r, 3).value = detalle
    ws.Cells(r, 4).value = observ & IIf(tipo <> "", " [" & tipo & "]", "")
    On Error GoTo 0
End Sub

Public Sub LogDur(ByVal paso As String, ByVal segundos As Double)
    LogAdd paso, "Duracin", Format$(segundos, "0.0") & "s", "DUR"
End Sub

Private Function PJ(ByVal a As String, ByVal b As String) As String
    If Len(a) = 0 Then PJ = b: Exit Function
    PJ = a & IIf(Right$(a, 1) = "\", "", "\") & b
End Function

Private Sub EnsureDir(ByVal p As String)
    Dim fso As Object: Set fso = CreateObject("Scripting.FileSystemObject")
    If Len(p) = 0 Then Exit Sub
    If Not fso.FolderExists(p) Then fso.CreateFolder p
End Sub

' ==== API (con prefijo RP_) ====
Public Sub RP_LogInit(ByVal Titulo As String)
    Set mRows = New Collection
    mTitulo = Titulo
    mT0 = Timer
    Set mAttachedWB = Nothing
    RP_LogAdd "INICIO", Titulo, "Usuario=" & Environ$("USERNAME")
End Sub

Public Sub RP_LogAdd(ByVal paso As String, ByVal detalle As String, Optional ByVal obs As String = "")
    If mRows Is Nothing Then Set mRows = New Collection
    Dim r(1 To 4) As Variant
    r(1) = Now: r(2) = FixAccentsString(paso): r(3) = FixAccentsString(detalle): r(4) = FixAccentsString(obs)
    mRows.Add r
End Sub

Public Sub RP_LogAttachToWB(ByVal wb As Workbook)
    Dim ws As Worksheet, i As Long
    On Error Resume Next
    Set ws = wb.Worksheets("Log")
    On Error GoTo 0
    If Not ws Is Nothing Then Application.DisplayAlerts = False: ws.Delete: Application.DisplayAlerts = True
    Set ws = wb.Worksheets.Add(After:=wb.Worksheets(wb.Worksheets.count))
    ws.name = "Log"
    ws.Range("A1:D1").value = Array("FechaHora", "Paso", "Detalle", "Observaciones")
    Dim row As Long: row = 2
    If Not mRows Is Nothing Then
        For i = 1 To mRows.count
            Dim rr As Variant: rr = mRows(i)
            ws.Cells(row, 1).Resize(1, 4).value = rr
            row = row + 1
        Next
    End If
    ws.Columns("A:D").AutoFit
    Set mAttachedWB = wb
End Sub

Public Sub RP_LogSaveStandalone(ByVal dirReportes As String)
    Dim dirLogs As String: dirLogs = PJ(dirReportes, "Logs")
    EnsureDir dirReportes: EnsureDir dirLogs
    Dim fname As String: fname = mTitulo & " - LOG - " & Format(Now, "yyyymmdd_hhnnss") & ".xlsx"
    Dim full As String: full = PJ(dirLogs, fname)
    Dim wb As Workbook: Set wb = Application.Workbooks.Add(xlWBATWorksheet)
    RP_LogAttachToWB wb
    wb.SaveAs fileName:=full, FileFormat:=xlOpenXMLWorkbook
    wb.Close False
End Sub

Public Sub RP_LogFin(Optional ByVal estado As String = "OK")
    Dim dur As Double: dur = Timer - mT0
    RP_LogAdd "FIN", estado, "Duracin=" & Format(dur, "0.00s")
End Sub

Public Function gBase() As String
    Dim p As String: p = ThisWorkbook.path
    Dim i As Long, cut As Long

    'Sube hasta hallar la carpeta llamada exactamente "SeguimientoPresupuestal"
    For i = 1 To 10
        If StrComp(Dir$(p), "SeguimientoPresupuestal", vbTextCompare) = 0 Then
            gBase = p
            Exit Function
        End If
        cut = InStrRev(p, "\")
        If cut <= 0 Then Exit For
        p = Left$(p, cut - 1)
    Next

    'Fallback: la carpeta del libro
    gBase = ThisWorkbook.path
End Function

Private Function ParentFolder(ByVal p As String) As String
    Dim k As Long: k = InStrRev(p, "\")
    If k > 0 Then ParentFolder = Left$(p, k - 1) Else ParentFolder = ""
End Function

Private Function NormalizeAliasKey(ByVal key As String) As String

    Dim s As String

    s = Trim$(LCase$(key))

    If Len(s) = 0 Then Exit Function

    s = Replace(s, "/", "\")

    Do While InStr(s, "\\") > 0

        s = Replace(s, "\\", "\")

    Loop

    NormalizeAliasKey = s

End Function

Private Function CombinePathsStrict(ByVal base As String, ByVal rel As String) As String

    Dim b As String: b = EnsureSlash(base)

    Dim r As String: r = Replace(rel, "/", "\")

    Do While Left$(r, 1) = "\"

        r = Mid$(r, 2)

    Loop

    If Len(b) = 0 Then

        CombinePathsStrict = r

    ElseIf Len(r) = 0 Then

        CombinePathsStrict = b

    Else

        CombinePathsStrict = b & r

    End If

End Function

Private Sub AddPathAlias(ByVal key As String, ByVal value As String)

    If mP Is Nothing Then Exit Sub

    Dim norm As String: norm = NormalizeAliasKey(key)

    If Len(norm) = 0 Then Exit Sub

    If mP.Exists(norm) Then

        mP(norm) = value

    Else

        mP.Add norm, value

    End If

End Sub


Private Function AliasPath(ByVal key As String) As String

    Init

    If mP Is Nothing Then Exit Function

    Dim norm As String: norm = NormalizeAliasKey(key)

    If Len(norm) = 0 Then Exit Function

    If mP.Exists(norm) Then AliasPath = mP(norm)

End Function

Private Sub Init()
    If Not mP Is Nothing Then Exit Sub
    Set mP = CreateObject("Scripting.Dictionary")
    mP.CompareMode = vbTextCompare

    Dim base As String: base = SP_Base()
    Dim baseEnsured As String: baseEnsured = EnsureSlash(base)

    ' === Razn del proyecto ===
    mP.Add "Base", base
    AddPathAlias "Base", baseEnsured

    ' === Datos descargados ===
    Dim datosDesc As String: datosDesc = CombinePathsStrict(baseEnsured, "DatosDescargados")

    AddPathAlias "DatosDescargados", datosDesc
    AddPathAlias "Entradas", datosDesc ' compatibilidad con código viejo

    ' ASIGNADOS
    Dim asignadosGasto As String: asignadosGasto = CombinePathsStrict(datosDesc, "Asignados\Gastos")
    AddPathAlias "Asignados_Gasto", asignadosGasto
    AddPathAlias "AsignadosDir", asignadosGasto
    AddPathAlias "Asignados_Recurso", CombinePathsStrict(datosDesc, "Asignados\Recursos")

    ' DETALLE REGISTROS
    Dim detalleDir As String: detalleDir = CombinePathsStrict(datosDesc, "DetalleRegistros")
    AddPathAlias "DetalleRegistros", detalleDir
    AddPathAlias "EjecucionesDir", CombinePathsStrict(detalleDir, "Ejecuciones")
    AddPathAlias "CompromisosDir", CombinePathsStrict(detalleDir, "Compromisos")
    AddPathAlias "RecaudacionesDir", CombinePathsStrict(detalleDir, "Recaudaciones")

    ' CUPOS
    Dim cuposDir As String: cuposDir = CombinePathsStrict(baseEnsured, "Cupos")

    AddPathAlias "CuposDir", cuposDir
    AddPathAlias "Cupos", cuposDir
    AddPathAlias "Cupo_CajasChicas", CombinePathsStrict(cuposDir, "Cupos CAJAS CHICAS.xlsx")
    AddPathAlias "Cupo_Loc_Sueldos", CombinePathsStrict(cuposDir, "Cupos LOC SUELDOS.xlsx")
    AddPathAlias "Cupo_Destajos", CombinePathsStrict(cuposDir, "Cupos DESTAJOS.xlsx")
    Dim cupoViaPath As String
    cupoViaPath = CombinePathsStrict(cuposDir, "Cupos VIÁTICOS.xlsx")
    If Len(Dir$(cupoViaPath)) = 0 Then
        Dim cupoViaAlt As String
        cupoViaAlt = CombinePathsStrict(cuposDir, "Cupos VIATICOS.xlsx")
        If Len(Dir$(cupoViaAlt)) > 0 Then cupoViaPath = cupoViaAlt
    End If
    AddPathAlias "Cupo_Viaticos", cupoViaPath
    AddPathAlias "Cupos\Cupos DESTAJOS.xlsx", CombinePathsStrict(cuposDir, "Cupos DESTAJOS.xlsx")
    Dim cuposDestajosDir As String: cuposDestajosDir = CombinePathsStrict(cuposDir, "Destajos")
    AddPathAlias "Cupos\Destajos", cuposDestajosDir
    AddPathAlias "Cupos\Destajos\Cupos DESTAJOS.xlsx", CombinePathsStrict(cuposDestajosDir, "Cupos DESTAJOS.xlsx")

    ' CODIGUERA
    Dim codigueraDir As String: codigueraDir = CombinePathsStrict(baseEnsured, "Codiguera")
    AddPathAlias "CodigueraDir", codigueraDir
    AddPathAlias "Codiguera_Prestaciones", CombinePathsStrict(codigueraDir, "Codiguera_Prestaciones.xlsx")

    ' SALIDAS
    AddPathAlias "Reportes", CombinePathsStrict(baseEnsured, "Reportes")
    AddPathAlias "ReportesGenerados", CombinePathsStrict(baseEnsured, "ReportesGenerados")

End Sub

Public Function p(ByVal key As String) As String
    Dim v As String

    v = AliasPath(key)

    If Len(v) = 0 Then

        Err.Raise vbObjectError + 531, "modRutas.P", "No existe alias de ruta: '" & key & "'"
    Else

        p = v
    End If
End Function

' ================ PANEL (selector de mes comn) ================
Public Sub IO_CrearPanel_SiNoExiste()
    Dim ws As Worksheet
    On Error Resume Next: Set ws = ThisWorkbook.Worksheets("Panel"): On Error GoTo 0
    If ws Is Nothing Then
        Set ws = ThisWorkbook.Worksheets.Add(Before:=ThisWorkbook.Sheets(1))
        ws.name = "Panel"
        ws.Range("A1").value = "Seleccione mes del reporte:"
        ws.Range("A2").value = "Mes (ene..dic):"
        ws.Range("B2").value = "ago"  ' valor por defecto
        With ws.Range("B2").Validation
            .Delete
            .Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, _
                 Operator:=xlBetween, Formula1:="ene,feb,mar,abr,may,jun,jul,ago,set,oct,nov,dic"
        End With
        ThisWorkbook.names.Add name:="MES_REPORTE", RefersTo:=ws.Range("B2")
    Else
        On Error Resume Next
        If ThisWorkbook.names("MES_REPORTE") Is Nothing Then _
            ThisWorkbook.names.Add name:="MES_REPORTE", RefersTo:=ws.Range("B2")
        On Error GoTo 0
    End If
End Sub

Public Function IO_MesSeleccionado(ByVal anio As Long) As Long
    On Error Resume Next
    Dim s$: s = LCase$(CStr([MES_REPORTE].value))
    On Error GoTo 0
    Dim a: a = Array("ene", "feb", "mar", "abr", "may", "jun", "jul", "ago", "set", "oct", "nov", "dic")
    Dim i&: For i = 0 To 11
        If s = a(i) Then IO_MesSeleccionado = i + 1: Exit Function
    Next
    IO_MesSeleccionado = Month(Date) ' fallback
End Function

' ===== RESOLUCIN DE RUTAS (privado) =====

Private Function ResolverRutaAsignados() As String
    Dim base As String: base = RutaAlias("Entradas")
    Dim r As String

    ' Tomamos la ruta ya resuelta desde modFuentes (sin armar candidatos)
    r = ResolveLatestSource("Asignados", "AsignadosGastos", "*.xls*", reportYear())

    If Len(r) = 0 Then
        Err.Raise vbObjectError + 531, "ResolverRutaAsignados", _
                  "No se encontr el archivo de ASIGNADOS en " & base
    End If
    ResolverRutaAsignados = r
End Function

Private Function ResolverRutaEjecuciones() As String
    Dim base As String: base = RutaAlias("Entradas")
    Dim r As String
    r = rutaEjecuciones()
    If Len(r) = 0 Then
        Err.Raise vbObjectError + 532, "ResolverRutaEjecuciones", _
                  "No se encontr el archivo de EJECUCIONES (Vista Global) en " & base
    End If
    ResolverRutaEjecuciones = r
End Function

' Devuelve el primer path existente de la lista
Private Function ElegirPrimerArchivoExistente(ByVal arr As Variant) As String
    Dim i As Long, p As String
    For i = LBound(arr) To UBound(arr)
        p = CStr(arr(i))
        If FileExists(p) Then
            ElegirPrimerArchivoExistente = p
            Exit Function
        End If
    Next i
End Function

' Abre el archivo si no est abierto. Si ya est, devuelve ese.
Private Function AbrirSiCierra(ByVal ruta As String) As Workbook
    Dim wb As Workbook
    Dim nm As String: nm = Dir$(ruta)
    On Error Resume Next
    Set wb = Workbooks(nm)
    On Error GoTo 0
    If wb Is Nothing Then
        Set wb = Workbooks.Open(fileName:=ruta, readOnly:=True)
    End If
    Set AbrirSiCierra = wb
End Function

' Helpers de existencia
Public Function FolderExists(ByVal path As String) As Boolean
    On Error Resume Next
    FolderExists = (GetAttr(path) And vbDirectory) = vbDirectory
    If Err.Number <> 0 Then FolderExists = False
    On Error GoTo 0
End Function

' =================== UTILIDADES DE ARCHIVO ===================
Public Function IO_UltimoExcelPorCreacion(ByVal carpeta As String, _
                                            Optional ByVal maxSeconds As Double = 15#) As String
    IO_UltimoExcelPorCreacion = LatestExcelByCreation(carpeta, "*.xls*")
End Function

Public Function IO_AbrirRO(ByVal path As String) As Workbook
    Dim p As String
    p = Trim$(path)
    ' Quitar comillas y backslash final
    If Left$(p, 1) = """" And Right$(p, 1) = """" Then p = Mid$(p, 2, Len(p) - 2)
    p = Replace$(p, """", "")
    If Right$(p, 1) = "\" Then p = Left$(p, Len(p) - 1)

    ' Usar FSO para evitar Error 52 de Dir$
    If Not FSO_FileExists(p) Then
        Err.Raise vbObjectError + 930, "IO_AbrirRO", "No existe el archivo o la ruta es invlida:" & vbCrLf & p
    End If

    Application.DisplayAlerts = False
    Application.AskToUpdateLinks = False
    On Error Resume Next
    Set IO_AbrirRO = Workbooks.Open(fileName:=p, readOnly:=True, UpdateLinks:=0, AddToMru:=False)
    On Error GoTo 0
    Application.DisplayAlerts = True
End Function

' --- helper mnimo ---
Private Function FSO_FileExists(ByVal p As String) As Boolean
    Static fso As Object
    If fso Is Nothing Then Set fso = CreateObject("Scripting.FileSystemObject")
    On Error Resume Next
    FSO_FileExists = fso.FileExists(p)
    On Error GoTo 0
End Function

Public Sub IO_EnsureFolder(ByVal path As String)
    EnsureFolder path
End Sub

' ================ HEADERS / COLUMNAS (prefijo IO_) ================
Public Function IO_HeaderMap(ws As Worksheet, ByVal headerRow As Long) As Object
    Dim d As Object: Set d = CreateObject("Scripting.Dictionary")
    d.CompareMode = vbTextCompare
    Dim c As Long, lastC As Long
    lastC = ws.Cells(headerRow, ws.Columns.count).End(xlToLeft).Column
    For c = 1 To lastC
        Dim k As String
        k = Trim$(CStr(ws.Cells(headerRow, c).Value2))
        If Len(k) > 0 Then
            If Not d.Exists(k) Then d.Add k, c
        End If
    Next c
    Set IO_HeaderMap = d
End Function

Public Function IO_Col(h As Object, ParamArray names()) As Long
    Dim i As Long
    For i = LBound(names) To UBound(names)
        If h.Exists(CStr(names(i))) Then IO_Col = h(CStr(names(i))): Exit Function
    Next i
    IO_Col = 0
End Function

'-----------------------------------------
' Ncleo: recibe un Variant que CONTIENE un array (Variant())
'-----------------------------------------
Public Function BuscarColumna_AliasesCore( _
    ByVal sh As Worksheet, _
    ByVal headerRow As Long, _
    ByRef nombres As Variant) As Long

    On Error GoTo EH

    Dim i As Long
    Dim nm As String
    Dim c As Range

    ' Soporte a vaco / no-array
    Dim lb As Long, ub As Long
    On Error Resume Next
    lb = LBound(nombres): ub = UBound(nombres)
    If Err.Number <> 0 Then
        BuscarColumna_AliasesCore = 0
        Err.Clear
        Exit Function
    End If
    On Error GoTo EH

    For i = lb To ub
        nm = CStr(nombres(i))
        If Len(nm) > 0 Then
            Set c = sh.Rows(headerRow).find(What:=nm, LookAt:=xlPart, _
                    LookIn:=xlValues, MatchCase:=False, SearchOrder:=xlByColumns, SearchDirection:=xlNext)
            If Not c Is Nothing Then
                BuscarColumna_AliasesCore = c.Column
                Exit Function
            End If
        End If
    Next i

    BuscarColumna_AliasesCore = 0
    Exit Function
EH:
    BuscarColumna_AliasesCore = 0
End Function

'-----------------------------------------
' Wrapper 1: ACEPTA ParamArray, lo copia a un Variant y llama al Core
'-----------------------------------------
Public Function BuscarColumna_Aliases( _
    ByVal sh As Worksheet, _
    ByVal headerRow As Long, _
    ParamArray nombres() As Variant) As Long

    Dim arr As Variant
    arr = nombres              ' <<< CLAVE: copiar ParamArray a un Variant
    BuscarColumna_Aliases = BuscarColumna_AliasesCore(sh, headerRow, arr)
End Function

'-----------------------------------------
' Wrapper 2: por comodidad, headerRow = 1
'-----------------------------------------
Public Function BuscarColumna_L1( _
    ByVal sh As Worksheet, _
    ParamArray nombres() As Variant) As Long

    Dim arr As Variant
    arr = nombres              ' <<< idem
    BuscarColumna_L1 = BuscarColumna_AliasesCore(sh, 1, arr)
End Function

' Normaliza a Long o devuelve -1 si no es numérico
Public Function ToLongOr(ByVal v As Variant, ByVal Fallback As Long) As Long
    On Error GoTo EH
    If IsError(v) Or IsNull(v) Or Len(Trim$(CStr(v))) = 0 Then
        ToLongOr = Fallback
    Else
        ToLongOr = CLng(val(CStr(v)))  ' admite "051" -> 51
    End If
    Exit Function
EH:
    ToLongOr = Fallback
End Function

Private Function EsSPGPrestaciones(ByVal vSPG As Variant) As Boolean
    Dim n As Long
    On Error Resume Next
    n = CLng(val(CStr(vSPG)))
    On Error GoTo 0
    Select Case n
        Case 51, 55, 57, 59: EsSPGPrestaciones = True
        Case Else:           EsSPGPrestaciones = False
    End Select
End Function

Private Function ColOr0(ByVal h As Object, ByVal name1 As String, ParamArray alt()) As Long
    ' Busca un header por varios alias. Si no lo encuentra, devuelve 0.
    Dim c As Long, i As Long
    c = hdr(h, name1)
    If c > 0 Then ColOr0 = c: Exit Function
    For i = LBound(alt) To UBound(alt)
        c = hdr(h, CStr(alt(i)))
        If c > 0 Then ColOr0 = c: Exit Function
    Next i
    ColOr0 = 0
End Function

Public Function EsPGPrestaciones(ByVal vPG As Variant) As Boolean
    EsPGPrestaciones = (ToLongOr(vPG, -1) = PREST_PG)
End Function

Public Sub GenerarReporte_SILENCIOSO(Optional ByVal procesarInactivas As Boolean = False)
    gSilent = True
    gDefaultInactivas = IIf(procesarInactivas, vbYes, vbNo)  ' False => NO procesa inactivas
    gProcesarInactivas = gDefaultInactivas
    gTieneDecisionInactivas = True
    GenerarReporteCajasChicas
    gSilent = False
    gTieneDecisionInactivas = False
End Sub

Sub Ejecutar_Reporte_SIN_Inactivas()
    GenerarReporte_SILENCIOSO False
End Sub

'-----------------------------------------
' Guarda el Log actual en un XLSX de rescate
' Carpeta: ReportesGenerados\Rescates\
' Nombre: LogRescate_<tag>_yyyymmdd_hhmmss.xlsx
'-----------------------------------------
Public Sub GuardarLogRescate(ByVal tag As String)
    On Error GoTo EH

    Dim wbLog As Workbook, wsLog As Worksheet
    Set wbLog = GetLogWorkbookLite()               ' usa el libro oculto del Log
    Set wsLog = Nothing
    On Error Resume Next
    Set wsLog = wbLog.Worksheets("Log")
    On Error GoTo EH

    If wsLog Is Nothing Then Exit Sub ' no hay nada que guardar

    Dim base As String, carpeta As String, nombre As String
    base = PathReportesGenerados()    ' ya lo uss en otros guardados
    carpeta = base & "Rescates\"
    EnsureFolder base
    EnsureFolder carpeta

    nombre = "LogRescate_" & tag & "_" & Format(Now, "yyyymmdd_hhmmss") & ".xlsx"

    ' copiar la hoja Log a un nuevo libro visible/normal y guardarlo
    Dim wbOut As Workbook
    wsLog.Copy
    Set wbOut = ActiveWorkbook
    wbOut.IsAddin = False

    Application.DisplayAlerts = False
    wbOut.SaveAs fileName:=carpeta & nombre, FileFormat:=xlOpenXMLWorkbook
    Application.DisplayAlerts = True
    wbOut.Close saveChanges:=False

    LogAdd "GUARDAR", "LogRescate", carpeta & nombre
FIN:
    Exit Sub
EH:
    On Error Resume Next
    LogAdd "ERROR", "GuardarLogRescate", CStr(Err.Number) & " - " & Err.Description
    Resume FIN
End Sub

Private Function DuracionTexto(ByVal seg As Double) As String
    Dim m As Long: m = Int(seg \ 60)
    Dim s As Long: s = Round(seg - m * 60, 0)
    DuracionTexto = CStr(m) & "m " & Format(s, "00") & "s"
End Function

Private Sub LogPasosInit()
    If mStepT0 Is Nothing Then Set mStepT0 = CreateObject("Scripting.Dictionary")
End Sub

Public Sub LogPasoStart(ByVal paso As String, Optional ByVal detalle As String = "")
    LogPasosInit
    mStepT0(paso) = Timer
    LogAdd "PASO", paso, detalle
End Sub

Public Sub LogPasoEnd(ByVal paso As String, Optional ByVal extra As String = "")
    On Error Resume Next
    Dim t As Double: t = 0
    If Not mStepT0 Is Nothing Then
        If mStepT0.Exists(paso) Then t = Timer - CDbl(mStepT0(paso))
    End If
    On Error GoTo 0

    Dim dur As String: dur = DuracionTexto(t)
    Dim joiner As String
    If Len(extra) > 0 Then
        joiner = " | "
    Else
        joiner = ""
    End If

    ' Cierra el paso y deja lnea explcita de duracin
    LogAdd "FIN PASO", paso, extra & joiner & "Duracin=" & dur
End Sub

'=== Formatear hoja Log (fecha, header, sin FreezePanes) ===
Private Sub FormatearHojaLog(Optional ByVal ws As Worksheet)
    Dim wb As Workbook: Set wb = GetLogWorkbookLite
    If ws Is Nothing Then
        On Error Resume Next
        Set ws = wb.Sheets("Log")
        On Error GoTo 0
        If ws Is Nothing Then Exit Sub
    End If

    Dim prevSh As Worksheet
    Dim prevAddr As String
    Dim win As Window

    With ws
        ' formato de fecha (col A) SIEMPRE personalizado
        .Columns(1).NumberFormat = "dd/mm/yyyy h:mm"
        .Columns("D").WrapText = False         ' evita que AutoFit limite el ancho
    End With
    On Error Resume Next
    Set prevSh = Application.ActiveSheet
    prevAddr = Application.ActiveCell.Address(False, False)
    Set win = ws.parent.Windows(1)
    On Error GoTo 0

    If Not win Is Nothing Then

        On Error Resume Next

        Application.GoTo ws.Cells(2, 1), False

        With win

            .FreezePanes = False

            .SplitRow = 1

            .SplitColumn = 0

            .FreezePanes = True

        End With

        On Error GoTo 0

    End If



    If Not prevSh Is Nothing Then

        On Error Resume Next

        prevSh.Activate

        If Len(prevAddr) > 0 Then prevSh.Range(prevAddr).Select

        On Error GoTo 0

    End If



    With ws

        .Columns("A:D").EntireColumn.AutoFit

        If .Columns("D").ColumnWidth < 40 Then .Columns("D").ColumnWidth = 40

    End With
End Sub

Private Function CrearHojaLog() As Worksheet
    On Error Resume Next
    Dim wbLog As Workbook, ws As Worksheet
    Set wbLog = GetLogWorkbookLite
    Set ws = wbLog.Worksheets.Add(After:=wbLog.Sheets(wbLog.Sheets.count))
    ws.name = "Log"
    ws.Range("A1:F1").Value2 = Array("FechaHora", "Nivel", "Paso", "Evento", "Clave", "Info")
    ws.Rows(1).Font.Bold = True
    Set CrearHojaLog = ws
End Function
Sub RepararLog()
    FormatearHojaLog Nothing
End Sub

' === Auxiliares ===
Public Function BuscarColumna(ws As Worksheet, encabezado As String, filaEncabezados As Long) As Long
    Dim celda As Range
    Set celda = ws.Rows(filaEncabezados).find(What:=encabezado, LookIn:=xlValues, LookAt:=xlWhole)
    If Not celda Is Nothing Then
        BuscarColumna = celda.Column
    Else
        BuscarColumna = 0
    End If
End Function

' === Helpers para debug de fechas ===
Private Function SafeShow(ByVal v As Variant) As String
    On Error Resume Next
    If IsError(v) Then
        SafeShow = "#ERROR"
    Else
        Dim s As String
        s = CStr(v)
        s = Replace(s, vbCr, " ")
        s = Replace(s, vbLf, " ")
        SafeShow = s & " (len=" & Len(s) & ")"
    End If
End Function

'--- Devuelve la ruta UNC si existe al menos un archivo all; en caso contrario, usa la ruta local
Private Function GetPathConFallback(ByVal uncPath As String, ByVal localPath As String) As String
    Dim f As String
    Dim ensuredLocal As String: ensuredLocal = EnsureSlash(localPath)
    Dim ensuredUNC As String

    On Error Resume Next
    If FS_FolderExists(ensuredLocal) Then f = Dir$(ensuredLocal & "*.xls*") Else f = ""
    On Error GoTo 0
    If Len(f) > 0 Then
        GetPathConFallback = ensuredLocal
        Exit Function
    End If

    If Len(Trim$(uncPath)) > 0 Then
        ensuredUNC = EnsureSlash(uncPath)
        On Error Resume Next
        f = Dir$(ensuredUNC & "*.xls*")
        On Error GoTo 0
        If Len(f) > 0 Then
            GetPathConFallback = ensuredUNC
            Exit Function
        End If
    End If

    If FS_FolderExists(ensuredLocal) Then
        GetPathConFallback = ensuredLocal
    Else
        GetPathConFallback = ensuredUNC
    End If
End Function

'--- Ruta de Ejecuciones con fallback a la carpeta local
Public Function PathEjecuciones() As String
    PathEjecuciones = SourceFolderByYear("Ejecuciones", reportYear())
End Function

'--- Ruta de Compromisos con fallback a la carpeta local
Public Function PathCompromisos() As String
    PathCompromisos = SourceFolderByYear("Compromisos", reportYear())
End Function

'--- Ruta de Asignados/Gastos con fallback a local
Public Function PathAsignadosGastos() As String
    PathAsignadosGastos = SourceFolderByYear("AsignadosGastos", reportYear())
End Function

Public Function PathAsignadosRecursos() As String
    PathAsignadosRecursos = SourceFolderByYear("AsignadosRecursos", reportYear())
End Function

Public Function PathCuposCajasChicas() As String
    PathCuposCajasChicas = CombinePathsStrict(CombinePathsStrict(ProjectRoot(), "Cupos"), "Cupos CAJAS CHICAS.xlsx")
End Function

Public Function PathReportesGenerados() As String
    PathReportesGenerados = EnsureSlash(ReportOutputRoot())
End Function
Public Sub EnsureFolder(ByVal folderPath As String)
    Dim target As String
    target = TrimTrailingSlash(folderPath)
    If Len(target) = 0 Then Exit Sub

    Dim fso As Object
    Set fso = CreateObject("Scripting.FileSystemObject")

    If fso.FolderExists(target) Then Exit Sub

    Dim parent As String
    parent = fso.GetParentFolderName(target)
    If Len(parent) > 0 Then EnsureFolder parent

    fso.CreateFolder target
End Sub

Public Function PathCupos() As String
    PathCupos = UltimoExcelPorCreacion(CombinePathsStrict(ProjectRoot(), "Cupos"))
End Function

Public Function PathRecaudaciones() As String
    PathRecaudaciones = SourceFolderByYear("Recaudaciones", reportYear())
End Function

Public Sub Debug_Recursos_SelfTest()
    Dim basePath As String
    Dim asigPath As String
    Dim recPath As String
    Dim tieneAsignados As String
    Dim tieneRecaud As String

    basePath = SP_Base()
    Debug.Print "BASE", basePath

    asigPath = EnsureSlash(PathAsignadosRecursos())
    tieneAsignados = Dir(asigPath & "*.xls*", vbNormal)
    Debug.Print "PathAsignadosRecursos", asigPath, IIf(Len(tieneAsignados) > 0, "ENCONTRADO", "SIN XLS")

    recPath = EnsureSlash(PathRecaudaciones())
    tieneRecaud = Dir(recPath & "*.xls*", vbNormal)
    Debug.Print "PathRecaudaciones", recPath, IIf(Len(tieneRecaud) > 0, "ENCONTRADO", "SIN XLS")
End Sub

' === Header map (case-insensitive, Trim) ===
Private Function NormalizeHeaderKey(ByVal value As Variant) As String
    Dim t As String
    If IsError(value) Or IsNull(value) Then Exit Function
    t = Trim$(CStr(value))
    If Len(t) = 0 Then Exit Function

    ' NBSP ? espacio y colapsar espacios
    t = Replace$(t, ChrW$(160), " ")
    Do While InStr(t, "  ") > 0
        t = Replace$(t, "  ", " ")
    Loop

    ' Guiones Unicode ? "-"
    t = Replace$(t, ChrW$(8211), "-") ' – EN DASH
    t = Replace$(t, ChrW$(8212), "-") ' — EM DASH
    t = Replace$(t, ChrW$(8209), "-") ' - NON-BREAKING HYPHEN

    ' Elipsis fuera
    t = Replace$(t, ChrW$(8230), "")

    ' Quitar apóstrofos/quotes sueltos
    t = Replace$(t, "'", "")
    t = Replace$(t, """", "")

    ' Pasar a mayúsculas para comparar sin case
    t = UCase$(t)

    ' Normalizar diacríticos (A,E,I,O,U,Ñ)
    t = Replace$(t, "Á", "A"): t = Replace$(t, "À", "A"): t = Replace$(t, "Â", "A"): t = Replace$(t, "Ä", "A"): t = Replace$(t, "Ã", "A")
    t = Replace$(t, "É", "E"): t = Replace$(t, "È", "E"): t = Replace$(t, "Ê", "E"): t = Replace$(t, "Ë", "E")
    t = Replace$(t, "Í", "I"): t = Replace$(t, "Ì", "I"): t = Replace$(t, "Î", "I"): t = Replace$(t, "Ï", "I")
    t = Replace$(t, "Ó", "O"): t = Replace$(t, "Ò", "O"): t = Replace$(t, "Ô", "O"): t = Replace$(t, "Ö", "O"): t = Replace$(t, "Õ", "O")
    t = Replace$(t, "Ú", "U"): t = Replace$(t, "Ù", "U"): t = Replace$(t, "Û", "U"): t = Replace$(t, "Ü", "U")
    t = Replace$(t, "Ñ", "N")

    ' Colapsar espacios finales
    Do While InStr(t, "  ") > 0
        t = Replace$(t, "  ", " ")
    Loop
    t = Trim$(t)

    NormalizeHeaderKey = t
End Function

' === DIAGNOSTICO: trazado de mapeo de encabezados
Private Sub LogHeaderMap(ws As Worksheet, h As Object, ByVal tag As String, ParamArray keys() As Variant)
    On Error GoTo QuietEnd
    If Not LOG_DIAG_HEADERS Then Exit Sub
    Dim i As Long, want As String, norm As String
    Dim col As Long, realHdr As String, hdrRow As Long
    hdrRow = 1 ' asumimos encabezados en fila 1; si tu pipeline detecta otra fila, pásala por tag
    For i = LBound(keys) To UBound(keys)
        want = CStr(keys(i))
        norm = NormalizeHeaderKey(want)
        If Not h Is Nothing And h.Exists(norm) Then
            col = h(norm)
            realHdr = CStr(ws.Cells(hdrRow, col).Value2)
        Else
            col = 0
            realHdr = ""
        End If
        LogAdd tag, want & " | " & norm, "col=" & CStr(col) & " hdr=" & realHdr & " hoja=" & ws.name
    Next i
QuietEnd:
End Sub

Private Function HeaderMap(ws As Worksheet, ByVal headerRow As Long) As Object
    Dim map As Object: Set map = CreateObject("Scripting.Dictionary")
    map.CompareMode = vbTextCompare
    Dim lastCol As Long, c As Long, key As String
    lastCol = ws.Cells(headerRow, ws.Columns.count).End(xlToLeft).Column
    For c = 1 To lastCol
        key = NormalizeHeaderKey(ws.Cells(headerRow, c).Value2)
        If Len(key) > 0 Then
            If Not map.Exists(key) Then map.Add key, c
        End If
    Next c
    Set HeaderMap = map
End Function

' === Helpers de filas ===
Private Function LastRowFromCols(ws As Worksheet, headerRow As Long, cols() As Long) As Long
    Dim i As Long, r As Long, best As Long
    For i = LBound(cols) To UBound(cols)
        If cols(i) > 0 Then
            r = ws.Cells(ws.Rows.count, cols(i)).End(xlUp).row
            If r > best Then best = r
        End If
    Next i
    If best < headerRow + 1 Then
        If Not ws.UsedRange Is Nothing Then
            best = ws.UsedRange.row + ws.UsedRange.Rows.count - 1
        End If
    End If
    If best < headerRow + 1 Then best = headerRow
    LastRowFromCols = best
End Function

' === Cache de HeaderMap por (libro|CodeName|fila|lastCol) ===
Private Function HeaderMapCached(ws As Worksheet, ByVal headerRow As Long) As Object
    If ws Is Nothing Then Exit Function
    If mHdrCache Is Nothing Then Set mHdrCache = CreateObject("Scripting.Dictionary")

    Dim lastCol As Long
    lastCol = ws.Cells(headerRow, ws.Columns.count).End(xlToLeft).Column

    Dim key As String
    key = ws.parent.FullName & "|" & ws.CodeName & "|" & CStr(headerRow) & "|" & CStr(lastCol)

    If Not mHdrCache.Exists(key) Then
        Set mHdrCache(key) = HeaderMap(ws, headerRow)
    End If
    Set HeaderMapCached = mHdrCache(key)
End Function

Public Sub ClearHeaderMapCache()
    If Not mHdrCache Is Nothing Then Set mHdrCache = Nothing
End Sub

' Devuelve columna de un header; 0 si no existe
Private Function hdr(h As Object, headerName As String) As Long
    Dim key As String
    key = NormalizeHeaderKey(headerName)
    If h Is Nothing Then
        hdr = 0
    ElseIf h.Exists(key) Then
        hdr = h(key)
    Else
        hdr = 0
    End If
End Function

' === Helper Concatenar (vectorizado) ===
Private Sub ConstruirConcatenar( _
    ws As Worksheet, _
    ByVal row1 As Long, ByVal rowN As Long, _
    ByVal cRubro As Long, ByVal cUE2 As Long, ByVal cDep2 As Long, ByVal cObra As Long, _
    ByVal cConcat As Long)

    Dim aR, aU, aD, ao, out(), i As Long, n As Long
    n = rowN - row1 + 1
    If n <= 0 Then Exit Sub

    aR = ws.Range(ws.Cells(row1, cRubro), ws.Cells(rowN, cRubro)).Value2
    aU = ws.Range(ws.Cells(row1, cUE2), ws.Cells(rowN, cUE2)).Value2
    aD = ws.Range(ws.Cells(row1, cDep2), ws.Cells(rowN, cDep2)).Value2
    ao = ws.Range(ws.Cells(row1, cObra), ws.Cells(rowN, cObra)).Value2

    ReDim out(1 To n, 1 To 1)
    For i = 1 To n
        out(i, 1) = Trim$(CStr(aR(i, 1))) & "-" & _
                    Trim$(CStr(aU(i, 1))) & "-" & _
                    Trim$(CStr(aD(i, 1))) & "-" & _
                    Trim$(CStr(ao(i, 1)))
    Next i

    ws.Cells(1, cConcat).Value2 = "Concatenar"
    ws.Range(ws.Cells(row1, cConcat), ws.Cells(rowN, cConcat)).Value2 = out
End Sub

' === Auxiliares de normalizacin ===
Private Function Digitos4(ByVal v As Variant) As String
    ' Devuelve los primeros 4 dgitos que encuentre en el texto (ignora letras/guiones).
    Dim s As String, i As Long, out As String
    s = CStr(v)
    For i = 1 To Len(s)
        If Mid$(s, i, 1) Like "#" Then
            out = out & Mid$(s, i, 1)
            If Len(out) = 4 Then Exit For
        End If
    Next i
    Digitos4 = out
End Function

Private Sub VectorizarDigitos4(ws As Worksheet, ByVal colSrc As Long, ByVal colDst As Long)
    ' Copia colSrc -> colDst aplicando Digitos4 en bloque (rpido, sin frmulas).
    Dim lastRow As Long, a As Variant, b() As Variant, r As Long
    lastRow = ws.Cells(ws.Rows.count, colSrc).End(xlUp).row
    If lastRow < 2 Then Exit Sub

    a = ws.Range(ws.Cells(2, colSrc), ws.Cells(lastRow, colSrc)).Value2
    ReDim b(1 To UBound(a, 1), 1 To 1)
    For r = 1 To UBound(a, 1)
        b(r, 1) = Digitos4(a(r, 1))
    Next r

    ws.Range(ws.Cells(2, colDst), ws.Cells(lastRow, colDst)).Value2 = b
End Sub

' --- toma los primeros N dgitos encontrados en el texto ---
Private Function DigitosN(ByVal v As Variant, ByVal n As Long) As String
    Dim s As String, i As Long, out As String
    s = CStr(v)
    For i = 1 To Len(s)
        If Mid$(s, i, 1) Like "#" Then
            out = out & Mid$(s, i, 1)
            If Len(out) = n Then Exit For
        End If
    Next i
    DigitosN = out
End Function

' --- clave de Rubro Auxiliar (6 dgitos) ---
Private Function Digitos6(ByVal v As Variant) As String
    Digitos6 = DigitosN(v, 6)
End Function
' === Helpers para claves con ceros a la izquierda (ej: 042112) ===
Private Function OnlyDigits(ByVal s As String) As String
    Dim i As Long, ch As String * 1, out As String
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If ch >= "0" And ch <= "9" Then out = out & ch
    Next
    OnlyDigits = out
End Function

Private Function TrimSafe(ByVal v As Variant) As String
    Dim s As String
    If IsError(v) Then Exit Function
    If IsNull(v) Then Exit Function
    s = CStr(v)
    s = Replace$(s, ChrW$(160), " ")
    TrimSafe = Trim$(s)
End Function

Private Function RecursosKeyPart(ByVal v As Variant) As String
    Dim d As String
    If IsNull(v) Then Exit Function
    d = OnlyDigits(CStr(v))
    If Len(d) = 0 Or d = "0" Then Exit Function
    RecursosKeyPart = Right$("000000" & d, 6)
End Function

Private Function RecursosKey(ByVal rubro As Variant, ByVal aux As Variant) As String
    Dim r As String, a As String
    r = RecursosKeyPart(rubro)
    a = RecursosKeyPart(aux)
    If Len(r) = 0 Or Len(a) = 0 Then Exit Function
    RecursosKey = r & "-" & a
End Function

Private Function NormalizarCodigo6(ByVal v As Variant, Optional ByVal allowEmpty As Boolean = False) As String
    Dim d As String
    If IsNull(v) Then
        If allowEmpty Then NormalizarCodigo6 = ""
        Exit Function
    End If

    d = OnlyDigits(CStr(v))
    If Len(d) = 0 Or d = "0" Then
        If allowEmpty Then NormalizarCodigo6 = ""
        Exit Function
    End If

    NormalizarCodigo6 = Right$("000000" & d, 6)
End Function

Private Function RecursosKey6(ByVal rubro As Variant, ByVal aux As Variant) As String
    Dim r As String, a As String
    r = NormalizarCodigo6(rubro)
    If Len(r) = 0 Then Exit Function

    a = NormalizarCodigo6(aux, True)
    RecursosKey6 = r & "-" & a
End Function

Private Function RauxKey(ByVal v As Variant) As String
    ' Deja solo dgitos y rellena a 6; 42112 -> 042112
    Dim d As String
    If IsNull(v) Then
        RauxKey = ""
        Exit Function
    End If
    d = OnlyDigits(v)
    If Len(d) = 0 Or d = "0" Then
        RauxKey = ""
        Exit Function
    End If
    RauxKey = Right$("000000" & d, 6)
End Function

' === Helpers SinPivot (parseo robusto de nmeros y meses) ===
Private Function ValSafe(ByVal v As Variant) As Double
    ' Convierte textos con miles/decimales locales a nmero.
    Dim s As String
    If IsNumeric(v) Then ValSafe = CDbl(v): Exit Function
    s = CStr(v)
    s = Replace(s, Chr(160), "") ' NBSP
    s = Replace(s, " ", "")      ' espacios
    s = Replace(s, ".", "")      ' quita miles (formato es-ES)
    s = Replace(s, ",", ".")     ' decimal -> punto
    If Len(s) = 0 Then
        ValSafe = 0
    Else
        ValSafe = val(s)
    End If
End Function

' === Helpers rpidos de parseo numérico ===
Private Function ValSafeFast(ByVal v As Variant, Optional ByRef cleaned As String = "") As Double
    ' Igual idea que ValSafe pero con early-returns y menos Replace cuando no hace falta.
    Dim s As String

    On Error GoTo Fail

    If IsNumeric(v) Then
        ValSafeFast = CDbl(v)
        cleaned = CStr(v)
        Exit Function
    End If

    s = CStr(v)
    If InStr(s, Chr(160)) Then s = Replace(s, Chr(160), "") ' NBSP
    If InStr(s, " ") Then s = Replace(s, " ", "")
    If InStr(s, ".") Then s = Replace(s, ".", "")
    If InStr(s, ",") Then s = Replace(s, ",", ".")
    cleaned = s
    If Len(s) = 0 Then
        ValSafeFast = 0
    Else
        ValSafeFast = val(s)
    End If
    Exit Function

Fail:
    Err.Clear
    ValSafeFast = 0
    cleaned = ""
End Function

Private Function CDblFast(ByVal v As Variant, Optional ByVal Fallback As Double = 0#, Optional ByRef wasFallback As Boolean = False) As Double
    Dim cleaned As String
    Dim result As Double

    wasFallback = False

    On Error GoTo Fail

    If IsNumeric(v) Then
        result = CDbl(v)
    Else
        result = ValSafeFast(v, cleaned)
        If Len(cleaned) = 0 Or Not IsNumeric(cleaned) Then GoTo Fail
    End If

    CDblFast = result
    Exit Function

Fail:
    Err.Clear
    wasFallback = True
    CDblFast = Fallback
End Function

Private Function CLngFast(ByVal v As Variant, Optional ByVal Fallback As Long = 0, Optional ByRef wasFallback As Boolean = False) As Long
    Dim d As Double
    Dim hadError As Boolean

    wasFallback = False

    d = CDblFast(v, CDbl(Fallback), hadError)
    If hadError Then
        wasFallback = True
        CLngFast = Fallback
        Exit Function
    End If

    If d >= -2147483648# And d <= 2147483647# Then
        CLngFast = CLng(d)
    Else
        wasFallback = True
        CLngFast = Fallback
    End If
End Function

Private Function CDblSafe(ByVal v As Variant) As Double
    CDblSafe = ValSafe(v)
End Function

Private Function TryGetMonth(ByVal v As Variant) As Long
    Dim s As String, s10 As String
    Dim y As Long, m As Long, d As Long, i As Long, up As String
    TryGetMonth = 0

    ' 1) Si ya es fecha o nmero de serie de fecha
    On Error Resume Next
    If IsDate(v) Then
        TryGetMonth = Month(CDate(v))
        Exit Function
    End If
    If IsNumeric(v) Then
        If CDbl(v) > 59 And CDbl(v) < 60000 Then
            TryGetMonth = Month(CDate(CDbl(v)))
            Exit Function
        End If
    End If
    On Error GoTo 0

    ' 2) Texto: cortar a 10 chars por si hay timestamp (yyyy-mm-dd HH:MM:SS / con T)
    s = Trim$(CStr(v))
    If Len(s) = 0 Then Exit Function
    s = Replace(s, "T", " ")
    If Len(s) >= 10 Then s10 = Left$(s, 10) Else s10 = s
    s10 = Replace(s10, "/", "-")

    ' yyyy-mm-dd
    If Len(s10) >= 10 And Mid$(s10, 5, 1) = "-" Then
        y = val(Mid$(s10, 1, 4))
        m = val(Mid$(s10, 6, 2))
        d = val(Mid$(s10, 9, 2))
        If m >= 1 And m <= 12 Then TryGetMonth = m: Exit Function
    End If
    ' dd-mm-yyyy
    If Len(s10) >= 10 And Mid$(s10, 3, 1) = "-" Then
        d = val(Left$(s10, 2))
        m = val(Mid$(s10, 4, 2))
        y = val(Mid$(s10, 7, 4))
        If m >= 1 And m <= 12 Then TryGetMonth = m: Exit Function
    End If

    ' 3) Formatos con mes en texto (esp): "05-abr-2024", "15/ene/2024", etc.
    up = UCase$(s)
    Dim mesesTxt: mesesTxt = Array("ENE", "FEB", "MAR", "ABR", "MAY", "JUN", "JUL", "AGO", "SEP", "SET", "OCT", "NOV", "DIC")
    For i = 0 To UBound(mesesTxt)
        If InStr(1, up, mesesTxt(i), vbTextCompare) > 0 Then
            If i = 8 Or i = 9 Then   ' SEP/SET -> 9
                TryGetMonth = 9
            Else
                TryGetMonth = i + 1
            End If
            Exit Function
        End If
    Next i

    ' 4) yyyy-mm o mm-yyyy
    If Len(s) >= 7 Then
        s = Replace(s, "/", "-")
        If Mid$(s, 5, 1) = "-" Then
            m = val(Mid$(s, 6, 2))
            If m >= 1 And m <= 12 Then TryGetMonth = m: Exit Function
        ElseIf Mid$(s, 3, 1) = "-" Then
            m = val(Left$(s, 2))
            If m >= 1 And m <= 12 Then TryGetMonth = m: Exit Function
        End If
    End If
End Function

' Busca un header entre filas rowStart..rowEnd y devuelve fila/columna donde lo encontr
Public Sub FindHeaderInRows(ByVal ws As Worksheet, ByVal headerText As String, _
                            ByVal rowStart As Long, ByVal rowEnd As Long, _
                            ByRef rowOut As Long, ByRef colOut As Long)
    Dim r As Long, c As Long, lastCol As Long
    rowOut = 0: colOut = 0
    For r = rowStart To rowEnd
        lastCol = ws.Cells(r, ws.Columns.count).End(xlToLeft).Column
        For c = 1 To lastCol
            If CStr(ws.Cells(r, c).Value2) = headerText Then
                rowOut = r
                colOut = c
                Exit Sub
            End If
        Next c
    Next r
End Sub

' === Rango de datos "ajustado" (sin UsedRange) ===
Private Function RangoDatosTight(ws As Worksheet, _
                                 Optional ByVal headerRow As Long = 1, _
                                 Optional ByVal leftCol As Long = 1) As Range
    ' Devuelve desde (headerRow, leftCol) hasta la ltima celda usada real.
    Dim lastCell As Range
    Dim lastRow As Long, lastCol As Long

    On Error Resume Next
    Set lastCell = ws.Cells.find(What:="*", After:=ws.Cells(1, 1), LookIn:=xlFormulas, _
                                 LookAt:=xlPart, SearchOrder:=xlByRows, SearchDirection:=xlPrevious, MatchCase:=False)
    On Error GoTo 0
    If lastCell Is Nothing Then Exit Function      ' hoja vaca

    lastRow = lastCell.row

    On Error Resume Next
    Set lastCell = ws.Cells.find(What:="*", After:=ws.Cells(1, 1), LookIn:=xlFormulas, _
                                 LookAt:=xlPart, SearchOrder:=xlByColumns, SearchDirection:=xlPrevious, MatchCase:=False)
    On Error GoTo 0
    If lastCell Is Nothing Then Exit Function

    lastCol = lastCell.Column

    If lastRow < headerRow Or lastCol < leftCol Then Exit Function
    Set RangoDatosTight = ws.Range(ws.Cells(headerRow, leftCol), ws.Cells(lastRow, lastCol))
End Function

' === ltimo Excel por FECHA DE CREACIN (no modificacin) ===
Private Function UltimoExcelPorCreacion(ByVal carpeta As String, _
                                        Optional ByVal maxSeconds As Double = 15#) As String
    UltimoExcelPorCreacion = LatestExcelByCreation(carpeta, "*.xls*")
End Function

Private Function FindHeaderRow_HMap(ws As Worksheet, headers As Variant, _
                                    maxScanRows As Long, ByRef headerRow As Long) As Boolean
    Dim r As Long, i As Long, h As Object, ok As Boolean
    Dim candidate As Variant, found As Boolean
    FindHeaderRow_HMap = False
    headerRow = 0

    For r = 1 To maxScanRows
        Set h = HeaderMapCached(ws, r)   ' <<< usa la versin cacheada
        ok = True
        For i = LBound(headers) To UBound(headers)
            If IsArray(headers(i)) Then
                found = False
                For Each candidate In headers(i)
                    If hdr(h, CStr(candidate)) <> 0 Then
                        found = True
                        Exit For
                    End If
                Next candidate
                If Not found Then
                    ok = False
                    Exit For
                End If
            Else
                If hdr(h, CStr(headers(i))) = 0 Then
                    ok = False
                    Exit For
                End If
            End If
        Next i
        If ok Then
            headerRow = r
            FindHeaderRow_HMap = True
            Exit Function
        End If
    Next r
End Function

Private Sub SafeDeleteSheet(wb As Workbook, ByVal sheetName As String)
    On Error Resume Next
    Application.DisplayAlerts = False
    wb.Sheets(sheetName).Delete
    Application.DisplayAlerts = True
    On Error GoTo 0
End Sub

' === Helper de formato: zebra gris/blanco (formato estatico, editable manualmente) ===
Private Sub AplicarZebra( _
    ByVal ws As Worksheet, _
    ByVal firstDataRow As Long, _
    ByVal lastDataRow As Long, _
    ByVal lastDataCol As Long, _
    Optional ByVal gris As Long = &HF2F2F2)  ' RGB(242,242,242)

    If ws Is Nothing Then Exit Sub
    If lastDataRow < firstDataRow Then Exit Sub
    If lastDataCol < 1 Then Exit Sub

    Dim rng As Range
    Dim r As Long
    Set rng = ws.Range(ws.Cells(firstDataRow, 1), ws.Cells(lastDataRow, lastDataCol))

    With rng
        On Error Resume Next
        If .FormatConditions.count > 0 Then .FormatConditions.Delete
        .Interior.pattern = xlNone
        On Error GoTo 0
    End With

    For r = firstDataRow To lastDataRow
        If ((r - firstDataRow) Mod 2) = 0 Then
            ws.Range(ws.Cells(r, 1), ws.Cells(r, lastDataCol)).Interior.Color = gris
        End If
    Next r
End Sub

Private Sub AplicarResaltadoSobreLinea( _
    ByVal rngValores As Range, _
    ByVal celLinea As Range)

    If rngValores Is Nothing Then Exit Sub
    If celLinea Is Nothing Then Exit Sub
    If rngValores.Worksheet Is Nothing Then Exit Sub

    Dim addrLinea As String
    Dim addrLineaSheet As String
    addrLinea = celLinea.Address(RowAbsolute:=True, ColumnAbsolute:=True, ReferenceStyle:=xlA1)
    addrLineaSheet = celLinea.Address(True, True, xlA1, True)

    Dim idx As Long, fc As FormatCondition, fml As String
    With rngValores
        If .FormatConditions.count > 0 Then
            For idx = .FormatConditions.count To 1 Step -1
                On Error Resume Next
                fml = .FormatConditions(idx).Formula1
                On Error GoTo 0
                If InStr(1, fml, addrLineaSheet, vbTextCompare) > 0 _
                    Or InStr(1, fml, addrLinea, vbTextCompare) > 0 Then
                    .FormatConditions(idx).Delete
                End If
            Next idx
        End If

        ' Mantener la referencia en la misma hoja (sin prefijo de libro) para que
        ' el resaltado sobreviva a los guardados/SaveAs del archivo resultante.
        ' No usar literales decimales ni funciones regionales: Excel conserva esta
        ' comparacion A1 simple en el XLSX sin corromper Formula1.
        Dim firstValueAddr As String
        firstValueAddr = rngValores.Cells(1, 1).Address(RowAbsolute:=False, ColumnAbsolute:=False, ReferenceStyle:=xlA1)
        Dim formulaCF As String
        formulaCF = "=" & firstValueAddr & ">" & addrLinea
        Set fc = .FormatConditions.Add(Type:=xlExpression, Formula1:=formulaCF)
        On Error Resume Next
        fc.SetFirstPriority ' Darle prioridad sobre el formato zebra
        On Error GoTo 0
        fc.StopIfTrue = False
        fc.Interior.Color = RGB(255, 192, 0)
    End With
End Sub

Private Function BuscarColumnaPorcentaje( _
    ByVal hRep As Object, _
    ParamArray aliases() As Variant) As Long

    Dim col As Long, i As Long
    If hRep Is Nothing Then Exit Function

    ' Intento directo usando hdr
    For i = LBound(aliases) To UBound(aliases)
        col = hdr(hRep, CStr(aliases(i)))
        If col > 0 Then BuscarColumnaPorcentaje = col: Exit Function
    Next i

    Dim keys As Variant, haveKeys As Boolean
    On Error Resume Next
    keys = hRep.keys
    haveKeys = (Err.Number = 0)
    On Error GoTo 0
    If Not haveKeys Then Exit Function

    ' Búsqueda tolerante: normalizar espacios/mayúsculas
    Dim want As String, wantLoose As String
    Dim key As Variant, keyLoose As String
    For i = LBound(aliases) To UBound(aliases)
        want = NormalizeHeaderKey(CStr(aliases(i)))
        wantLoose = Replace$(want, " ", "")
        For Each key In keys
            keyLoose = Replace$(CStr(key), " ", "")
            If Len(keyLoose) = 0 Then GoTo NextKey
            If keyLoose = wantLoose Then
                BuscarColumnaPorcentaje = hRep(key)
                Exit Function
            ElseIf Len(wantLoose) > 0 Then
                If InStr(1, keyLoose, wantLoose, vbTextCompare) > 0 _
                    Or InStr(1, wantLoose, keyLoose, vbTextCompare) > 0 Then
                    BuscarColumnaPorcentaje = hRep(key)
                    Exit Function
                End If
            End If
NextKey:
        Next key
    Next i

    ' Fallback: cualquier encabezado que contenga "%" y "EJEC"
    For Each key In keys
        If InStr(1, CStr(key), "EJEC", vbTextCompare) > 0 _
            And InStr(1, CStr(key), "%", vbTextCompare) > 0 Then
            BuscarColumnaPorcentaje = hRep(key)
            Exit Function
        End If
    Next key
End Function

' === AutoFit determinstico: B:K y X:AD AutoFit; A y L:W por arrays (rpido) ===
Private Sub AutoFitSeguroReporte(ws As Worksheet)
    If ws Is Nothing Then Exit Sub

    Dim hadMergeInfo As Boolean, hadMergeEjec As Boolean
    Dim txtInfo As String, txtEjec As String
    Dim rInfo As Range, rEjec As Range
    Dim firstDataRow As Long: firstDataRow = 3
    Dim lastUsedCol As Long

    ' Encabezados combinados
    Set rInfo = ws.Range(ws.Cells(1, 1), ws.Cells(1, 4))      ' A1:D1
    Set rEjec = ws.Range(ws.Cells(1, 12), ws.Cells(1, 24))     ' L1:X1

    ' Descombinar para que nada infle el ancho
    If rInfo.MergeCells Then hadMergeInfo = True: txtInfo = rInfo(1, 1).Value2: rInfo.UnMerge
    If rEjec.MergeCells Then hadMergeEjec = True: txtEjec = rEjec(1, 1).Value2: rEjec.UnMerge

    ' ltima fila real mirando L..AD (12..30), as incluye totales si estn ah
    Dim lastRowBlock As Long, c As Long, lastUp As Long
    lastRowBlock = 2
    For c = 12 To 30
        lastUp = ws.Cells(ws.Rows.count, c).End(xlUp).row
        If lastUp > lastRowBlock Then lastRowBlock = lastUp
    Next c
    If lastRowBlock < 2 Then lastRowBlock = 2

    lastUsedCol = ws.Cells(2, ws.Columns.count).End(xlToLeft).Column
    If lastUsedCol = 0 Then lastUsedCol = ws.Cells(1, ws.Columns.count).End(xlToLeft).Column
    If lastUsedCol = 0 Then lastUsedCol = ws.UsedRange.Columns(ws.UsedRange.Columns.count).Column
    If lastUsedCol < 1 Then lastUsedCol = 1

    ' Apagar wraps/shrink en el bloque principal
    With ws.Range(ws.Cells(2, 1), ws.Cells(lastRowBlock, 30))
        .WrapText = False
        .ShrinkToFit = False
    End With

    ' === AutoFit general en bloques que NO son L:W ===
    ws.Range(ws.Cells(2, 2), ws.Cells(lastRowBlock, 11)).Columns.AutoFit   ' B..K
    ws.Range(ws.Cells(2, 24), ws.Cells(lastRowBlock, 30)).Columns.AutoFit  ' X..AD

    ' ===== Columna A (PG) por array (sin leer celda-a-celda) =====
    Dim arrA As Variant, maxLenA As Long, r As Long, t As String, need As Double
    If lastRowBlock >= 2 Then
        arrA = ws.Range(ws.Cells(2, 1), ws.Cells(lastRowBlock, 1)).Value2 ' A2:A(last)
        maxLenA = Len(CStr(ws.Cells(2, 1).Value2)) ' header en fila 2
        For r = 1 To UBound(arrA, 1)
            t = CStr(arrA(r, 1))
            If Len(t) > maxLenA Then maxLenA = Len(t)
        Next r
        need = Application.Max(4, maxLenA + 2)
        If need > 7 Then need = 7
        ws.Columns(1).ColumnWidth = need
    End If

    ' ===== Meses L:W (12 columnas) con arrays =====
    Dim MIN_W As Double: MIN_W = 8          ' mnimo razonable
    Dim MAX_W As Double: MAX_W = 14         ' tope para que NO queden anchas
    Dim PAD As Long: PAD = 1
    Dim arrCol As Variant, maxChars As Long, v As Variant, s As String

    For c = 12 To 23 ' L..W
        ' Header fila 2
        maxChars = Len(CStr(ws.Cells(2, c).Value2))
        ' Datos 3..lastRowBlock
        If lastRowBlock >= 3 Then
            arrCol = ws.Range(ws.Cells(3, c), ws.Cells(lastRowBlock, c)).Value2
            For r = 1 To UBound(arrCol, 1)
                v = arrCol(r, 1)
                If IsNumeric(v) Then
                    ' Representacin "#,##0" para aproximar lo que "ve" AutoFit
                    s = Format(CDbl(v), "#,##0")
                    If Len(s) > maxChars Then maxChars = Len(s)
                End If
            Next r
        End If
        need = maxChars + PAD
        If need < MIN_W Then need = MIN_W
        If need > MAX_W Then need = MAX_W
        ws.Columns(c).ColumnWidth = need
    Next c

    ' No ejecutar AutoFit desde fila 1: la fecha del reporte en A1 infla PG.
    If ws.Columns(1).ColumnWidth < 4 Then ws.Columns(1).ColumnWidth = 4
    If ws.Columns(1).ColumnWidth > 7 Then ws.Columns(1).ColumnWidth = 7

ReMerge:
    ' Recomponer merges con su estilo
    If hadMergeEjec Then
        With ws.Range(ws.Cells(1, 12), ws.Cells(1, 24))
            .Merge
            .Value2 = txtEjec
            .HorizontalAlignment = xlCenter
            .VerticalAlignment = xlCenter
            .Font.Bold = True
            .Interior.Color = RGB(200, 200, 200)
            .Borders.Weight = xlThin
        End With
    End If
    If hadMergeInfo Then
    With ws.Range(ws.Cells(1, 1), ws.Cells(1, 4))
        .Merge
        .Value2 = txtInfo
        .HorizontalAlignment = xlLeft
        .VerticalAlignment = xlCenter
        .Font.Bold = True
        .Font.Size = 11          ' << mantener tamao 11
    End With
    End If
End Sub

Private Sub EscribirFechaReporteVisible(ByVal ws As Worksheet, ByVal fechaReporte As Date, ByVal rangoMerge As String)
    If ws Is Nothing Then Exit Sub
    If Len(Trim$(rangoMerge)) = 0 Then rangoMerge = "A1:D1"

    Dim rng As Range
    Set rng = ws.Range(rangoMerge)
    On Error Resume Next
    If rng.MergeCells Then rng.UnMerge
    On Error GoTo 0

    With rng
        .Merge
        .Value2 = "Fecha de reporte: " & Format(fechaReporte, "dd/mm/yyyy")
        .HorizontalAlignment = xlLeft
        .VerticalAlignment = xlCenter
        .WrapText = False
        .ShrinkToFit = False
        .Font.name = "Calibri"
        .Font.Size = 11
    End With
    On Error Resume Next
    rng.Cells(1, 1).Characters(1, 18).Font.Bold = True
    On Error GoTo 0

    Dim totalW As Double, c As Long, minTotalW As Double
    minTotalW = Len("Fecha de reporte: dd/mm/yyyy") + 4
    For c = 1 To rng.Columns.count
        totalW = totalW + rng.Columns(c).ColumnWidth
    Next c
    If totalW < minTotalW Then
        rng.Columns(rng.Columns.count).ColumnWidth = rng.Columns(rng.Columns.count).ColumnWidth + (minTotalW - totalW)
    End If
End Sub

Private Sub EliminarColumnaPorEncabezado(ByVal ws As Worksheet, ByVal encabezado As String, ByVal headerRow As Long)
    If ws Is Nothing Then Exit Sub
    If headerRow < 1 Then headerRow = 2
    Dim h As Object, c As Long
    Set h = HeaderMapCached(ws, headerRow)
    c = hdr(h, encabezado)
    If c > 0 Then ws.Columns(c).Delete
End Sub

Private Function UltimaColumnaReporte(ByVal ws As Worksheet) As Long
    If ws Is Nothing Then Exit Function
    Dim c As Long
    c = ws.Cells(2, ws.Columns.count).End(xlToLeft).Column
    If c < 1 Then c = ws.UsedRange.Columns(ws.UsedRange.Columns.count).Column
    UltimaColumnaReporte = c
End Function

Private Sub AplicarFormatoComunReporte(ByVal ws As Worksheet, Optional ByVal firstRow As Long = 3, Optional ByVal lastRow As Long = 0)
    If ws Is Nothing Then Exit Sub
    Dim lastCol As Long: lastCol = UltimaColumnaReporte(ws)
    If lastCol < 1 Then Exit Sub
    If lastRow <= 0 Then lastRow = ws.Cells(ws.Rows.count, 1).End(xlUp).row
    If lastRow < 2 Then lastRow = 2

    With ws.Cells
        .Font.name = "Calibri"
    End With
    With ws.Range(ws.Cells(2, 1), ws.Cells(2, lastCol))
        .Interior.Color = RGB(184, 204, 228)
        .Font.Bold = True
        .Font.Size = 11
        .Borders.Weight = xlThin
    End With
    If lastRow >= firstRow Then
        With ws.Range(ws.Cells(firstRow, 1), ws.Cells(lastRow, lastCol))
            .Font.Size = 10
            .Borders.Weight = xlThin
            .WrapText = False
        End With
    End If

    Dim c As Long, hdrTxt As String
    For c = 1 To lastCol
        hdrTxt = CStr(ws.Cells(2, c).Value2)
        If InStr(1, hdrTxt, "%", vbTextCompare) > 0 Then
            ws.Range(ws.Cells(firstRow, c), ws.Cells(lastRow, c)).NumberFormat = "0.00%"
        End If
        If ws.Columns(c).ColumnWidth > 28 Then ws.Columns(c).ColumnWidth = 28
    Next c
    If ws.Columns(1).ColumnWidth > 7 And UCase$(Trim$(CStr(ws.Cells(2, 1).Value2))) = "PG" Then ws.Columns(1).ColumnWidth = 7

    Dim area As Range, seenAreas As Object, addrArea As String
    Set seenAreas = CreateObject("Scripting.Dictionary")
    For c = 1 To lastCol
        Set area = ws.Cells(1, c).MergeArea
        addrArea = area.Address(False, False)
        If Not seenAreas.Exists(addrArea) Then
            seenAreas(addrArea) = True
            If area.Columns.count > 1 Then
                If InStr(1, CStr(area.Cells(1, 1).Value2), "Fecha de reporte:", vbTextCompare) = 0 Then
                    With area
                        .Interior.Color = RGB(200, 200, 200)
                        .Font.Bold = True
                        .HorizontalAlignment = xlCenter
                        .VerticalAlignment = xlCenter
                        .Borders.Weight = xlThin
                    End With
                End If
            End If
        End If
    Next c

    On Error Resume Next
    ws.Activate
    ws.Range("A3").Select
    With ws.parent.Windows(1)
        .FreezePanes = False
        .SplitRow = 0
        .SplitColumn = 0
        .FreezePanes = True
    End With
    On Error GoTo 0
End Sub

' === AutoFit especifico para el reporte de Transferencias ===

Private Sub AutoFitTransferencias(ByVal ws As Worksheet)

    If ws Is Nothing Then Exit Sub



    Dim lastRow As Long
    Dim lastRowCol2 As Long

    lastRow = ws.Cells(ws.Rows.count, 1).End(xlUp).row
    lastRowCol2 = ws.Cells(ws.Rows.count, 2).End(xlUp).row
    If lastRowCol2 > lastRow Then lastRow = lastRowCol2

    If lastRow < 2 Then Exit Sub



    Dim hadTitulo As Boolean, hadEjec As Boolean

    Dim txtTitulo As String, txtEjec As String

    Dim rngTitulo As Range, rngEjec As Range



    Set rngTitulo = ws.Range("A1:B1")

    Set rngEjec = ws.Range("D1:P1")



    If rngTitulo.MergeCells Then

        hadTitulo = True

        txtTitulo = rngTitulo(1, 1).Value2

        rngTitulo.UnMerge

    End If



    If rngEjec.MergeCells Then

        hadEjec = True

        txtEjec = rngEjec(1, 1).Value2

        rngEjec.UnMerge

    End If



    With ws.Range(ws.Cells(2, 1), ws.Cells(lastRow, 22))

        .WrapText = False

        .Columns.AutoFit

    End With



    If ws.Columns(1).ColumnWidth < Len(ws.Cells(2, 1).Value2) + 2 Then

        ws.Columns(1).ColumnWidth = Len(ws.Cells(2, 1).Value2) + 2

    End If



    If hadEjec Then

        With ws.Range("D1:P1")

            .Merge

            .Value2 = txtEjec

            .HorizontalAlignment = xlCenter

            .VerticalAlignment = xlCenter

            .Font.Bold = True

            .Font.Size = 11

            .Interior.Color = RGB(200, 200, 200)

            .Borders.Weight = xlThin

        End With

    End If



    If hadTitulo Then
        With ws.Range("A1:B1")
            .Merge
            .Value2 = txtTitulo
            .HorizontalAlignment = xlLeft
            .VerticalAlignment = xlCenter
            .Font.Size = 11
        End With
        On Error Resume Next
        ws.Range("A1").Characters(1, 18).Font.Bold = True
        On Error GoTo 0
    End If
End Sub

Private Sub AutoFitRecursos(ByVal ws As Worksheet)
    If ws Is Nothing Then Exit Sub

    Dim lastRow As Long
    lastRow = ws.Cells(ws.Rows.count, 1).End(xlUp).row
    If lastRow < 2 Then Exit Sub

    Dim hadTitulo As Boolean, hadRecaud As Boolean
    Dim txtTitulo As String, txtRecaud As String
    Dim rngTitulo As Range, rngRecaud As Range

    Set rngTitulo = ws.Range("A1:B1")
    Set rngRecaud = ws.Range(ws.Cells(1, 6), ws.Cells(1, 17))

    If rngTitulo.MergeCells Then
        hadTitulo = True
        txtTitulo = rngTitulo(1, 1).Value2
        rngTitulo.UnMerge
    End If

    If rngRecaud.MergeCells Then
        hadRecaud = True
        txtRecaud = rngRecaud(1, 1).Value2
        rngRecaud.UnMerge
    End If

    With ws.Range(ws.Cells(2, 1), ws.Cells(lastRow, 20))
        .WrapText = False
        .Columns.AutoFit
    End With

    If ws.Columns(1).ColumnWidth < Len(ws.Cells(2, 1).Value2) + 2 Then
        ws.Columns(1).ColumnWidth = Len(ws.Cells(2, 1).Value2) + 2
    End If

    If hadRecaud Then
        With ws.Range(ws.Cells(1, 8), ws.Cells(1, 20))
            .Merge
            .Value2 = txtRecaud
            .HorizontalAlignment = xlCenter
            .VerticalAlignment = xlCenter
            .Font.Bold = True
            .Font.Size = 11
            .Interior.Color = RGB(200, 200, 200)
            .Borders.Weight = xlThin
        End With
    End If

    If hadTitulo Then
        With ws.Range("A1:B1")
            .Merge
            .Value2 = txtTitulo
            .HorizontalAlignment = xlLeft
            .VerticalAlignment = xlCenter
            .Font.Size = 11
        End With
        On Error Resume Next
        ws.Range("A1").Characters(1, 18).Font.Bold = True
        On Error GoTo 0
    End If
End Sub

Public Function AbrirLigero(ByVal path As String, Optional ByVal rO As Boolean = True) As Workbook
    ' Abre ms rpido y sin prompts de UpdateLinks/ReadOnly recomendado/MRU.
    Dim prevAsk As Boolean, prevAlerts As Boolean
    If Len(path) = 0 Or Len(Dir$(path)) = 0 Then Exit Function

    prevAsk = Application.AskToUpdateLinks
    prevAlerts = Application.DisplayAlerts
    Application.AskToUpdateLinks = False
    Application.DisplayAlerts = False

    On Error GoTo CleanFail
    Set AbrirLigero = Workbooks.Open( _
        fileName:=path, _
        readOnly:=rO, _
        UpdateLinks:=0, _
        IgnoreReadOnlyRecommended:=True, _
        AddToMru:=False)
CleanExit:
    Application.AskToUpdateLinks = prevAsk
    Application.DisplayAlerts = prevAlerts
    Exit Function
CleanFail:
    ' Si falla, restauramos estado y devolvemos Nothing
    Resume CleanExit
End Function
Private Function TryOpenWB(ByVal fullPath As String, Optional ByVal readOnly As Boolean = True) As Workbook
    On Error GoTo EH
    Dim fn As String: fn = Dir$(fullPath)
    If Len(fn) = 0 Then
        ' No existe en disco
        LogAdd "ERROR", "TryOpenWB", "No existe: " & fullPath
        Set TryOpenWB = Nothing
        Exit Function
    End If

    ' Si ya est abierto (no se pueden abrir dos con el mismo nombre)
    Dim wbOpen As Workbook
    For Each wbOpen In Application.Workbooks
        If StrComp(wbOpen.name, fn, vbTextCompare) = 0 Then
            Set TryOpenWB = wbOpen
            Exit Function
        End If
    Next wbOpen

    ' Abrir en modo seguro
    Set TryOpenWB = Application.Workbooks.Open( _
                        fileName:=fullPath, _
                        readOnly:=readOnly, _
                        UpdateLinks:=False, _
                        Notify:=False, _
                        AddToMru:=False, _
                        IgnoreReadOnlyRecommended:=True)
    Exit Function
EH:
    LogAdd "ERROR", "TryOpenWB", "Open fall: " & fullPath & " | " & Err.Number & " - " & Err.Description
    Set TryOpenWB = Nothing
End Function

Private Function NormalizarClaveCajasChicas(ByVal rawKey As Variant) As String
    Dim parts As Variant
    parts = Split(Trim$(CStr(rawKey)), "-")
    If UBound(parts) <> 3 Then Exit Function
    If Len(Trim$(CStr(parts(0)))) = 0 Or _
       Len(Digitos4(parts(1))) = 0 Or _
       Len(Digitos4(parts(2))) = 0 Or _
       Len(Trim$(CStr(parts(3)))) = 0 Then Exit Function
    NormalizarClaveCajasChicas = _
        Trim$(CStr(parts(0))) & "-" & Digitos4(parts(1)) & "-" & _
        Digitos4(parts(2)) & "-" & Trim$(CStr(parts(3)))
End Function

Private Sub IncorporarClavesCupos_CajasChicas( _
    ByVal dict As Object, _
    ByVal rutaCupos As String)

    Dim wb As Workbook, ws As Worksheet, rng As Range, h As Object
    Dim rHdr As Long, cKey As Long, cR As Long, cUE As Long
    Dim cDep As Long, cObra As Long, cImp As Long, cRAux As Long
    Dim lastRow As Long, r As Long, key As String
    Dim sR As String, sUE As String, sDep As String, sObra As String
    Dim parts As Variant, headers As Variant, headerName As Variant
    Dim agregadas As Long
    On Error GoTo EH

    If dict Is Nothing Then Exit Sub
    If Len(rutaCupos) = 0 Or Len(Dir$(rutaCupos)) = 0 Then Exit Sub

    Set wb = AbrirLigero(rutaCupos, True)
    If wb Is Nothing Then Exit Sub

    For Each ws In wb.Worksheets
        Set rng = RangoDatosTight(ws, 1, 1)
        If Not rng Is Nothing Then Exit For
    Next ws
    If rng Is Nothing Then GoTo FIN

    headers = Array("IMPORTE", "CUPO", "MONTO", "IMPORTE MONEDA NACIONAL")
    For rHdr = 1 To 10
        Set h = HeaderMapCached(ws, rHdr)
        If Not h Is Nothing Then
            cImp = 0
            For Each headerName In headers
                If cImp = 0 Then cImp = hdr(h, CStr(headerName))
            Next headerName
            If cImp > 0 Then Exit For
        End If
    Next rHdr
    If cImp = 0 Then GoTo FIN

    cKey = hdr(h, "CONCATENAR")
    cR = hdr(h, "RUBRO")
    cUE = hdr(h, "UE2")
    cDep = hdr(h, "DEP2")
    cObra = hdr(h, "OBRA")
    If cKey = 0 And cR * cUE * cDep * cObra = 0 Then GoTo FIN

    cRAux = FirstHdr(h, Array( _
        "R. AUX", _
        "R. AUX CODIGO NUMERICO", _
        "R. AUX CÃ“DIGO NUMÃ‰RICO", _
        "R. Aux", _
        "R. Aux Codigo Numerico", _
        "R. Aux CÃ³digo numÃ©rico"))

    lastRow = ws.Cells(ws.Rows.count, IIf(cKey > 0, cKey, cR)).End(xlUp).row
    For r = rHdr + 1 To lastRow
        If cRAux > 0 Then
            If DebeExcluirRAuxControlCupos(ws.Cells(r, cRAux).Value2) Then GoTo NextRow
        End If

        sR = "": sUE = "": sDep = "": sObra = ""
        If cKey > 0 Then
            key = NormalizarClaveCajasChicas(ws.Cells(r, cKey).Value2)
            If Len(key) > 0 Then
                parts = Split(key, "-")
                sR = Trim$(CStr(parts(0)))
                sUE = CStr(parts(1))
                sDep = CStr(parts(2))
                sObra = Trim$(CStr(parts(3)))
            End If
        Else
            sR = Trim$(CStr(ws.Cells(r, cR).Value2))
            sUE = Digitos4(ws.Cells(r, cUE).Value2)
            sDep = Digitos4(ws.Cells(r, cDep).Value2)
            sObra = Trim$(CStr(ws.Cells(r, cObra).Value2))
        End If

        If Len(sR) > 0 And Len(sUE) > 0 And Len(sDep) > 0 And Len(sObra) > 0 Then
            key = sR & "-" & sUE & "-" & sDep & "-" & sObra
            If Not dict.Exists(key) Then
                dict.Add key, Array(sR, sUE, sDep, sObra, 0#, 0#)
                agregadas = agregadas + 1
            End If
        End If
NextRow:
    Next r
    LogAdd "CUPOS_CAJAS", "Union de claves", _
        "Claves agregadas desde Cupos=" & CStr(agregadas)

FIN:
    If Not wb Is Nothing Then wb.Close saveChanges:=False
    Exit Sub

EH:
    LogAdd "ERROR", "IncorporarClavesCupos_CajasChicas", _
        Err.Number & " - " & Err.Description
    Resume FIN
End Sub

'------------------------------------------------------------------------------
' Construir "PivotValoresCCH" SIN PivotTable (con filtro PG=2 y Spg=95)
' Salida: Hoja "PivotValoresCCH" con columnas:
'   Rubro | UE2 | Dep2 | Obra | Concatenar | Suma de Asignado | Suma de Afectado
'------------------------------------------------------------------------------
Private Function CrearValoresCCH_SinPivot(ByVal wsSrc As Worksheet) As Worksheet
    Dim h As Object, rng As Range, wb As Workbook, wsOut As Worksheet
    Dim cRubro As Long, cUE2 As Long, cDep2 As Long, cObra As Long, cAsig As Long, cAfec As Long
    Dim cPGnum As Long, cSPGnum As Long, cPGtxt As Long, cSPGtxt As Long
    Dim relRubro As Long, relUE2 As Long, relDep2 As Long, relObra As Long, relAsig As Long, relAfec As Long
    Dim relPGnum As Long, relSPGnum As Long, relPGtxt As Long, relSPGtxt As Long
    Dim nRows As Long, r As Long
    Dim RUB As Variant, ue2 As Variant, DEP2 As Variant, OBR As Variant, asig As Variant, afec As Variant
    Dim PGn As Variant, SPGn As Variant, PGt As Variant, SPGt As Variant
    Dim dict As Object, key As String, vals As Variant
    Dim pasaPG As Boolean, pasaSPG As Boolean

    If wsSrc Is Nothing Then Exit Function
    Set rng = RangoDatosTight(wsSrc, 1, 1)
    If rng Is Nothing Then Exit Function

    Set h = HeaderMapCached(wsSrc, 1)

    ' Filtros PG/SPG
    cPGnum = hdr(h, PF_PG_NUM)      ' "PG Código numérico"
    cSPGnum = hdr(h, PF_SPG_NUM)    ' "Spg Código numérico"
    cPGtxt = hdr(h, PF_PG)          ' "PG"
    cSPGtxt = hdr(h, PF_SPG)        ' "Spg"
    If (cPGnum = 0 And cPGtxt = 0) Or (cSPGnum = 0 And cSPGtxt = 0) Then
        MsgBox "CrearValoresCCH_SinPivot: no se encontraron columnas PG/Spg para filtrar.", vbCritical
        Exit Function
    End If

    ' Claves y valores
    cRubro = hdr(h, "Rubro")
    cUE2 = hdr(h, "UE2")
    cDep2 = hdr(h, "Dep2")
    cObra = hdr(h, "Obra")
    cAsig = hdr(h, "Asignado")
    cAfec = hdr(h, "Afectado")  ' opcional

    If cRubro * cUE2 * cDep2 * cObra = 0 Or cAsig = 0 Then
        MsgBox "CrearValoresCCH_SinPivot: faltan columnas clave (Rubro/UE2/Dep2/Obra/Asignado).", vbCritical
        Exit Function
    End If

    ' ndices relativos
    If cPGnum > 0 Then relPGnum = cPGnum - rng.Column + 1
    If cSPGnum > 0 Then relSPGnum = cSPGnum - rng.Column + 1
    If cPGtxt > 0 Then relPGtxt = cPGtxt - rng.Column + 1
    If cSPGtxt > 0 Then relSPGtxt = cSPGtxt - rng.Column + 1

    relRubro = cRubro - rng.Column + 1
    relUE2 = cUE2 - rng.Column + 1
    relDep2 = cDep2 - rng.Column + 1
    relObra = cObra - rng.Column + 1
    relAsig = cAsig - rng.Column + 1
    If cAfec > 0 Then relAfec = cAfec - rng.Column + 1

    nRows = rng.Rows.count
    If nRows < 2 Then Exit Function

    ' Cargar SOLO columnas necesarias
    If relPGnum > 0 Then PGn = rng.Columns(relPGnum).Value2
    If relSPGnum > 0 Then SPGn = rng.Columns(relSPGnum).Value2
    If relPGtxt > 0 Then PGt = rng.Columns(relPGtxt).Value2
    If relSPGtxt > 0 Then SPGt = rng.Columns(relSPGtxt).Value2

    RUB = rng.Columns(relRubro).Value2
    ue2 = rng.Columns(relUE2).Value2
    DEP2 = rng.Columns(relDep2).Value2
    OBR = rng.Columns(relObra).Value2
    asig = rng.Columns(relAsig).Value2
    If relAfec > 0 Then afec = rng.Columns(relAfec).Value2

    Set dict = CreateObject("Scripting.Dictionary")
    dict.CompareMode = vbTextCompare

    Dim usePGnum As Boolean: usePGnum = (relPGnum > 0)
    Dim useSPGnum As Boolean: useSPGnum = (relSPGnum > 0)

    Dim sR As String, sU As String, sD As String, sO As String
    Dim asigVal As Double, afecVal As Double
    Integridad_MarcarFuente "AsignadosGastos"

    For r = 2 To nRows
        ' PG/SPG (rama decidida una vez)
        If usePGnum Then
            If CLngFast(PGn(r, 1)) <> K_PG Then GoTo NextR
        Else
            If CLngFast(PGt(r, 1)) <> K_PG Then GoTo NextR
        End If

        If useSPGnum Then
            If CLngFast(SPGn(r, 1)) <> K_SPG Then GoTo NextR
        Else
            If CLngFast(SPGt(r, 1)) <> K_SPG Then GoTo NextR
        End If

        ' Componentes de clave (una sola conversin y sin Trim innecesario)
        sR = CStr(RUB(r, 1))
        sU = CStr(ue2(r, 1))
        sD = CStr(DEP2(r, 1))
        sO = CStr(OBR(r, 1))
        If Len(sR) = 0 Or Len(sU) = 0 Or Len(sD) = 0 Or Len(sO) = 0 Then
            Integridad_RegistrarFuenteSegura INTEGRITY_PRIMARY_SHEET, "AsignadosGastos", _
                "Asignado", asig(r, 1), False, "CLAVE_VACIA", _
                "Cajas Chicas/Asignados fila " & CStr(rng.row + r - 1)
            If relAfec > 0 Then Integridad_RegistrarFuenteSegura INTEGRITY_PRIMARY_SHEET, _
                "AsignadosGastos", "Afectado", afec(r, 1), False, "CLAVE_VACIA", _
                "Cajas Chicas/Afectado fila " & CStr(rng.row + r - 1)
            GoTo NextR
        End If

        key = sR & "-" & sU & "-" & sD & "-" & sO

        Integridad_RegistrarFuenteSegura INTEGRITY_PRIMARY_SHEET, "AsignadosGastos", _
            "Asignado", asig(r, 1), True, key, _
            "Cajas Chicas/Asignados fila " & CStr(rng.row + r - 1)
        If relAfec > 0 Then Integridad_RegistrarFuenteSegura INTEGRITY_PRIMARY_SHEET, _
            "AsignadosGastos", "Afectado", afec(r, 1), True, key, _
            "Cajas Chicas/Afectado fila " & CStr(rng.row + r - 1)

        If Not dict.Exists(key) Then
            dict.Add key, Array(sR, sU, sD, sO, 0#, 0#)  ' inicializar acumuladores en Double
        End If

        vals = dict(key)
        asigVal = CDblFast(asig(r, 1))
        vals(4) = vals(4) + asigVal

        If relAfec > 0 Then
            afecVal = CDblFast(afec(r, 1))
            vals(5) = vals(5) + afecVal
        End If

        dict(key) = vals
NextR:
    Next r

    ' La grilla usa la union Asignados + Cupos. Esto conserva tambien claves
    ' oficiales de Cupos con importe cero, que deben quedar trazables aunque no
    ' exista una fila equivalente en Asignados.
    IncorporarClavesCupos_CajasChicas dict, PathCupoCajasChicas()

    ' Hoja salida
    Set wb = wsSrc.parent
    On Error Resume Next
    Application.DisplayAlerts = False
    wb.Sheets("PivotValoresCCH").Delete
    Application.DisplayAlerts = True
    On Error GoTo 0

    Set wsOut = wb.Sheets.Add
    wsOut.name = "PivotValoresCCH"

    wsOut.Range("A1").Value2 = "Rubro"
    wsOut.Range("B1").Value2 = "UE2"
    wsOut.Range("C1").Value2 = "Dep2"
    wsOut.Range("D1").Value2 = "Obra"
    wsOut.Range("E1").Value2 = "Concatenar"
    wsOut.Range("F1").Value2 = "Suma de Asignado"
    wsOut.Range("G1").Value2 = "Suma de Afectado"

    If dict.count > 0 Then
        Dim arrOut() As Variant, keys As Variant, i As Long
        keys = dict.keys
        ReDim arrOut(1 To dict.count, 1 To 7)
        For i = 0 To dict.count - 1
            vals = dict(keys(i))
            arrOut(i + 1, 1) = vals(0)
            arrOut(i + 1, 2) = vals(1)
            arrOut(i + 1, 3) = vals(2)
            arrOut(i + 1, 4) = vals(3)
            arrOut(i + 1, 5) = CStr(vals(0)) & "-" & CStr(vals(1)) & "-" & CStr(vals(2)) & "-" & CStr(vals(3))
            arrOut(i + 1, 6) = vals(4)
            arrOut(i + 1, 7) = vals(5)
        Next i
        wsOut.Range("A2").Resize(dict.count, 7).Value2 = arrOut
    End If

    Set CrearValoresCCH_SinPivot = wsOut
End Function

Private Sub RecalcularDerivadosReporte( _
    ByVal ws As Worksheet, _
    ByVal firstRow As Long, _
    ByVal lastRow As Long, _
    Optional ByVal compromisosArr As Variant)

    ' Calcula en bloque: W(23), Y(25), Z(26), AA(27) a partir de:
    ' Meses K:V (11..22), Cupo J(10) y compromisos (array externo).
    If ws Is Nothing Then Exit Sub
    If lastRow < firstRow Then Exit Sub

    Dim n As Long, i As Long, j As Long
    Dim arrMeses As Variant, arrCupo As Variant
    Dim arrAcum As Variant, arrCompNL As Variant, arrSaldo As Variant, arrPct As Variant
    Dim sumMes As Double, cupo As Double, comp As Double
    Dim hasComp As Boolean

    n = lastRow - firstRow + 1

    ' Leer bloques
    arrMeses = ws.Range(ws.Cells(firstRow, 11), ws.Cells(lastRow, 22)).Value2  ' K..V (12 cols)
    arrCupo = ws.Range(ws.Cells(firstRow, 10), ws.Cells(lastRow, 10)).Value2   ' J
    hasComp = IsArray(compromisosArr)

    ' Preparar arrays columnares
    ReDim arrAcum(1 To n, 1 To 1)
    ReDim arrCompNL(1 To n, 1 To 1)
    ReDim arrSaldo(1 To n, 1 To 1)
    ReDim arrPct(1 To n, 1 To 1)

    For i = 1 To n
        sumMes = 0
        For j = 1 To 12
            If IsNumeric(arrMeses(i, j)) Then sumMes = sumMes + CDbl(arrMeses(i, j))
        Next j

        cupo = 0: If IsNumeric(arrCupo(i, 1)) Then cupo = CDbl(arrCupo(i, 1))
        comp = 0
        If hasComp Then
            On Error Resume Next
            If IsNumeric(compromisosArr(i, 1)) Then comp = CDbl(compromisosArr(i, 1))
            On Error GoTo 0
        End If

        arrAcum(i, 1) = sumMes                    ' W = Acumulado
        arrCompNL(i, 1) = sumMes - comp           ' Y = Acumulado - Comprometido
        arrSaldo(i, 1) = cupo - sumMes            ' Z = Cupo - Acumulado
        If cupo <> 0 Then
            arrPct(i, 1) = sumMes / cupo          ' AA = Acumulado / Cupo
        Else
            arrPct(i, 1) = 0
        End If
    Next i

    ' Volcar en bloque
    ws.Range(ws.Cells(firstRow, 23), ws.Cells(lastRow, 23)).Value2 = arrAcum
    ws.Range(ws.Cells(firstRow, 25), ws.Cells(lastRow, 25)).Value2 = arrCompNL
    ws.Range(ws.Cells(firstRow, 26), ws.Cells(lastRow, 26)).Value2 = arrSaldo
    ws.Range(ws.Cells(firstRow, 27), ws.Cells(lastRow, 27)).Value2 = arrPct

    ' Formatos (por si no estaban)
    ws.Range(ws.Cells(firstRow, 23), ws.Cells(lastRow, 26)).NumberFormat = "#,##0"
    ws.Range(ws.Cells(firstRow, 27), ws.Cells(lastRow, 27)).NumberFormat = "0.00%"
End Sub

Private Sub RecalcularFilaTotales(ByVal ws As Worksheet)
    If ws Is Nothing Then Exit Sub

    Dim nm As name, filaTot As Long
    On Error Resume Next
    Set nm = ws.names("FilaTotales")
    On Error GoTo 0

    If nm Is Nothing Then Exit Sub

    On Error Resume Next
    filaTot = nm.RefersToRange.row
    On Error GoTo 0
    If filaTot < 1 Then Exit Sub

    ' Recalcula SOLO las frmulas de I..AD en la fila TOTAL
        Dim lastCol As Long
    With ws
        On Error Resume Next
        lastCol = .Cells(filaTot, .Columns.count).End(xlToLeft).Column
        On Error GoTo 0
        If lastCol < 1 Then Exit Sub
        ' Recalcula todas las frmulas presentes en la fila TOTAL, incluidas las columnas iniciales del reporte
        .Range(.Cells(filaTot, 1), .Cells(filaTot, lastCol)).Calculate
    End With
End Sub

Private Function DebeExcluirRAuxControlCupos(ByVal valor As Variant) As Boolean
    Dim codigo As Long
    codigo = CLngFast(valor)
    Select Case codigo
        Case 232000, 235000
            DebeExcluirRAuxControlCupos = True
    End Select
End Function

Private Sub CargarCuposEnReporte( _
    ByVal wsReporte As Worksheet, _
    ByVal filaInicioDatos As Long, _
    ByVal ultimaFilaReporte As Long)

    On Error GoTo EH

    Dim ruta As String: ruta = PathCupoCajasChicas()
    Dim wb As Workbook, ws As Worksheet, rng As Range, h As Object
    Dim rHdr As Long, cKey As Long, cR As Long, cu As Long, cD As Long, cO As Long, cImp As Long, cRAux As Long
    Dim lastRow As Long, arrKey, arrR, ArrU, arrD, ArrO, arrImp, ArrRAux, dict As Object
    Dim arrRRep As Variant, arrUERep As Variant, arrDepRep As Variant, arrObraRep As Variant
    Dim i As Long, key As String, v As Double
    Dim n As Long, arrRepKeys, out() As Variant
    Dim sht As Worksheet
    Dim ok As Boolean, nm As Variant
    Dim headers As Variant

    n = ultimaFilaReporte - filaInicioDatos + 1
    If wsReporte Is Nothing Or n <= 0 Then Exit Sub

    arrRRep = wsReporte.Range(wsReporte.Cells(filaInicioDatos, 3), wsReporte.Cells(ultimaFilaReporte, 3)).Value2
    arrUERep = wsReporte.Range(wsReporte.Cells(filaInicioDatos, 5), wsReporte.Cells(ultimaFilaReporte, 5)).Value2
    arrDepRep = wsReporte.Range(wsReporte.Cells(filaInicioDatos, 7), wsReporte.Cells(ultimaFilaReporte, 7)).Value2
    arrObraRep = wsReporte.Range(wsReporte.Cells(filaInicioDatos, 8), wsReporte.Cells(ultimaFilaReporte, 8)).Value2

    ReDim arrRepKeys(1 To n, 1 To 1)
    ReDim out(1 To n, 1 To 1)

    Dim rVal As String, uVal As String, dVal As String, oVal As String
    For i = 1 To n
        rVal = Trim$(CStr(arrRRep(i, 1)))
        uVal = Digitos4(arrUERep(i, 1))
        dVal = Digitos4(arrDepRep(i, 1))
        oVal = Trim$(CStr(arrObraRep(i, 1)))
        If Len(rVal) > 0 And Len(uVal) > 0 And Len(dVal) > 0 And Len(oVal) > 0 Then
            arrRepKeys(i, 1) = rVal & "-" & uVal & "-" & dVal & "-" & oVal
        Else
            arrRepKeys(i, 1) = ""
        End If
    Next i

    If Len(Dir$(ruta)) = 0 Then
        LogAdd "CUPOS", "No se encontr el archivo", ruta
        wsReporte.Range(wsReporte.Cells(filaInicioDatos, 10), wsReporte.Cells(ultimaFilaReporte, 10)).Value2 = out
        Exit Sub
    End If

    Set wb = AbrirLigero(ruta, True)
    If wb Is Nothing Then GoTo SETZERO

    Set ws = Nothing
    For Each sht In wb.Worksheets
        Set rng = RangoDatosTight(sht, 1, 1)
        If Not rng Is Nothing Then
            Set ws = sht
            Exit For
        End If
    Next sht
    If ws Is Nothing Then GoTo CLOSE_SETZERO

    headers = Array("IMPORTE", "CUPO", "MONTO", "IMPORTE MONEDA NACIONAL")
    For rHdr = 1 To 10
        Set h = HeaderMapCached(ws, rHdr)
        If Not h Is Nothing Then
            cImp = 0
            For Each nm In headers
                If cImp = 0 Then cImp = hdr(h, CStr(nm))
            Next nm
            If cImp > 0 Then
                ok = True
                Exit For
            End If
        End If
    Next rHdr
    If Not ok Then GoTo CLOSE_SETZERO

    ' buscar clave: preferir "Concatenar", si no armar con Rubro/UE2/Dep2/Obra
    cKey = hdr(h, "CONCATENAR")
    If cKey = 0 Then
        cR = hdr(h, "RUBRO")
        cu = hdr(h, "UE2")
        cD = hdr(h, "DEP2")
        cO = hdr(h, "OBRA")
        If cR * cu * cD * cO = 0 Then GoTo CLOSE_SETZERO
    End If

    cRAux = FirstHdr(h, Array( _
        "R. AUX", _
        "R. AUX CODIGO NUMERICO", _
        "R. AUX CÓDIGO NUMÉRICO", _
        "R. Aux", _
        "R. Aux Codigo Numerico", _
        "R. Aux Código numérico"))

    lastRow = ws.Cells(ws.Rows.count, IIf(cKey > 0, cKey, cR)).End(xlUp).row
    If lastRow <= rHdr Then GoTo CLOSE_SETZERO

    Set dict = CreateObject("Scripting.Dictionary")
    dict.CompareMode = vbTextCompare
    Dim reportKeys As Object: Set reportKeys = CreateObject("Scripting.Dictionary")
    reportKeys.CompareMode = vbTextCompare
    For i = 1 To n
        key = Trim$(CStr(arrRepKeys(i, 1)))
        If Len(key) > 0 Then reportKeys(key) = True
    Next i
    Integridad_MarcarFuente "Cupos"

    ' cargar arrays
    If cKey > 0 Then
        arrKey = ws.Range(ws.Cells(rHdr + 1, cKey), ws.Cells(lastRow, cKey)).Value2
    Else
        arrR = ws.Range(ws.Cells(rHdr + 1, cR), ws.Cells(lastRow, cR)).Value2
        ArrU = ws.Range(ws.Cells(rHdr + 1, cu), ws.Cells(lastRow, cu)).Value2
        arrD = ws.Range(ws.Cells(rHdr + 1, cD), ws.Cells(lastRow, cD)).Value2
        ArrO = ws.Range(ws.Cells(rHdr + 1, cO), ws.Cells(lastRow, cO)).Value2
    End If
    arrImp = ws.Range(ws.Cells(rHdr + 1, cImp), ws.Cells(lastRow, cImp)).Value2
    If cRAux > 0 Then ArrRAux = ws.Range(ws.Cells(rHdr + 1, cRAux), ws.Cells(lastRow, cRAux)).Value2

    ' build dict suma
    For i = 1 To UBound(arrImp, 1)
        If cRAux > 0 Then
            If DebeExcluirRAuxControlCupos(ArrRAux(i, 1)) Then GoTo NextCupoRow
        End If
        If cKey > 0 Then
            key = NormalizarClaveCajasChicas(arrKey(i, 1))
        Else
            key = Trim$(CStr(arrR(i, 1))) & "-" & _
                  Digitos4(ArrU(i, 1)) & "-" & _
                  Digitos4(arrD(i, 1)) & "-" & _
                  Trim$(CStr(ArrO(i, 1)))
        End If
        Integridad_RegistrarFuenteSegura wsReporte.name, "Cupos", "Cupo", _
            arrImp(i, 1), (Len(key) > 0 And reportKeys.Exists(key)), _
            IIf(Len(key) = 0, "CLAVE_VACIA", key), _
            "Cajas Chicas/Cupos fila " & CStr(rHdr + i)
        If Len(key) > 0 Then
            v = CDblFast(arrImp(i, 1))
            If dict.Exists(key) Then
                dict(key) = CDblFast(dict(key)) + v
            Else
                dict.Add key, v
            End If
        End If
NextCupoRow:
    Next i

    ' mapear a reporte
    For i = 1 To n
        key = Trim$(CStr(arrRepKeys(i, 1)))
        If Len(key) > 0 And dict.Exists(key) Then
            out(i, 1) = CDblFast(dict(key))
        Else
            out(i, 1) = 0
        End If
    Next i

    wsReporte.Range(wsReporte.Cells(filaInicioDatos, 10), wsReporte.Cells(ultimaFilaReporte, 10)).Value2 = out
    LogAdd "CUPOS", "Cargados", "Claves=" & dict.count
    wb.Close False
    Exit Sub

CLOSE_SETZERO:
    If Not wb Is Nothing Then wb.Close False
SETZERO:
    wsReporte.Range(wsReporte.Cells(filaInicioDatos, 10), wsReporte.Cells(ultimaFilaReporte, 10)).Value2 = out
    LogAdd "CUPOS", "Sin datos", ruta
    Exit Sub

EH:
    On Error Resume Next
    If Not wb Is Nothing Then wb.Close False
    LogAdd "ERROR", "CargarCuposEnReporte", Err.Number & " - " & Err.Description
End Sub

Private Sub MigrarLogAlReporte(ByVal wbReporte As Workbook)
    Dim wbLog As Workbook, wsSrc As Worksheet, wsDst As Worksheet
    Dim rLastB As Long, rLastA As Long, rLast As Long
    Dim dstStart As Long, rngSrc As Range, rngDst As Range

    ' 1) Origen actual del Log
    Set wbLog = GetLogWorkbookLite
    On Error Resume Next
    Set wsSrc = wbLog.Sheets("Log")
    On Error GoTo 0

    ' 2) Redirigir logs futuros al reporte
    Set gLogBook = wbReporte

    ' 3) Destino = hoja Log en el reporte
    On Error Resume Next
    Set wsDst = gLogBook.Sheets("Log")
    On Error GoTo 0
    If wsDst Is Nothing Then Set wsDst = CrearHojaLog()
    If Not wsDst Is Nothing Then modLogLite.LogRebind wsDst
    If wsSrc Is Nothing Then GoTo CloseScratch ' nada que migrar

    ' 4) Determinar ltima fila real en origen
    rLastB = wsSrc.Cells(wsSrc.Rows.count, 2).End(xlUp).row
    rLastA = wsSrc.Cells(wsSrc.Rows.count, 1).End(xlUp).row
    rLast = Application.Max(rLastB, rLastA)
    If rLast > 1 Then
        Set rngSrc = wsSrc.Range("A2:F" & rLast)
        dstStart = wsDst.Cells(wsDst.Rows.count, 1).End(xlUp).row + 1
        Set rngDst = wsDst.Cells(dstStart, 1).Resize(rngSrc.Rows.count, 6)
        rngDst.Value2 = rngSrc.Value2
    End If

    ' 5) Formato en destino
    FormatearHojaLog wsDst

CleanDelete:
    ' 6) Borrar hoja Log del libro TEMPORAL (no del reporte)
    On Error Resume Next
    Application.DisplayAlerts = False
    wsSrc.Delete
    Application.DisplayAlerts = True
    On Error GoTo 0

CloseScratch:
    ' 7) Si el libro de origen era el scratch oculto, cerrarlo
    On Error Resume Next
    If Not wbLog Is Nothing Then
        If wbLog.IsAddin Then
            Application.DisplayAlerts = False
            wbLog.Close saveChanges:=False
            Application.DisplayAlerts = True
        End If
    End If
End Sub

'=== Helper: construir mapa clave -> ndice de fila del reporte (1..n) ===
Private Function BuildRowByKey(ws As Worksheet, firstRow As Long, lastRow As Long, keyCol As Long) As Object
    Dim d As Object: Set d = CreateObject("Scripting.Dictionary")
    d.CompareMode = vbTextCompare

    Dim n As Long: n = lastRow - firstRow + 1
    If n <= 0 Then Set BuildRowByKey = d: Exit Function

    Dim arr As Variant, i As Long, k As String
    arr = ws.Range(ws.Cells(firstRow, keyCol), ws.Cells(lastRow, keyCol)).Value2

    For i = 1 To n
        k = Trim$(CStr(arr(i, 1)))
        If Len(k) > 0 Then
            If Not d.Exists(k) Then d.Add k, i
        End If
    Next i

    Set BuildRowByKey = d
End Function

Private Function BuildRowByKey_LocSueldos(ws As Worksheet, firstRow As Long, lastRow As Long) As Object
    Dim d As Object: Set d = CreateObject("Scripting.Dictionary")
    d.CompareMode = vbTextCompare

    If ws Is Nothing Then Set BuildRowByKey_LocSueldos = d: Exit Function

    Dim n As Long: n = lastRow - firstRow + 1
    If n <= 0 Then Set BuildRowByKey_LocSueldos = d: Exit Function

    Dim hRep As Object
    Set hRep = HeaderMapCached(ws, 2)
    Dim colPG As Long, colSpg As Long, colCodUE As Long
    colPG = hdr(hRep, "PG")
    colSpg = hdr(hRep, "Spg")
    colCodUE = hdr(hRep, "Cod UE")
    If colPG * colSpg * colCodUE = 0 Then Set BuildRowByKey_LocSueldos = d: Exit Function

    Dim r As Long, key As String
    For r = firstRow To lastRow
        key = LocSueldosKey(ws.Cells(r, colPG).Value2, _
                             ws.Cells(r, colSpg).Value2, _
                             ws.Cells(r, colCodUE).Value2, _
                             "BuildRow")
        If Len(key) > 0 Then
            If Not d.Exists(key) Then d.Add key, r - firstRow + 1
        End If
    Next r

    Set BuildRowByKey_LocSueldos = d
End Function

Private Function NormalizeUE_LocSueldos(ByVal v As Variant) As String
    Dim txt As String
    Dim rE As Object, matches As Object

    If IsError(v) Then Exit Function

    txt = NzS(v)
    If Len(txt) = 0 Then Exit Function

    Set rE = CreateObject("VBScript.RegExp")
    With rE
        .Global = False
        .IgnoreCase = True
        .pattern = "\d{2,4}"
    End With

    If rE.test(txt) Then
        Set matches = rE.Execute(txt)
        NormalizeUE_LocSueldos = matches(0).value
    Else
        NormalizeUE_LocSueldos = vbNullString
    End If
End Function

Private Function LocSueldosKey(pgVal As Variant, _
                               spgVal As Variant, _
                               ueVal As Variant, _
                               Optional ByVal logSource As String = "LocSueldosKey") As String
    Dim pgFallback As Boolean, spgFallback As Boolean
    Dim pgNum As Long, spgNum As Long
    Dim ueKey As String

    If Len(logSource) = 0 Then logSource = "LocSueldosKey"

    If IsError(pgVal) Or IsError(spgVal) Or IsError(ueVal) Then GoTo Fail
    If IsNull(pgVal) Or IsNull(spgVal) Or IsNull(ueVal) Then GoTo Fail

    pgNum = CLngFast(pgVal, 0, pgFallback)
    spgNum = CLngFast(spgVal, 0, spgFallback)
    ueKey = NormalizeUE_LocSueldos(ueVal)

    If pgFallback Or spgFallback Then GoTo Fail
    If pgNum = 0 Or spgNum = 0 Then GoTo Fail
    If Len(ueKey) = 0 Then GoTo Fail

    LocSueldosKey = CStr(pgNum) & "-" & CStr(spgNum) & "-" & ueKey
    Exit Function

Fail:
    LogAdd "LOC_SUELDOS_KEY", "Clave inválida", _
           "Src=" & logSource & _
           " | PG=" & SafeShow(pgVal) & _
           " | SPG=" & SafeShow(spgVal) & _
           " | UE=" & SafeShow(ueVal)
End Function

Private Function BuildRowByKey_Via( _
    ByVal ws As Worksheet, ByVal firstRow As Long, ByVal lastRow As Long) As Object

    Dim d As Object: Set d = CreateObject("Scripting.Dictionary")
    d.CompareMode = vbTextCompare

    Dim n As Long: n = lastRow - firstRow + 1
    If n <= 0 Then Set BuildRowByKey_Via = d: Exit Function

    Dim r As Long, key As String
    Dim raVal As String, ueVal As String, depVal As String
    Dim pgVal As Long, spgVal As Long

    For r = firstRow To lastRow
        raVal = OnlyDigits(NzS(ws.Cells(r, 3).Value2))
        ueVal = NormalizeUE(ws.Cells(r, 6).Value2)
        If Len(ueVal) = 0 Then ueVal = NormalizeUE(ws.Cells(r, 5).Value2)
        depVal = OnlyDigits(NzS(ws.Cells(r, 8).Value2))
        If Len(depVal) = 0 Then depVal = OnlyDigits(NzS(ws.Cells(r, 7).Value2))

        If Len(raVal) > 0 And Len(ueVal) > 0 And Len(depVal) > 0 Then
            pgVal = CLngFast(ws.Cells(r, 1).Value2)
            spgVal = CLngFast(ws.Cells(r, 2).Value2)
            key = CStr(pgVal) & "-" & CStr(spgVal) & "-" & raVal & "-" & ueVal & "-" & depVal
            If Not d.Exists(key) Then d.Add key, r - firstRow + 1
        End If
    Next r

    Set BuildRowByKey_Via = d
End Function

Private Function BuildRowByKeyRecursos(ws As Worksheet, firstRow As Long, lastRow As Long, colRubro As Long, colAux As Long) As Object
    Dim d As Object: Set d = CreateObject("Scripting.Dictionary")
    d.CompareMode = vbTextCompare

    Dim n As Long: n = lastRow - firstRow + 1
    If n <= 0 Then Set BuildRowByKeyRecursos = d: Exit Function

    Dim arrR, arrA, i As Long, k As String
    arrR = ws.Range(ws.Cells(firstRow, colRubro), ws.Cells(lastRow, colRubro)).Value2
    arrA = ws.Range(ws.Cells(firstRow, colAux), ws.Cells(lastRow, colAux)).Value2

    For i = 1 To n
        k = RecursosKey6(arrR(i, 1), arrA(i, 1))
        If Len(k) > 0 Then
            If Not d.Exists(k) Then d.Add k, i
        End If
    Next i

    Set BuildRowByKeyRecursos = d
End Function

Public Sub InitReportContext(Optional ByVal Silent As Boolean = False)
    If Not gBatchMode Then ResetSourceCache
    gSilent = True
    gProcesarInactivas = vbYes
    gDefaultInactivas = vbYes
    gTieneDecisionInactivas = True
    gProcesarInactivasFromPanel = False
End Sub

' ========== OPEN ASIGNADOS ==========
Public Function OpenAsignadosWB() As Workbook
    Dim full As String
    full = ResolveLatestSource("Asignados", "AsignadosGastos", "*.xls*", reportYear())
    Set OpenAsignadosWB = Workbooks.Open(fileName:=full, readOnly:=True, UpdateLinks:=0, AddToMru:=False)
End Function

' ========== OPEN EJECUCIONES ==========
Public Function OpenEjecucionesWB() As Workbook
    Dim full As String
    full = ResolveLatestSource("Ejecuciones", "Ejecuciones", "*.xls*", reportYear())
    Set OpenEjecucionesWB = Workbooks.Open(fileName:=full, readOnly:=True, UpdateLinks:=0, AddToMru:=False)
End Function

'-----------------------------------------
' Sub principal
'-----------------------------------------
Sub GenerarReporteCajasChicas()
    Dim prevCalc As XlCalculation, prevScr As Boolean, prevEv As Boolean
    Dim t0 As Double: t0 = Timer
    Dim prevStatusBar As Variant
    Dim wsValores As Worksheet
    Dim wsReporte As Worksheet
    Dim filaInicioDatos As Long
    Dim ultimaFilaReporte As Long
    Dim fechaReporte As Date
    Dim fechaCompromisos As Date

    InitReportContext True
    Integridad_IniciarReporte "Cajas Chicas"
    Dim wbAsig As Workbook, wbEjec As Workbook
    Set wbAsig = OpenAsignadosWB()
    Set wbEjec = OpenEjecucionesWB()

    ' Cupos (especfico de Cajas Chicas)
    Dim rutaCuposCajas As String
    rutaCuposCajas = RutaAlias("Cupo_CajasChicas")

    prevCalc = Application.Calculation
    prevScr = Application.ScreenUpdating
    prevEv = Application.EnableEvents
    prevStatusBar = Application.StatusBar

    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual

    Set gLogBook = Nothing
    LogInitLegacy
    LogAdd "INICIO", "GenerarReporteCajasChicas"

    On Error GoTo EH

    ClearHeaderMapCache
    If Not gSilent Then gTieneDecisionInactivas = False
    If gSilent Then
        gProcesarInactivas = gDefaultInactivas
        gTieneDecisionInactivas = True
    End If

    ' PASO 0 (opcional): deja constancia del usuario antes del PASO 1
    LogPasoStart "PASO 0", "Inicio | Usuario=" & Environ$("Username")
    LogPasoEnd "PASO 0", "OK"

    ' PASO 1:
    LogPasoStart "PASO 1", "Preparar datos base | Usuario=" & Environ$("Username")
    Paso1_PrepararDatosBase wsValores
    If wsValores Is Nothing Then GoTo FIN
    LogPasoEnd "PASO 1", "Datos base OK"

    ' PASO 2:
    LogPasoStart "PASO 2", "Crear reporte"
    Dim rowByKey As Object
    Paso2_CrearReporte wsValores, wsReporte, filaInicioDatos, ultimaFilaReporte, rowByKey
    If wsReporte Is Nothing Then GoTo FIN
    LogPasoEnd "PASO 2", "Filas=" & (ultimaFilaReporte - filaInicioDatos + 1)

    ' PASO 3:
    LogPasoStart "PASO 3", "Ejecuciones"
    ProcesarEjecucionesPorMes_SinPivot wsReporte, filaInicioDatos, ultimaFilaReporte, fechaReporte, rowByKey
    LogPasoEnd "PASO 3", "Fecha=" & Format(fechaReporte, "dd/mm/yyyy")

    ' PASO 4:
    LogPasoStart "PASO 4", "Compromisos"
    Dim compromisosArr As Variant
    ProcesarCompromisosAcumulado_SinPivot wsReporte, filaInicioDatos, ultimaFilaReporte, fechaCompromisos, rowByKey, compromisosArr
    LogPasoEnd "PASO 4", "Fecha=" & Format(fechaCompromisos, "dd/mm/yyyy")

    ' PASO 5:
    LogPasoStart "PASO 5", "Resumen y guardado"
    Paso5_ResumenYGuardar wsReporte, filaInicioDatos, ultimaFilaReporte, fechaReporte, compromisosArr
    LogPasoEnd "PASO 5", "OK"

FIN:
    On Error Resume Next

    If Not wbAsig Is Nothing Then wbAsig.Close saveChanges:=False

    If Not wbEjec Is Nothing Then wbEjec.Close saveChanges:=False

    On Error GoTo 0

    Application.Calculation = prevCalc
    Application.EnableEvents = prevEv
    Application.ScreenUpdating = prevScr

    ' --- Feedback opcional (un instante) ---
    On Error Resume Next
    Application.StatusBar = "Reporte listo en " & Format(Timer - t0, "0.0") & " s."
    DoEvents ' para que el mensaje alcance a verse
    ' --- Restaurar StatusBar siempre ---
    Application.StatusBar = prevStatusBar
    On Error GoTo 0

    LogAdd "FIN", "OK", "Duracin=" & DuracionTexto(Timer - t0)

    Exit Sub
EH:
    MsgBox "Error en GenerarReporteCajasChicas (" & Err.Number & "): " & Err.Description, vbExclamation
    LogAdd "ERROR", "GenerarReporteCajasChicas", "N=" & Err.Number & " - " & Err.Description
    Resume FIN
End Sub

'-----------------------------------------
' PASO 1  Preparar datos base y devolver wsValores (SIN PIVOT)
'-----------------------------------------
Private Sub Paso1_PrepararDatosBase(ByRef wsValores As Worksheet)
    Dim wsSrc As Worksheet
    Set wsValores = Nothing

    ' 1) Abrir ltimo archivo de Asignados\Gastos
    Set wsSrc = AbrirUltimoAsignado()
    If wsSrc Is Nothing Then Exit Sub

    ' 2) Crear UE2 (normaliza a 4 dgitos)
    CrearColumnaUE wsSrc

    ' 3) Crear Dep2 (normaliza a 4 dgitos)
    CrearColumnaDep wsSrc

    ' 4) Construir hoja de valores sin Pivot (Rubro, UE2, Dep2, Obra, Concatenar, Suma de Asignado, Suma de Afectado)
    Set wsValores = CrearValoresCCH_SinPivot(wsSrc)
End Sub

'-----------------------------------------
' PASO 2  Crear nuevo workbook para reporte
'-----------------------------------------
Private Sub Paso2_CrearReporte(wsValores As Worksheet, _
                               ByRef wsReporte As Worksheet, _
                               ByRef filaInicioDatos As Long, _
                               ByRef ultimaFilaReporte As Long, _
                               ByRef rowByKey As Object)
    CrearReporteCajasChicas wsValores, wsReporte, filaInicioDatos, ultimaFilaReporte, rowByKey
End Sub

'-----------------------------------------
' PASO 5  Resumen + Guardar
'-----------------------------------------
Private Sub Paso5_ResumenYGuardar(wsReporte As Worksheet, _
                                  ByVal filaInicioDatos As Long, _
                                  ByVal ultimaFilaReporte As Long, _
                                  ByVal fechaReporte As Date, _
                                  ByRef compromisosArr As Variant)
    AgregarCuadroResumenEjecucion wsReporte, filaInicioDatos, ultimaFilaReporte, fechaReporte
    GuardarReporte wsReporte, fechaReporte
End Sub

'-----------------------------------------
' Helper: preguntar por lneas inactivas
'-----------------------------------------
Private Function PreguntarInactivas() As VbMsgBoxResult
    PreguntarInactivas = vbYes
End Function

Private Function ReporteForzaExcluirInactivas(ByVal reportId As String) As Boolean
    ReporteForzaExcluirInactivas = False
End Function

Private Function ResolverProcesarInactivas(ByVal reportId As String) As VbMsgBoxResult
    gProcesarInactivas = vbYes
    gDefaultInactivas = vbYes
    gTieneDecisionInactivas = True
    ResolverProcesarInactivas = vbYes
End Function

'-----------------------------------------
' 1) Abrir ltimo archivo de Asignados\Gastos
'-----------------------------------------
Private Function AbrirUltimoAsignado() As Worksheet
    Dim carpeta As String, ultPath As String
    Dim wb As Workbook

    carpeta = PathAsignadosGastos()
    LogAdd "Fuentes", "Asignados - carpeta", carpeta
    ultPath = ResolveLatestSource("Asignados", "AsignadosGastos", "*.xls*", reportYear())

    If Len(ultPath) = 0 Then
        LogAdd "Fuentes", "Asignados - archivo", "(no encontrado)"
        MsgBox "No se encontr archivo en: " & carpeta, vbExclamation
        Exit Function
    End If

    LogAdd "Fuentes", "Asignados - archivo", ultPath

    If InStr(1, LCase$(ultPath), "\asignados\gastos\") = 0 Then
        LogAdd "ERROR", "Fuentes", "LOC Sueldos requiere Asignados\Gastos — llegó: " & ultPath
        Err.Raise vbObjectError + 533, "AbrirUltimoAsignado", _
                  "LOC Sueldos requiere Asignados\Gastos — llegó: " & ultPath
    End If

    Set wb = AbrirLigero(ultPath, True)
    Set AbrirUltimoAsignado = wb.Sheets(1)
End Function

Private Function AbrirUltimoAsignadoRecursos() As Worksheet
    Dim carpeta As String, ultPath As String
    Dim wb As Workbook

    carpeta = PathAsignadosRecursos()
    mRecursosUltCarpeta = carpeta
    mRecursosUltArchivo = ""
    mRecursosUltMotivo = ""

    LogAdd "Fuentes", "Asignados - carpeta", carpeta

    ultPath = UltimoExcelPorCreacion(carpeta, 0#)

    If Len(ultPath) = 0 Then
        LogAdd "Fuentes", "Asignados - archivo", "(no encontrado)"
        If Len(mRecursosUltMotivo) = 0 Then mRecursosUltMotivo = "No se encontr Asignados en: " & carpeta
        MsgBox "No se encontr archivo en: " & carpeta, vbExclamation
        Exit Function
    End If

    LogAdd "Fuentes", "Asignados - archivo", ultPath
    mRecursosUltArchivo = ultPath

    Set wb = AbrirLigero(ultPath, True)
    Set AbrirUltimoAsignadoRecursos = wb.Sheets(1)
End Function

'-----------------------------------------
' 2) Crear UE2
'-----------------------------------------
Sub CrearColumnaUE(ByVal ws As Worksheet)
    Dim colUE As Long, colUE2 As Long, UltFila As Long

    colUE = 0
    On Error Resume Next
    colUE = ws.Rows(1).find(What:="UE", LookIn:=xlValues, LookAt:=xlWhole).Column
    On Error GoTo 0
    If colUE = 0 Then Exit Sub

    UltFila = ws.Cells(ws.Rows.count, colUE).End(xlUp).row

    ' Si ya existe "UE2" la reutilizamos; si no, insertamos al lado
    On Error Resume Next
    colUE2 = ws.Rows(1).find(What:="UE2", LookIn:=xlValues, LookAt:=xlWhole).Column
    On Error GoTo 0
    If colUE2 = 0 Then
        ws.Columns(colUE + 1).Insert Shift:=xlToRight
        colUE2 = colUE + 1
        ws.Cells(1, colUE2).Value2 = "UE2"
        ClearHeaderMapCache
    End If

    Call VectorizarDigitos4(ws, colUE, colUE2)
End Sub

'-----------------------------------------
' 3) Crear Dep2
'-----------------------------------------
Sub CrearColumnaDep(ByVal ws As Worksheet)
    Dim colDep As Long, colDep2 As Long, UltFila As Long

    colDep = 0
    On Error Resume Next
    colDep = ws.Rows(1).find(What:="Dep", LookIn:=xlValues, LookAt:=xlWhole).Column
    On Error GoTo 0
    If colDep = 0 Then Exit Sub

    UltFila = ws.Cells(ws.Rows.count, colDep).End(xlUp).row

    ' Si ya existe "Dep2" la reutilizamos; si no, insertamos al lado
    On Error Resume Next
    colDep2 = ws.Rows(1).find(What:="Dep2", LookIn:=xlValues, LookAt:=xlWhole).Column
    On Error GoTo 0
    If colDep2 = 0 Then
        ws.Columns(colDep + 1).Insert Shift:=xlToRight
        colDep2 = colDep + 1
        ws.Cells(1, colDep2).Value2 = "Dep2"
        ClearHeaderMapCache
    End If

    Call VectorizarDigitos4(ws, colDep, colDep2)
End Sub

'------------------------------------------------------------------------------
' Paso 2: Crear nuevo workbook para reporte (devuelve wsReporte y rangos)
'------------------------------------------------------------------------------
Sub CrearReporteCajasChicas(wsValores As Worksheet, _
                            ByRef wsReporte As Worksheet, _
                            ByRef filaInicioDatos As Long, _
                            ByRef ultimaFilaReporte As Long, _
                            ByRef rowKeyMap As Object)

    ' === Declaraciones nicas y al inicio ===
    Dim wbReporte As Workbook, wbOrigen As Workbook
    Dim i As Long, cCol As Long
    Dim ultimaFila As Long, ultimaColHdr As Long
    Dim filaEncabezadosValores As Long, filaTotales As Long
    Dim wsSheet1 As Worksheet

    Dim dictUE As Object, dictDep As Object
    Dim colUE2_src As Long, colUE_src As Long
    Dim colDep2_src As Long, colDep_src As Long

    Dim idxRubro As Long, idxUE2 As Long, idxDep2 As Long, idxObra As Long
    Dim idxAsig As Long, idxAfec As Long

    Dim hVals As Object, hS1 As Object, hRep As Object
    Dim lastRowUE As Long, lastRowDep As Long
    Dim aUE2S As Variant, aUES As Variant
    Dim aDep2S As Variant, aDepS As Variant
    Dim iRowS As Long, kMap As String, vMap As String

    Dim n As Long
    Dim aR As Variant, aUE2 As Variant, aDep2 As Variant, aObra As Variant
    Dim aAs As Variant, aAf As Variant
    Dim out() As Variant, iRow As Long, kKey As String, t As Variant
    Dim keyMap As Object

    Dim wbCupos As Workbook, wsCupos As Worksheet
    Dim rutaCupos As String
    Dim dictCupo As Object
    Dim ultimaFilaCupos As Long
    Dim arrClave As Variant, arrCupo As Variant
    Dim kCupo As String

    Dim ultimaColColor As Long

    ' === Crear libro/hoja de reporte ===
    ' Crea un libro con 1 sola hoja sin cambiar el setting del usuario
    Set wbReporte = Application.Workbooks.Add(xlWBATWorksheet)
    Set wsReporte = wbReporte.Sheets(1)

    ' (Opcional) sanity check: si por alguna razn viniera con ms de 1 hoja, borramos extras
    If wbReporte.Sheets.count > 1 Then
        Application.DisplayAlerts = False
        Do While wbReporte.Sheets.count > 1
            wbReporte.Sheets(wbReporte.Sheets.count).Delete
        Loop
        Application.DisplayAlerts = True
    End If

    wsReporte.name = "CajasChicasReporte"

    Dim encabezadosArr
    encabezadosArr = Array("PG", "Spg", "Rubro", "UE", "Cod UE", "Dep", "Cod Dep", "Obra", _
                           "Asignado", "Cupo", "Ene", "Feb", "Mar", "Abr", _
                           "May", "Jun", "Jul", "Ago", "Set", "Oct", "Nov", "Dic", "Acumulado", _
                           "Afectado", "Comp. no liq.", "Saldo", "% Ejec")

    For i = LBound(encabezadosArr) To UBound(encabezadosArr)
        wsReporte.Cells(2, i + 1).Value2 = encabezadosArr(i)
    Next i
    ultimaColHdr = UBound(encabezadosArr) + 1

    wsReporte.Range(wsReporte.Cells(1, 1), wsReporte.Cells(1, 4)).Merge
    With wsReporte.Cells(1, 1)
        .Value2 = "Fecha de reporte: (se definir en Paso 7)"
        .Font.Bold = True
        .Font.Size = 11
        .HorizontalAlignment = xlLeft
        .VerticalAlignment = xlCenter
    End With

    With wsReporte.Range(wsReporte.Cells(2, 1), wsReporte.Cells(2, ultimaColHdr))
        .Font.Bold = True
        .Font.name = "Calibri"
        .Font.Size = 11
        .Interior.Color = RGB(184, 204, 228)
        .Font.Color = RGB(0, 0, 0)
        .HorizontalAlignment = xlLeft
        .VerticalAlignment = xlCenter
        .Borders.Weight = xlThin
    End With

    wsReporte.Range(wsReporte.Cells(2, 11), wsReporte.Cells(2, 22)).HorizontalAlignment = xlCenter

    With wsReporte.Range(wsReporte.Cells(1, 11), wsReporte.Cells(1, 22))
        .Merge
        .Value2 = "EJECUCIONES"
        .Font.Bold = True
        .Font.name = "Calibri"
        .Font.Size = 11
        .Font.Color = RGB(0, 0, 0)
        .Interior.Color = RGB(200, 200, 200)
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
        .Borders.Weight = xlThin
    End With

    filaInicioDatos = 3
    filaEncabezadosValores = 1

    ' === Mapear encabezados de wsValores en una sola pasada ===
    Set hVals = HeaderMapCached(wsValores, filaEncabezadosValores)
    idxRubro = hdr(hVals, "Rubro")
    idxUE2 = hdr(hVals, "UE2")
    idxDep2 = hdr(hVals, "Dep2")
    idxObra = hdr(hVals, "Obra")
    idxAsig = hdr(hVals, "Suma de Asignado")
    idxAfec = hdr(hVals, "Suma de Afectado")

    If idxRubro * idxUE2 * idxDep2 * idxObra * idxAsig = 0 Then
        MsgBox "Faltan columnas clave en 'PivotValoresCCH' (Rubro/UE2/Dep2/Obra/Asignado).", vbCritical
        Exit Sub
    End If
    If idxAfec = 0 Then
        MsgBox "No se encontr la columna 'Suma de Afectado' en PivotValoresCCH.", vbCritical
        Exit Sub
    End If

    ultimaFila = wsValores.Cells(wsValores.Rows.count, idxRubro).End(xlUp).row

    On Error Resume Next
    Set wsSheet1 = wsValores.parent.Sheets("Sheet1")
    On Error GoTo 0

    Set dictUE = CreateObject("Scripting.Dictionary")
    Set dictDep = CreateObject("Scripting.Dictionary")
    dictUE.CompareMode = vbTextCompare
    dictDep.CompareMode = vbTextCompare

    If Not wsSheet1 Is Nothing Then
    ' === Mapeos UE/Dep desde Sheet1 (arrays) ===
        Set hS1 = HeaderMapCached(wsSheet1, 1)

        colUE2_src = hdr(hS1, "UE2")
        colUE_src = hdr(hS1, "UE")
        If colUE2_src > 0 And colUE_src > 0 Then
            lastRowUE = wsSheet1.Cells(wsSheet1.Rows.count, colUE2_src).End(xlUp).row
            If lastRowUE >= 2 Then
                aUE2S = wsSheet1.Range(wsSheet1.Cells(2, colUE2_src), wsSheet1.Cells(lastRowUE, colUE2_src)).Value2
                aUES = wsSheet1.Range(wsSheet1.Cells(2, colUE_src), wsSheet1.Cells(lastRowUE, colUE_src)).Value2
                For iRowS = 1 To UBound(aUE2S, 1)
                    kMap = Trim$(CStr(aUE2S(iRowS, 1)))
                    If Len(kMap) > 0 Then
                        vMap = Trim$(CStr(aUES(iRowS, 1)))
                        If Not dictUE.Exists(kMap) Then dictUE.Add kMap, vMap
                    End If
                Next iRowS
            End If
        End If

        colDep2_src = hdr(hS1, "Dep2")
        colDep_src = hdr(hS1, "Dep")
        If colDep2_src > 0 And colDep_src > 0 Then
            lastRowDep = wsSheet1.Cells(wsSheet1.Rows.count, colDep2_src).End(xlUp).row
            If lastRowDep >= 2 Then
                aDep2S = wsSheet1.Range(wsSheet1.Cells(2, colDep2_src), wsSheet1.Cells(lastRowDep, colDep2_src)).Value2
                aDepS = wsSheet1.Range(wsSheet1.Cells(2, colDep_src), wsSheet1.Cells(lastRowDep, colDep_src)).Value2
                For iRowS = 1 To UBound(aDep2S, 1)
                    kMap = Trim$(CStr(aDep2S(iRowS, 1)))
                    If Len(kMap) > 0 Then
                        vMap = Trim$(CStr(aDepS(iRowS, 1)))
                        If Not dictDep.Exists(kMap) Then dictDep.Add kMap, vMap
                    End If
                Next iRowS
            End If
        End If
    End If

    ' === Vectorizar traspaso a wsReporte ===
    n = ultimaFila - filaEncabezadosValores
    Set keyMap = CreateObject("Scripting.Dictionary")
    keyMap.CompareMode = vbTextCompare

    If n > 0 Then
        aR = wsValores.Range(wsValores.Cells(filaEncabezadosValores + 1, idxRubro), wsValores.Cells(ultimaFila, idxRubro)).Value2
        aUE2 = wsValores.Range(wsValores.Cells(filaEncabezadosValores + 1, idxUE2), wsValores.Cells(ultimaFila, idxUE2)).Value2
        aDep2 = wsValores.Range(wsValores.Cells(filaEncabezadosValores + 1, idxDep2), wsValores.Cells(ultimaFila, idxDep2)).Value2
        aObra = wsValores.Range(wsValores.Cells(filaEncabezadosValores + 1, idxObra), wsValores.Cells(ultimaFila, idxObra)).Value2
        aAs = wsValores.Range(wsValores.Cells(filaEncabezadosValores + 1, idxAsig), wsValores.Cells(ultimaFila, idxAsig)).Value2
        aAf = wsValores.Range(wsValores.Cells(filaEncabezadosValores + 1, idxAfec), wsValores.Cells(ultimaFila, idxAfec)).Value2
        ReDim out(1 To n, 1 To 27) ' columnas visibles del reporte

        For iRow = 1 To n
            kKey = Trim$(CStr(aR(iRow, 1)))
            If Len(kKey) > 0 Then
                Dim codUE As String, codDep As String
                codUE = Digitos4(aUE2(iRow, 1))
                codDep = Digitos4(aDep2(iRow, 1))
                kKey = kKey & "-" & codUE & "-" & codDep & "-" & Trim$(CStr(aObra(iRow, 1)))

                If Len(kKey) > 0 Then
                    ' Constantes de filtro
                    out(iRow, 1) = K_PG
                    out(iRow, 2) = K_SPG
                    ' Datos base
                    out(iRow, 3) = aR(iRow, 1)       ' Rubro
                    out(iRow, 4) = codUE            ' UE (texto por defecto)
                    out(iRow, 5) = codUE            ' Cod UE
                    out(iRow, 6) = codDep           ' Dep (texto por defecto)
                    out(iRow, 7) = codDep           ' Cod Dep
                    out(iRow, 8) = aObra(iRow, 1)   ' Obra
                    ' Importes con centavos; el formato visual puede seguir sin decimales.
                    out(iRow, 9) = CDblFast(aAs(iRow, 1))   ' Asignado
                    If idxAfec > 0 Then
                        out(iRow, 24) = CDblFast(aAf(iRow, 1))  ' Afectado
                    Else
                        out(iRow, 24) = 0
                    End If

                    ' Mapas UE/Dep (si existe Sheet1 y el diccionario tiene el key)
                    If Not wsSheet1 Is Nothing Then
                        t = Trim$(CStr(aUE2(iRow, 1)))
                        If dictUE.Exists(t) Then out(iRow, 4) = dictUE(t)
                        t = Trim$(CStr(aDep2(iRow, 1)))
                        If dictDep.Exists(t) Then out(iRow, 6) = dictDep(t)
                    End If

                    If Not keyMap.Exists(kKey) Then keyMap.Add kKey, iRow
                End If
            End If
            ' Si kKey est vaco, dejamos la fila en blanco
        Next iRow

        ' Escritura por bloque
        wsReporte.Cells(filaInicioDatos, 1).Resize(n, 27).Value2 = out
    End If

    Set rowKeyMap = keyMap

    Set wbOrigen = wsValores.parent
    wbOrigen.Close saveChanges:=False

    ultimaFilaReporte = filaInicioDatos + ultimaFila - filaEncabezadosValores - 1

    ' === Carga de Cupos (vectorizado) ===
    Call CargarCuposEnReporte(wsReporte, filaInicioDatos, ultimaFilaReporte)

    ' === Formato / estilo (incluye zebra) ===
    Dim hayDatos As Boolean
    Dim cuposClaves As Long
    hayDatos = (ultimaFilaReporte >= filaInicioDatos)

    With wsReporte
        ' NumberFormats en un solo bloque
        With .Range("I:J,K:V,W:Z")
            .NumberFormat = "#,##0"
        End With
        .Columns("AA:AA").NumberFormat = "0.00%"

        If hayDatos Then
            Set hRep = HeaderMapCached(wsReporte, 2)
            ultimaColColor = hdr(hRep, "% Ejec")
            If ultimaColColor < 1 Then ultimaColColor = 27

            ' Fuente + Alineacin derecha en un solo paso para el bloque de datos
            With .Range(.Cells(filaInicioDatos, 1), .Cells(ultimaFilaReporte, ultimaColColor))
                .Font.name = "Calibri"
                .Font.Size = 10
            End With
            .Range(.Cells(filaInicioDatos, 9), .Cells(ultimaFilaReporte, ultimaColColor)).HorizontalAlignment = xlRight

            ' Zebra
            AplicarZebra wsReporte, filaInicioDatos, ultimaFilaReporte, ultimaColColor

            ' Bordes del bloque (incluye encabezados fila 2 y fila datos)
            With .Range(.Cells(filaInicioDatos - 1, 1), .Cells(ultimaFilaReporte, ultimaColColor))
                With .Borders
                    .item(xlEdgeLeft).Weight = xlThin
                    .item(xlEdgeTop).Weight = xlThin
                    .item(xlEdgeBottom).Weight = xlThin
                    .item(xlEdgeRight).Weight = xlThin
                    .item(xlInsideVertical).Weight = xlThin
                    .item(xlInsideHorizontal).Weight = xlThin
                End With
            End With

            ' Freezepanes sin Activate/ActiveWindow (ms directo y estable)
            On Error Resume Next
            .parent.Windows(1).FreezePanes = False
            .parent.Windows(1).SplitRow = Application.Max(0, filaInicioDatos - 1)
            .parent.Windows(1).SplitColumn = 0
            .parent.Windows(1).FreezePanes = True
            On Error GoTo 0
        End If
    End With

    ' === Columnas derivadas: se calcularn luego con RecalcularDerivadosReporte (sin frmulas) ===
    If ultimaFilaReporte >= filaInicioDatos Then
        With wsReporte
            .Columns("W:Z").NumberFormat = "#,##0"
            .Columns("AA:AA").NumberFormat = "0.00%"
        End With
    End If

    ' === Totales ===
    filaTotales = ultimaFilaReporte + 1
    wsReporte.Cells(filaTotales, 8).Value2 = "TOTAL"

    ' Guardar la fila de totales como nombre de hoja (para no hacer Find luego)
    On Error Resume Next
    ' Borra nombre previo si existe
    wsReporte.names("FilaTotales").Delete
    On Error GoTo 0
    ' Crea nombre "FilaTotales" apuntando a la celda de la fila TOTAL, col A (por ejemplo)
    wsReporte.names.Add name:="FilaTotales", RefersTo:=wsReporte.Cells(filaTotales, 1)

    wsReporte.Cells(filaTotales, 9).formula = "=SUM(I" & filaInicioDatos & ":I" & ultimaFilaReporte & ")"
    wsReporte.Cells(filaTotales, 10).formula = "=SUM(J" & filaInicioDatos & ":J" & ultimaFilaReporte & ")"

    For cCol = 11 To 22
        wsReporte.Cells(filaTotales, cCol).formula = "=SUM(" & _
            wsReporte.Cells(filaInicioDatos, cCol).Address(False, False) & ":" & _
            wsReporte.Cells(ultimaFilaReporte, cCol).Address(False, False) & ")"
    Next cCol

    wsReporte.Cells(filaTotales, 23).formula = "=SUM(W" & filaInicioDatos & ":W" & ultimaFilaReporte & ")"
    wsReporte.Cells(filaTotales, 24).formula = "=SUM(X" & filaInicioDatos & ":X" & ultimaFilaReporte & ")"
    wsReporte.Cells(filaTotales, 25).formula = "=SUM(Y" & filaInicioDatos & ":Y" & ultimaFilaReporte & ")"
    wsReporte.Cells(filaTotales, 26).formula = "=SUM(Z" & filaInicioDatos & ":Z" & ultimaFilaReporte & ")"

    ' >>> NUEVO: calcular la fila de totales (I..AD) de inmediato
    wsReporte.Range(wsReporte.Cells(filaTotales, 9), _
                    wsReporte.Cells(filaTotales, 27)).Calculate

    ' AA (27) = W / J   (en la FILA DE TOTALES)
    wsReporte.Cells(filaTotales, 27).formulaR1C1 = "=IFERROR(RC[-4]/RC[-17],0)"

    ' Formato y clculo inmediato
    wsReporte.Range(wsReporte.Cells(filaTotales, 27), wsReporte.Cells(filaTotales, 27)).NumberFormat = "0.00%"
    wsReporte.Range(wsReporte.Cells(filaTotales, 27), wsReporte.Cells(filaTotales, 27)).Calculate

    With wsReporte.Range(wsReporte.Cells(filaTotales, 1), wsReporte.Cells(filaTotales, 27))
        .Font.name = "Calibri"
        .Font.Size = 10
        .Font.Bold = True
    End With

    ' -- Autoajuste simple de PG (A) ignorando el merge de la fila 1
    Dim rFitA As Long
    rFitA = wsReporte.Cells(wsReporte.Rows.count, 1).End(xlUp).row
    wsReporte.Range(wsReporte.Cells(2, 1), wsReporte.Cells(rFitA, 1)).Columns.AutoFit
    ' ancho mnimo por si el encabezado es ms largo
    wsReporte.Columns(1).ColumnWidth = Application.Max(wsReporte.Columns(1).ColumnWidth, Len(wsReporte.Cells(2, 1).Value2) + 2)

    MigrarLogAlReporte wsReporte.parent

    On Error Resume Next
    FormatearHojaLog Nothing   ' asegura freeze en la hoja Log del reporte
    On Error GoTo 0


    ' Al final de CrearReporteCajasChicas, tras MigrarLogAlReporte:
    On Error Resume Next
    wsReporte.Activate
    On Error GoTo 0

End Sub

Private Function BuildRowByKey_Cajas(ws As Worksheet, firstRow As Long, lastRow As Long) As Object
    Dim d As Object: Set d = CreateObject("Scripting.Dictionary")
    d.CompareMode = vbTextCompare

    Dim n As Long: n = lastRow - firstRow + 1
    If n <= 0 Then Set BuildRowByKey_Cajas = d: Exit Function

    Dim rubros As Variant, ueCod As Variant, depCod As Variant, obras As Variant
    rubros = ws.Range(ws.Cells(firstRow, 3), ws.Cells(lastRow, 3)).Value2
    ueCod = ws.Range(ws.Cells(firstRow, 5), ws.Cells(lastRow, 5)).Value2
    depCod = ws.Range(ws.Cells(firstRow, 7), ws.Cells(lastRow, 7)).Value2
    obras = ws.Range(ws.Cells(firstRow, 8), ws.Cells(lastRow, 8)).Value2

    Dim i As Long, key As String, rVal As String, uVal As String, dVal As String, oVal As String
    For i = 1 To n
        rVal = Trim$(CStr(rubros(i, 1)))
        uVal = Digitos4(ueCod(i, 1))
        dVal = Digitos4(depCod(i, 1))
        oVal = Trim$(CStr(obras(i, 1)))
        If Len(rVal) > 0 And Len(uVal) > 0 And Len(dVal) > 0 And Len(oVal) > 0 Then
            key = rVal & "-" & uVal & "-" & dVal & "-" & oVal
            If Not d.Exists(key) Then d.Add key, i
        End If
    Next i

    Set BuildRowByKey_Cajas = d
End Function

Private Function MesAIndice(ByVal hdr As String) As Long
    Dim nombres As Variant
    Dim k As Long, v As String
    v = Trim$(hdr)
    MesAIndice = 0
    If Len(v) = 0 Then Exit Function
    If IsNumeric(v) Then
        k = CLng(v)
        If k >= 1 And k <= 12 Then MesAIndice = k: Exit Function
    End If
    nombres = Array("Ene", "Feb", "Mar", "Abr", "May", "Jun", "Jul", "Ago", "Set", "Oct", "Nov", "Dic")
    For k = 1 To 12
        If StrComp(v, nombres(k - 1), vbTextCompare) = 0 Then
            MesAIndice = k
            Exit Function
        End If
    Next k
End Function

'------------------------------------------------------------------------------
' Paso 3: Procesar ejecuciones por mes SIN columna "Mes"
'   - Deriva el mes desde "Fecha Valor" una sola vez (array + cach)
'   - Acumula importes por (Rubro-UE2-Dep2-Obra) a columnas L..W (Ene..Dic)
'------------------------------------------------------------------------------
Sub ProcesarEjecucionesPorMes_SinPivot( _
    wsReporte As Worksheet, _
    filaInicioDatos As Long, _
    ultimaFilaReporte As Long, _
    ByRef fechaReporte As Date, _
    Optional ByVal pRowByKey As Object = Nothing)

    Dim carpetaEjec As String, ultPath As String
    Dim wb As Workbook, ws As Worksheet, rng As Range
    Dim h As Object
    Dim nRows As Long, r As Long
    Dim cPG As Long, cSpg As Long, cRubro As Long, cUE As Long, cDep As Long, cObra As Long
    Dim cFecha As Long, cImporte As Long, cEstado As Long
    Dim relPG As Long, relSpg As Long, relRubro As Long, relUE As Long, relDep As Long, relObra As Long
    Dim relFecha As Long, relImporte As Long, relEstado As Long

    Dim ArrPG As Variant, ArrSPG As Variant, ArrRubro As Variant, ArrUE As Variant, arrDep As Variant, ArrObra As Variant
    Dim ArrFecha As Variant, ArrImporte As Variant, ArrEstado As Variant
    Dim ArrMesDerived As Variant

    Dim inact As VbMsgBoxResult
    Dim vPG As Variant, vSPG As Variant, vRUB As String, vUE As String, vDEP As String, vOBR As String
    Dim vImp As Double, vMes As Long, fv As Variant, k As String

    ' === Validaciones bsicas ===
    If wsReporte Is Nothing Then Err.Raise 9001, , "wsReporte Nothing"
    If filaInicioDatos <= 0 Or ultimaFilaReporte < filaInicioDatos Then Err.Raise 9002, , "Rango inv" & ChrW(225) & "lido"

    ' === Mapa clave -> ndice de fila del reporte (1..n) ===
    Dim n As Long: n = ultimaFilaReporte - filaInicioDatos + 1
    If n <= 0 Then Exit Sub

    Dim rowByKey As Object
    If pRowByKey Is Nothing Then
        Set rowByKey = BuildRowByKey_Cajas(wsReporte, filaInicioDatos, ultimaFilaReporte)
    Else
        Set rowByKey = pRowByKey
    End If

    ' Matriz de salida L..W (12 columnas), inicializada en 0
    Dim outArr() As Double
    ReDim outArr(1 To n, 1 To 12)

    ' === Abrir y mapear ejecuciones ===
    carpetaEjec = PathEjecuciones()
    ultPath = UltimoExcelPorCreacion(carpetaEjec)
    If Len(ultPath) = 0 Then Err.Raise 9003, , "No hay archivo en " & carpetaEjec

    fechaReporte = FileCreationDate(ultPath)
    Set wb = AbrirLigero(ultPath, True)
    Set ws = wb.Sheets(1)

    If Not gTieneDecisionInactivas Then
        gProcesarInactivas = PreguntarInactivas()
        gTieneDecisionInactivas = True
    End If
    inact = gProcesarInactivas

    Set rng = RangoDatosTight(ws, 1, 1)
    If rng Is Nothing Then wb.Close False: Err.Raise 9004, , "Sin datos"

    Set h = HeaderMapCached(ws, 1)

    ' --- Encabezados con acentos + fallbacks ---
    cPG = FirstHdr(h, Array("PG Código numérico", "PG CODIGO NUMERICO", "PG CÓDIGO NUMÉRICO"))
    cSpg = FirstHdr(h, Array("Spg Código numérico", "SPG CODIGO NUMERICO", "SPG CÓDIGO NUMÉRICO"))
    cRubro = FirstHdr(h, Array("Rubro Código numérico", "RUBRO CODIGO NUMERICO", "RUBRO CÓDIGO NUMÉRICO"))
    cUE = FirstHdr(h, Array("UE Código numérico", "UE CODIGO NUMERICO", "UE CÓDIGO NUMÉRICO"))
    cDep = FirstHdr(h, Array("Dep Código numérico", "DEP CODIGO NUMERICO", "DEP CÓDIGO NUMÉRICO"))
    cObra = FirstHdr(h, Array("Obra Código numérico", "OBRA CODIGO NUMERICO", "OBRA CÓDIGO NUMÉRICO"))
    cFecha = FirstHdr(h, Array("Fecha valor", "FECHA VALOR", "FECHA DE VALOR", "FECHA"))
    cImporte = FirstHdr(h, Array("Importe moneda nacional", "IMPORTE MONEDA NACIONAL", "IMPORTE", "MONTO"))
    cEstado = FirstHdr(h, Array("Estado", "ESTADO"))

    If cPG * cSpg * cRubro * cUE * cDep * cObra * cFecha * cImporte = 0 Then
        wb.Close False
        Err.Raise 9005, , "Faltan columnas clave (Ejecuciones)."
    End If
    Integridad_MarcarFuente "Ejecuciones"

    ' ndices relativos
    relPG = cPG - rng.Column + 1
    relSpg = cSpg - rng.Column + 1
    relRubro = cRubro - rng.Column + 1
    relUE = cUE - rng.Column + 1
    relDep = cDep - rng.Column + 1
    relObra = cObra - rng.Column + 1
    relFecha = cFecha - rng.Column + 1
    relImporte = cImporte - rng.Column + 1
    If cEstado > 0 Then relEstado = cEstado - rng.Column + 1

    ' Arrays fuente
    Dim topRow As Long, botRow As Long
    topRow = rng.row
    botRow = rng.row + rng.Rows.count - 1

    ArrPG = ws.Range(ws.Cells(topRow, cPG), ws.Cells(botRow, cPG)).Value2
    ArrSPG = ws.Range(ws.Cells(topRow, cSpg), ws.Cells(botRow, cSpg)).Value2
    ArrRubro = ws.Range(ws.Cells(topRow, cRubro), ws.Cells(botRow, cRubro)).Value2
    ArrUE = ws.Range(ws.Cells(topRow, cUE), ws.Cells(botRow, cUE)).Value2
    arrDep = ws.Range(ws.Cells(topRow, cDep), ws.Cells(botRow, cDep)).Value2
    ArrObra = ws.Range(ws.Cells(topRow, cObra), ws.Cells(botRow, cObra)).Value2
    ArrFecha = ws.Range(ws.Cells(topRow, cFecha), ws.Cells(botRow, cFecha)).Value2
    ArrImporte = ws.Range(ws.Cells(topRow, cImporte), ws.Cells(botRow, cImporte)).Value2
    If cEstado > 0 Then ArrEstado = ws.Range(ws.Cells(topRow, cEstado), ws.Cells(botRow, cEstado)).Value2

    nRows = rng.Rows.count
    If nRows < 2 Then wb.Close False: GoTo VOLCADO

    ' ==== PRECOMPUTO DE MES DESDE "Fecha Valor" (array + cach) ====
    ReDim ArrMesDerived(1 To nRows, 1 To 1)
    Dim monthCache As Object: Set monthCache = CreateObject("Scripting.Dictionary")
    monthCache.CompareMode = vbTextCompare

    Dim rr As Long, keyMes As String, mm As Long
    For rr = 2 To nRows
        fv = ArrFecha(rr, 1)
        If IsDate(fv) Then
            mm = Month(CDate(fv))
        ElseIf IsNumeric(fv) Then
            mm = Month(CDate(CDbl(fv)))
        Else
            keyMes = CStr(fv)
            If monthCache.Exists(keyMes) Then
                mm = monthCache(keyMes)
            Else
                mm = TryGetMonth(fv)   ' funcin robusta ya existente
                monthCache.Add keyMes, mm
            End If
        End If
        ArrMesDerived(rr, 1) = mm
    Next rr

    ' === Loop de acumulacin directo a outArr (L..W) ===
    Dim iRep As Long, isOkEstado As Boolean
    Dim sR As String, sU As String, sD As String, sO As String

    For r = 2 To nRows
        vPG = ArrPG(r, 1): vSPG = ArrSPG(r, 1)
        If CLngFast(vPG) = K_PG And CLngFast(vSPG) = K_SPG Then

            If relEstado > 0 Then
                isOkEstado = (inact = vbYes) Or (CStr(ArrEstado(r, 1)) = ITEM_ACTIVA)
            Else
                isOkEstado = True
            End If

            If isOkEstado Then
                vMes = ArrMesDerived(r, 1)
                If vMes >= 1 And vMes <= 12 Then
                    sR = CStr(ArrRubro(r, 1))
                    sU = Digitos4(ArrUE(r, 1))
                    sD = Digitos4(arrDep(r, 1))
                    sO = Digitos4(ArrObra(r, 1))
                    If Len(sR) <> 0 And Len(sU) <> 0 And Len(sD) <> 0 And Len(sO) <> 0 Then
                        k = sR & "-" & sU & "-" & sD & "-" & sO
                        If rowByKey.Exists(k) Then
                            iRep = rowByKey(k)
                            If Integridad_RegistrarFuenteSegura(wsReporte.name, "Ejecuciones", _
                                Integridad_MesHeader(vMes), ArrImporte(r, 1), True, k, _
                                "Cajas Chicas/Ejecuciones fila " & CStr(topRow + r - 1)) Then _
                                outArr(iRep, vMes) = outArr(iRep, vMes) + CDblFast(ArrImporte(r, 1))
                        Else
                            Integridad_RegistrarFuenteSegura wsReporte.name, "Ejecuciones", _
                                Integridad_MesHeader(vMes), ArrImporte(r, 1), False, k, _
                                "Cajas Chicas/Ejecuciones fila " & CStr(topRow + r - 1)
                        End If
                    Else
                        Integridad_RegistrarFuenteSegura wsReporte.name, "Ejecuciones", _
                            Integridad_MesHeader(vMes), ArrImporte(r, 1), False, "CLAVE_VACIA", _
                            "Cajas Chicas/Ejecuciones fila " & CStr(topRow + r - 1)
                    End If
                Else
                    Integridad_RegistrarProblema "Cajas Chicas/Ejecuciones fila " & _
                        CStr(topRow + r - 1) & ": fecha invalida."
                End If
            End If

        End If
    Next r

VOLCADO:
    ' Escribir matriz completa L..W (lleva 0 donde no hubo datos)
    wsReporte.Range(wsReporte.Cells(filaInicioDatos, 11), wsReporte.Cells(ultimaFilaReporte, 22)).Value2 = outArr
    wsReporte.Cells(1, 1).Value2 = "Fecha de reporte: " & Format(fechaReporte, "dd/mm/yyyy")
    wsReporte.Range("A1:D1").Font.Size = 11

    wb.Close False
End Sub

'------------------------------------------------------------------------------
' Paso 4: Procesar Compromisos (acumulado)
'------------------------------------------------------------------------------
Sub ProcesarCompromisosAcumulado_SinPivot( _
    wsReporte As Worksheet, _
    filaInicioDatos As Long, _
    ultimaFilaReporte As Long, _
    ByRef fechaCompromisos As Date, _
    Optional ByVal pRowByKey As Object = Nothing, _
    Optional ByRef compromisosOut As Variant)

    Dim carpeta As String, ultPath As String
    Dim wb As Workbook, ws As Worksheet, rng As Range, h As Object
    Dim cPG As Long, cSpg As Long, cRubro As Long, cUE As Long, cDep As Long, cObra As Long
    Dim cEstado As Long, cValor As Long
    Dim relPG As Long, relSpg As Long, relRubro As Long, relUE As Long, relDep As Long, relObra As Long
    Dim relEstado As Long, relValor As Long
    Dim nRows As Long, r As Long

    Dim pg As Variant, spg As Variant, RUB As Variant, ue As Variant, DEP As Variant, OBR As Variant
    Dim EST As Variant, val As Variant

    Dim inact As VbMsgBoxResult
    Dim vPG As Variant, vSPG As Variant, vRUB As String, vUE As String, vDEP As String, vOBR As String
    Dim vVal As Double, k As String

    If wsReporte Is Nothing Then Err.Raise 9101, , "wsReporte Nothing"
    If filaInicioDatos <= 0 Or ultimaFilaReporte < filaInicioDatos Then Err.Raise 9102, , "Rango inv" & ChrW(225) & "lido"
    
    ' === Mapa clave -> ndice de fila del reporte ===
    Dim n As Long: n = ultimaFilaReporte - filaInicioDatos + 1
    If n <= 0 Then Exit Sub

    Dim rowByKey As Object
    If pRowByKey Is Nothing Then
        Set rowByKey = BuildRowByKey_Cajas(wsReporte, filaInicioDatos, ultimaFilaReporte)
    Else
        Set rowByKey = pRowByKey
    End If


    ' Matriz salida (compromisos acumulados)
    Dim outComp() As Double
    ReDim outComp(1 To (ultimaFilaReporte - filaInicioDatos + 1), 1 To 1)

    ' === Abrir y mapear compromisos ===
    carpeta = PathCompromisos()
    ultPath = UltimoExcelPorCreacion(carpeta, 15#)  ' timeout 15 segundos

    If Len(ultPath) = 0 Then Err.Raise 9103, , "No hay archivo compromisos"

    fechaCompromisos = FileDateTime(ultPath)
    Set wb = AbrirLigero(ultPath, True)
    Set ws = wb.Sheets(1)

    If Not gTieneDecisionInactivas Then
        gProcesarInactivas = PreguntarInactivas()
        gTieneDecisionInactivas = True
    End If
    inact = gProcesarInactivas

    Set rng = RangoDatosTight(ws, 1, 1)
    If rng Is Nothing Then wb.Close False: Err.Raise 9104, , "Sin datos compromisos"

    Set h = HeaderMapCached(ws, 1)

    ' COINCIDENCIAS EXACTAS SEGN TU ARCHIVO + variantes/fallbacks
    cPG = FirstHdr(h, Array("PG Código numérico", "PG CODIGO NUMERICO", "PG CÓDIGO NUMÉRICO"))
    cSpg = FirstHdr(h, Array("Spg Código numérico", "SPG CODIGO NUMERICO", "SPG CÓDIGO NUMÉRICO"))
    cRubro = FirstHdr(h, Array("Rubro Código numérico", "RUBRO CODIGO NUMERICO", "RUBRO CÓDIGO NUMÉRICO"))
    cUE = FirstHdr(h, Array("UE Código numérico", "UE CODIGO NUMERICO", "UE CÓDIGO NUMÉRICO"))
    cDep = FirstHdr(h, Array("Dep Código numérico", "DEP CODIGO NUMERICO", "DEP CÓDIGO NUMÉRICO"))
    cObra = FirstHdr(h, Array("Obra Código numérico", "OBRA CODIGO NUMERICO", "OBRA CÓDIGO NUMÉRICO"))
    
    ' OJO: aqu el importe del archivo viene como "Importe moneda nacional"
    cValor = FirstHdr(h, Array("Importe moneda nacional", "IMPORTE MONEDA NACIONAL", "IMPORTE", "MONTO"))
    cEstado = FirstHdr(h, Array("Estado", "ESTADO"))

    If cPG * cSpg * cRubro * cUE * cDep * cObra * cValor = 0 Then
        wb.Close False
        Err.Raise 9105, , "Faltan columnas clave (Compromisos)."
    End If
    Integridad_MarcarFuente "Compromisos"

    relPG = cPG - rng.Column + 1
    relSpg = cSpg - rng.Column + 1
    relRubro = cRubro - rng.Column + 1
    relUE = cUE - rng.Column + 1
    relDep = cDep - rng.Column + 1
    relObra = cObra - rng.Column + 1
    relValor = cValor - rng.Column + 1
    If cEstado > 0 Then relEstado = cEstado - rng.Column + 1

    nRows = rng.Rows.count
    If nRows < 2 Then wb.Close False: GoTo VOLCADO

    Dim topRow As Long, botRow As Long
    topRow = rng.row
    botRow = rng.row + rng.Rows.count - 1

    pg = ws.Range(ws.Cells(topRow, cPG), ws.Cells(botRow, cPG)).Value2
    spg = ws.Range(ws.Cells(topRow, cSpg), ws.Cells(botRow, cSpg)).Value2
    RUB = ws.Range(ws.Cells(topRow, cRubro), ws.Cells(botRow, cRubro)).Value2
    ue = ws.Range(ws.Cells(topRow, cUE), ws.Cells(botRow, cUE)).Value2
    DEP = ws.Range(ws.Cells(topRow, cDep), ws.Cells(botRow, cDep)).Value2
    OBR = ws.Range(ws.Cells(topRow, cObra), ws.Cells(botRow, cObra)).Value2
    val = ws.Range(ws.Cells(topRow, cValor), ws.Cells(botRow, cValor)).Value2
    If cEstado > 0 Then EST = ws.Range(ws.Cells(topRow, cEstado), ws.Cells(botRow, cEstado)).Value2

    ' === Loop de acumulacin directo a outComp ===
    Dim iRep As Long, isOkEstado As Boolean
    Dim sR As String, sU As String, sD As String, sO As String

    For r = 2 To nRows
        vPG = pg(r, 1): vSPG = spg(r, 1)
        If CLngFast(vPG) = K_PG And CLngFast(vSPG) = K_SPG Then

            If relEstado > 0 Then
                isOkEstado = (inact = vbYes) Or (CStr(EST(r, 1)) = ITEM_ACTIVA)
            Else
                isOkEstado = True
            End If

            If isOkEstado Then
                sR = CStr(RUB(r, 1))
                sU = Digitos4(ue(r, 1))
                sD = Digitos4(DEP(r, 1))
                sO = CStr(OBR(r, 1))
                If Len(sR) <> 0 And Len(sU) <> 0 And Len(sD) <> 0 And Len(sO) <> 0 Then
                    k = sR & "-" & sU & "-" & sD & "-" & sO
                    If rowByKey.Exists(k) Then
                        iRep = rowByKey(k)
                        If Integridad_RegistrarFuenteSegura(wsReporte.name, "Compromisos", _
                            "Comprometido", val(r, 1), True, k, _
                            "Cajas Chicas/Compromisos fila " & CStr(topRow + r - 1)) Then _
                            outComp(iRep, 1) = outComp(iRep, 1) + CDblFast(val(r, 1))
                    Else
                        Integridad_RegistrarFuenteSegura wsReporte.name, "Compromisos", _
                            "Comprometido", val(r, 1), False, k, _
                            "Cajas Chicas/Compromisos fila " & CStr(topRow + r - 1)
                    End If
                Else
                    Integridad_RegistrarFuenteSegura wsReporte.name, "Compromisos", _
                        "Comprometido", val(r, 1), False, "CLAVE_VACIA", _
                        "Cajas Chicas/Compromisos fila " & CStr(topRow + r - 1)
                End If
            End If

        End If
    Next r

VOLCADO:
    If Not IsMissing(compromisosOut) Then compromisosOut = outComp

    ' Derivados y totales
    RecalcularDerivadosReporte wsReporte, filaInicioDatos, ultimaFilaReporte, outComp
    RecalcularFilaTotales wsReporte

    wb.Close False
End Sub

'------------------------------------------------------------------------------
' Paso 5: Resumen y Guardar reporte
'------------------------------------------------------------------------------
Sub AgregarCuadroResumenEjecucion( _
    wsReporte As Worksheet, _
    filaInicioDatos As Long, _
    ultimaFilaReporte As Long, _
    ByVal fechaReporte As Date)

    Dim anio As Long, inicioAnio As Date, inicioSiguiente As Date
    Dim diasTot As Long, diasTrans As Long
    Dim pctLineal As Double
    Dim filaTotales As Long
    Dim r0 As Long, c0 As Long
    Dim celLinea As Range
    Dim rngEjec As Range

    If wsReporte Is Nothing Then Exit Sub
    If filaInicioDatos <= 0 Or ultimaFilaReporte < filaInicioDatos Then Exit Sub

    anio = Year(fechaReporte)
    inicioAnio = DateSerial(anio, 1, 1)
    inicioSiguiente = DateSerial(anio + 1, 1, 1)
    diasTot = inicioSiguiente - inicioAnio
    diasTrans = DateDiff("d", inicioAnio, fechaReporte) + 1
    If diasTot <= 0 Then Exit Sub
    pctLineal = diasTrans / diasTot

    filaTotales = ultimaFilaReporte + 1
    r0 = filaTotales + 2

    Dim hRep As Object
    Set hRep = HeaderMapCached(wsReporte, 2)
    Dim colPct As Long
    colPct = hdr(hRep, "% Ejec")
    If colPct < 1 Then colPct = 27
    c0 = Application.Max(1, colPct - 2)

    With wsReporte
        .Range(.Cells(r0 + 0, c0), .Cells(r0 + 0, c0 + 1)).Merge
        .Range(.Cells(r0 + 1, c0), .Cells(r0 + 1, c0 + 1)).Merge
        .Range(.Cells(r0 + 2, c0), .Cells(r0 + 2, c0 + 1)).Merge

        .Cells(r0 + 0, c0).Value2 = "Ejec. lineal"
        .Cells(r0 + 1, c0).Value2 = "Ejec. real"
        .Cells(r0 + 2, c0).Value2 = "Diferencia"

        .Cells(r0 + 0, colPct).Value2 = pctLineal
        .Cells(r0 + 1, colPct).formula = "=" & .Cells(filaTotales, colPct).Address(False, False)
        .Cells(r0 + 2, colPct).formula = "=" & .Cells(r0 + 0, colPct).Address(False, False) & _
                                        "-" & .Cells(r0 + 1, colPct).Address(False, False)

        .Range(.Cells(r0, colPct), .Cells(r0 + 2, colPct)).NumberFormat = "0.00%"

        With .Range(.Cells(r0, c0), .Cells(r0 + 2, c0 + 2))
            .Font.name = "Calibri": .Font.Size = 10
            .Borders(xlEdgeLeft).Weight = xlThin
            .Borders(xlEdgeTop).Weight = xlThin
            .Borders(xlEdgeBottom).Weight = xlThin
            .Borders(xlEdgeRight).Weight = xlThin
            .Borders(xlInsideVertical).Weight = xlThin
            .Borders(xlInsideHorizontal).Weight = xlThin
        End With

        .Range(.Cells(r0, c0), .Cells(r0 + 2, c0 + 1)).Interior.Color = RGB(230, 230, 230)

        Set celLinea = .Cells(r0, colPct)
        Set rngEjec = .Range(.Cells(filaInicioDatos, colPct), .Cells(ultimaFilaReporte, colPct))

        If rngEjec.FormatConditions.count > 0 Then rngEjec.FormatConditions.Delete

        With rngEjec.FormatConditions.Add(Type:=xlExpression, _
            Formula1:="=" & rngEjec.Cells(1, 1).Address(False, False) & ">" & celLinea.Address(True, True))
            .Interior.Color = RGB(255, 192, 0)
        End With

    End With
End Sub

Sub GuardarReporte(wsReporte As Worksheet, fechaReporte As Date)
    If wsReporte Is Nothing Then Exit Sub
    Dim t0 As Double: t0 = Timer

    ' ttulo con fecha
    EscribirFechaReporteVisible wsReporte, fechaReporte, "A1:F1"

    ' rutas
    Dim carpetaBase As String, rutaMes As String, nombreArchivo As String
    Dim wb As Workbook: Set wb = wsReporte.parent
    carpetaBase = PathReportesGenerados()
    rutaMes = CombinePathsStrict(carpetaBase, Format(fechaReporte, "mm-yyyy"))
    EnsureFolder carpetaBase
    EnsureFolder rutaMes
    nombreArchivo = NombreArchivoReporteSeguimiento("Reporte_CajasChicas", fechaReporte, ".xlsx")

    ' totales y ajuste visual
    RecalcularFilaTotales wsReporte
    AutoFitSeguroReporte wsReporte
    OcultarColumnasComprometido wsReporte, 2

    ' --- Asegurar que se abra mostrando la hoja del reporte ---
    On Error Resume Next
    wsReporte.Activate
    wsReporte.parent.Windows(1).ScrollRow = 1
    wsReporte.parent.Windows(1).ScrollColumn = 1
    On Error GoTo 0

    ' guardar
    Application.DisplayAlerts = False
    Dim rutaGuardado As String
    rutaGuardado = CombinePathsStrict(rutaMes, nombreArchivo)
    SaveReportWorkbook wb, rutaGuardado, "Cajas Chicas", "Cajas Chicas"
    Application.DisplayAlerts = True

    ' log del guardado con duracin
    LogAdd "GUARDAR", "Cajas Chicas", rutaGuardado & " | Tiempo=" & DuracionTexto(Timer - t0)

wb.Close saveChanges:=False
End Sub

' ================================
'  REPORTE: LOC SUELDOS
'  - Cupos: "Cupos LOC SUELDOS.xlsx"
'  - Filtro Asignados/Ejec/Comp: PG=2, SPG=90
'  - Clave: PG-Spg-UE
' ================================
Public Sub GenerarReporteLocSueldos()
    Dim prevCalc As XlCalculation, prevScr As Boolean, prevEv As Boolean
    Dim prevStatusBar As Variant
    Dim t0 As Double: t0 = Timer
    Dim wsValores As Worksheet
    Dim wsReporte As Worksheet
    Dim filaInicioDatos As Long
    Dim ultimaFilaReporte As Long
    Dim fechaEjec As Date
    Dim fechaComp As Date
    Dim wbAsig As Workbook, wbEjec As Workbook
    Dim rowByKey As Object
    Dim usuarioActual As String

    InitReportContext True
    Integridad_IniciarReporte "Loc Sueldos"
    Set wbAsig = OpenAsignadosWB()
    Set wbEjec = OpenEjecucionesWB()

    prevCalc = Application.Calculation
    prevScr = Application.ScreenUpdating
    prevEv = Application.EnableEvents
    prevStatusBar = Application.StatusBar

    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual

    Set gLogBook = Nothing
    LogInitLegacy
    usuarioActual = Environ$("Username")
    LogAdd "INICIO", "GenerarReporteLocSueldos", "Usuario=" & usuarioActual

    On Error GoTo EH

    ClearHeaderMapCache
    If Not gSilent Then gTieneDecisionInactivas = False
    If gSilent Then
        gProcesarInactivas = gDefaultInactivas
        gTieneDecisionInactivas = True
    End If

    LogPasoStart "PASO 1", "Preparar datos base"
    Paso1_PrepararDatosBase_LocSueldos wsValores
    If wsValores Is Nothing Then GoTo FIN
    LogPasoEnd "PASO 1", "Datos base OK"

    LogPasoStart "PASO 2", "Crear reporte"
    Paso2_CrearReporte_LocSueldos wsValores, wsReporte, filaInicioDatos, ultimaFilaReporte, rowByKey
    If wsReporte Is Nothing Then GoTo FIN
    LogPasoEnd "PASO 2", "Filas=" & (ultimaFilaReporte - filaInicioDatos + 1)

    LogPasoStart "PASO 3", "Ejecuciones"
    If rowByKey Is Nothing Then Set rowByKey = BuildRowByKey_LocSueldos(wsReporte, filaInicioDatos, ultimaFilaReporte)
    ProcesarEjecucionesPorMes_SinPivot_LocSueldos wsReporte, filaInicioDatos, ultimaFilaReporte, fechaEjec, rowByKey
    LogPasoEnd "PASO 3", "Fecha=" & Format(fechaEjec, "dd/mm/yyyy")

    LogPasoStart "PASO 4", "Compromisos"
    ProcesarCompromisosAcumulado_SinPivot_LocSueldos wsReporte, filaInicioDatos, ultimaFilaReporte, fechaComp, rowByKey
    LogPasoEnd "PASO 4", "Fecha=" & Format(fechaComp, "dd/mm/yyyy")

    LogPasoStart "PASO 5", "Resumen y guardado"
    Paso5_FinYGuardar_LocSueldos wsReporte, filaInicioDatos, ultimaFilaReporte, fechaEjec
    LogPasoEnd "PASO 5", "OK"

FIN:
    On Error Resume Next

    If Not wbAsig Is Nothing Then wbAsig.Close saveChanges:=False
    If Not wbEjec Is Nothing Then wbEjec.Close saveChanges:=False

    On Error GoTo 0

    Application.Calculation = prevCalc
    Application.EnableEvents = prevEv
    Application.ScreenUpdating = prevScr

    On Error Resume Next
    Application.StatusBar = "Reporte LOC Sueldos listo en " & Format(Timer - t0, "0.0") & " s."
    DoEvents
    Application.StatusBar = prevStatusBar
    On Error GoTo 0

    LogAdd "FIN", "OK", "Duracin=" & DuracionTexto(Timer - t0) & " | Usuario=" & usuarioActual
    Exit Sub

EH:
    MsgBox "Error en GenerarReporteLocSueldos (" & Err.Number & "): " & Err.Description, vbExclamation
    LogAdd "ERROR", "GenerarReporteLocSueldos", _
           "Linea=" & Erl & " | N=" & Err.Number & " - " & Err.Description
    Resume FIN
End Sub

Private Sub Paso1_PrepararDatosBase_LocSueldos(ByRef wsValores As Worksheet)
    Dim wsSrc As Worksheet
    Set wsValores = Nothing

    Set wsSrc = AbrirUltimoAsignado()
    If wsSrc Is Nothing Then Exit Sub

    CrearColumnaUE wsSrc

    Set wsValores = CrearValoresLocSueldos_SinPivot(wsSrc)
End Sub

Private Function CrearValoresLocSueldos_SinPivot(ByVal wsSrc As Worksheet) As Worksheet
    Dim rng As Range, h As Object
    Dim cPGnum As Long, cSPGnum As Long, cPGtxt As Long, cSPGtxt As Long
    Dim cUE2 As Long, cUE As Long, cAsig As Long, cAfec As Long
    Dim relPGnum As Long, relSPGnum As Long, relPGtxt As Long, relSPGtxt As Long
    Dim relUE As Long, relAsig As Long, relAfec As Long
    Dim nRows As Long, r As Long
    Dim ArrPGn As Variant, ArrSPGn As Variant, ArrPGt As Variant, ArrSPGt As Variant
    Dim ArrUE As Variant, arrAsig As Variant, arrAfec As Variant
    Dim dict As Object, key As String, vals As Variant
    Dim usePGnum As Boolean, useSPGnum As Boolean
    Dim pgVal As Long, spgVal As Long
    Dim ueVal As String, asigVal As Double, afecVal As Double
    Dim ueTexto As String
    Dim rawPG As Variant, rawSPG As Variant
    Dim pgFallback As Boolean, spgFallback As Boolean
    Dim asigFallback As Boolean, afecFallback As Boolean
    Dim wb As Workbook, wsOut As Worksheet

    If wsSrc Is Nothing Then Exit Function

    Set rng = RangoDatosTight(wsSrc, 1, 1)
    If rng Is Nothing Then Exit Function

    Set h = HeaderMapCached(wsSrc, 1)

    cPGnum = hdr(h, PF_PG_NUM)
    cSPGnum = hdr(h, PF_SPG_NUM)
    cPGtxt = hdr(h, PF_PG)
    cSPGtxt = hdr(h, PF_SPG)

    If (cPGnum = 0 And cPGtxt = 0) Or (cSPGnum = 0 And cSPGtxt = 0) Then
        MsgBox "LOC Sueldos: no se encontraron columnas PG/Spg para filtrar.", vbCritical
        Exit Function
    End If

    cUE2 = hdr(h, "UE2")
    cUE = hdr(h, "UE")
    cAsig = FirstHdr(h, Array("Asignado", "Suma de Asignado"))
    cAfec = FirstHdr(h, Array("Afectado", "Suma de Afectado"))

    If cAsig = 0 Then
        MsgBox "LOC Sueldos: falta la columna Asignado.", vbCritical
        Exit Function
    End If

    If cUE2 = 0 And cUE = 0 Then
        MsgBox "LOC Sueldos: falta la columna UE/UE2.", vbCritical
        Exit Function
    End If

    If cPGnum > 0 Then relPGnum = cPGnum - rng.Column + 1
    If cSPGnum > 0 Then relSPGnum = cSPGnum - rng.Column + 1
    If cPGtxt > 0 Then relPGtxt = cPGtxt - rng.Column + 1
    If cSPGtxt > 0 Then relSPGtxt = cSPGtxt - rng.Column + 1
    If cUE2 > 0 Then relUE = cUE2 - rng.Column + 1 Else relUE = cUE - rng.Column + 1
    relAsig = cAsig - rng.Column + 1
    If cAfec > 0 Then relAfec = cAfec - rng.Column + 1

    nRows = rng.Rows.count
    If nRows < 2 Then Exit Function

    If relPGnum > 0 Then ArrPGn = rng.Columns(relPGnum).Value2
    If relSPGnum > 0 Then ArrSPGn = rng.Columns(relSPGnum).Value2
    If relPGtxt > 0 Then ArrPGt = rng.Columns(relPGtxt).Value2
    If relSPGtxt > 0 Then ArrSPGt = rng.Columns(relSPGtxt).Value2
    ArrUE = rng.Columns(relUE).Value2
    arrAsig = rng.Columns(relAsig).Value2
    If relAfec > 0 Then arrAfec = rng.Columns(relAfec).Value2

    Set dict = CreateObject("Scripting.Dictionary")
    dict.CompareMode = vbTextCompare

    usePGnum = (relPGnum > 0)
    useSPGnum = (relSPGnum > 0)
    Integridad_MarcarFuente "AsignadosGastos"

    For r = 2 To nRows
        If usePGnum Then
            rawPG = ArrPGn(r, 1)
        Else
            rawPG = ArrPGt(r, 1)
        End If

        If useSPGnum Then
            rawSPG = ArrSPGn(r, 1)
        Else
            rawSPG = ArrSPGt(r, 1)
        End If

        pgVal = CLngFast(rawPG, 0, pgFallback)
        spgVal = CLngFast(rawSPG, 0, spgFallback)

        If pgFallback Or spgFallback Then
            LogAdd "LOC_SUELDOS_BASE", "PG/SPG inválido", _
                   "Fila=" & r & " | PG=" & SafeShow(rawPG) & " | SPG=" & SafeShow(rawSPG)
            Integridad_RegistrarProblema "Loc Sueldos/Asignados fila " & _
                CStr(rng.row + r - 1) & ": PG/SPG invalido."
            GoTo NextRow
        End If

        If pgVal <> LOC_SUELDOS_PG Or spgVal <> LOC_SUELDOS_SPG Then GoTo NextRow

        ueTexto = Trim$(NzS(ArrUE(r, 1)))
        ueVal = NormalizeUE_LocSueldos(ArrUE(r, 1))
        If Len(ueVal) = 0 Then
            Integridad_RegistrarFuenteSegura INTEGRITY_PRIMARY_SHEET, "AsignadosGastos", _
                "Asignado", arrAsig(r, 1), False, "UE_VACIA", _
                "Loc Sueldos/Asignados fila " & CStr(rng.row + r - 1)
            If relAfec > 0 Then Integridad_RegistrarFuenteSegura INTEGRITY_PRIMARY_SHEET, _
                "AsignadosGastos", "Afectado", arrAfec(r, 1), False, "UE_VACIA", _
                "Loc Sueldos/Afectado fila " & CStr(rng.row + r - 1)
            LogAdd "LOC_SUELDOS_BASE", "UE inválida", "Fila=" & r & " | UE=" & SafeShow(ArrUE(r, 1))
            GoTo NextRow
        End If

        key = LocSueldosKey(pgVal, spgVal, ueVal, "CrearValores")
        If Len(key) = 0 Then
            Integridad_RegistrarFuenteSegura INTEGRITY_PRIMARY_SHEET, "AsignadosGastos", _
                "Asignado", arrAsig(r, 1), False, "CLAVE_VACIA", _
                "Loc Sueldos/Asignados fila " & CStr(rng.row + r - 1)
            If relAfec > 0 Then Integridad_RegistrarFuenteSegura INTEGRITY_PRIMARY_SHEET, _
                "AsignadosGastos", "Afectado", arrAfec(r, 1), False, "CLAVE_VACIA", _
                "Loc Sueldos/Afectado fila " & CStr(rng.row + r - 1)
            GoTo NextRow
        End If

        Integridad_RegistrarFuenteSegura INTEGRITY_PRIMARY_SHEET, "AsignadosGastos", _
            "Asignado", arrAsig(r, 1), True, key, _
            "Loc Sueldos/Asignados fila " & CStr(rng.row + r - 1)
        If relAfec > 0 Then Integridad_RegistrarFuenteSegura INTEGRITY_PRIMARY_SHEET, _
            "AsignadosGastos", "Afectado", arrAfec(r, 1), True, key, _
            "Loc Sueldos/Afectado fila " & CStr(rng.row + r - 1)

        If Not dict.Exists(key) Then
            dict.Add key, Array(pgVal, spgVal, ueVal, ueTexto, 0#, 0#)
        End If

        vals = dict(key)
        If Len(vals(3)) = 0 Then vals(3) = ueTexto
        asigVal = CDblFast(arrAsig(r, 1), 0#, asigFallback)
        If asigFallback Then
            LogAdd "LOC_SUELDOS_BASE", "Valor inválido", _
                   "Fila=" & r & " | Campo=Asignado | Valor=" & SafeShow(arrAsig(r, 1))
        End If
        vals(4) = vals(4) + asigVal

        If relAfec > 0 Then
            afecVal = CDblFast(arrAfec(r, 1), 0#, afecFallback)
            If afecFallback Then
                LogAdd "LOC_SUELDOS_BASE", "Valor inválido", _
                       "Fila=" & r & " | Campo=Afectado | Valor=" & SafeShow(arrAfec(r, 1))
            End If
            vals(5) = vals(5) + afecVal
        End If

        dict(key) = vals

NextRow:
    Next r

    Set wb = wsSrc.parent
    On Error Resume Next
    Application.DisplayAlerts = False
    wb.Sheets("ValoresLocSueldos").Delete
    Application.DisplayAlerts = True
    On Error GoTo 0

    Set wsOut = wb.Sheets.Add
    wsOut.name = "ValoresLocSueldos"

    wsOut.Range("A1").Value2 = "PG"
    wsOut.Range("B1").Value2 = "Spg"
    wsOut.Range("C1").Value2 = "UE"
    wsOut.Range("D1").Value2 = "UE Texto"
    wsOut.Range("E1").Value2 = "Concatenar"
    wsOut.Range("F1").Value2 = "Suma de Asignado"
    wsOut.Range("G1").Value2 = "Suma de Afectado"

    If dict.count > 0 Then
        Dim arrOut() As Variant, keys As Variant, i As Long
        keys = dict.keys
        ReDim arrOut(1 To dict.count, 1 To 7)
        For i = 0 To dict.count - 1
            vals = dict(keys(i))
            arrOut(i + 1, 1) = vals(0)
            arrOut(i + 1, 2) = vals(1)
            arrOut(i + 1, 3) = vals(2)
            arrOut(i + 1, 4) = vals(3)
            arrOut(i + 1, 5) = CStr(vals(0)) & "-" & CStr(vals(1)) & "-" & CStr(vals(2))
            arrOut(i + 1, 6) = vals(4)
            arrOut(i + 1, 7) = vals(5)
        Next i
        wsOut.Range("A2").Resize(dict.count, 7).Value2 = arrOut
    End If

    Set CrearValoresLocSueldos_SinPivot = wsOut
End Function

Private Sub Paso2_CrearReporte_LocSueldos(wsValores As Worksheet, _
                                          ByRef wsReporte As Worksheet, _
                                          ByRef filaInicioDatos As Long, _
                                          ByRef ultimaFilaReporte As Long, _
                                          ByRef rowByKey As Object)
    CrearReporteLocSueldos wsValores, wsReporte, filaInicioDatos, ultimaFilaReporte, rowByKey
End Sub

Private Sub CrearReporteLocSueldos(wsValores As Worksheet, _
                                   ByRef wsReporte As Worksheet, _
                                   ByRef filaInicioDatos As Long, _
                                   ByRef ultimaFilaReporte As Long, _
                                   ByRef rowByKey As Object)

    Dim wbReporte As Workbook
    Dim encabezadosArr
    Dim i As Long
    Dim hVals As Object
    Dim idxPG As Long, idxSpg As Long, idxUE As Long
    Dim idxUETexto As Long
    Dim idxAsig As Long, idxAfec As Long
    Dim ultimaFila As Long, n As Long
    Dim ArrPG As Variant, ArrSPG As Variant, ArrUE As Variant
    Dim arrUETexto As Variant
    Dim arrAsig As Variant, arrAfec As Variant
    Dim out() As Variant, iRow As Long
    Dim wbOrigen As Workbook
    Dim filaTotales As Long
    Dim hayDatos As Boolean
    Dim dictRows As Object
    Dim key As String
    Dim hRep As Object
    Dim colPG As Long, colSpg As Long, colUE As Long, colCodUE As Long
    Dim colAsignado As Long, colCupo As Long, colEjecAcum As Long
    Dim colAfectado As Long, colComprometido As Long, colCompNoLiq As Long
    Dim colSaldo As Long, colCredDisp As Long, colPctEjec As Long
    Dim colEne As Long, colDic As Long
    Dim lastHeaderCol As Long, lastDataCol As Long
    Dim monthCols As Long
    Dim firstDerivedCol As Long, lastDerivedCol As Long
    Dim alignStart As Long
    Dim cuposClaves As Long

    If wsValores Is Nothing Then Exit Sub

    Set wbReporte = Application.Workbooks.Add(xlWBATWorksheet)
    Set wsReporte = wbReporte.Sheets(1)
    wsReporte.name = "LocSueldos"

    encabezadosArr = Array("PG", "Spg", "UE", "Cod UE", "Asignado", "Cupo", _
                           "Ene", "Feb", "Mar", "Abr", "May", "Jun", "Jul", "Ago", "Set", "Oct", "Nov", "Dic", _
                           "Ejec Acum", "Afectado", "Comprometido", "Comp no liq", "Cred Disp", "Saldo", "% Ejec")

    For i = LBound(encabezadosArr) To UBound(encabezadosArr)
        wsReporte.Cells(2, i + 1).Value2 = encabezadosArr(i)
    Next i

    lastHeaderCol = UBound(encabezadosArr) + 1

    With wsReporte.Range(wsReporte.Cells(1, 1), wsReporte.Cells(1, 4))
        .Merge
        .Value2 = "Fecha de reporte: (se definir en Paso 5)"
        .Font.Bold = True
        .Font.Size = 11
        .HorizontalAlignment = xlLeft
        .VerticalAlignment = xlCenter
    End With

    With wsReporte.Range(wsReporte.Cells(2, 1), wsReporte.Cells(2, lastHeaderCol))
        .Font.Bold = True
        .Font.name = "Calibri"
        .Font.Size = 11
        .Interior.Color = RGB(184, 204, 228)
        .Font.Color = RGB(0, 0, 0)
        .HorizontalAlignment = xlLeft
        .VerticalAlignment = xlCenter
        .Borders.Weight = xlThin
    End With

    Set hRep = HeaderMapCached(wsReporte, 2)
    If Not hRep Is Nothing Then
        colPG = hdr(hRep, "PG")
        colSpg = hdr(hRep, "Spg")
        colUE = hdr(hRep, "UE")
        colCodUE = hdr(hRep, "Cod UE")
        colAsignado = hdr(hRep, "Asignado")
        colCupo = hdr(hRep, "Cupo")
        colEne = hdr(hRep, "Ene")
        colDic = hdr(hRep, "Dic")
        colEjecAcum = hdr(hRep, "Ejec Acum")
        colAfectado = hdr(hRep, "Afectado")
        colComprometido = hdr(hRep, "Comprometido")
        colCompNoLiq = hdr(hRep, "Comp no liq")
        colSaldo = hdr(hRep, "Saldo")
        colCredDisp = hdr(hRep, "Cred Disp")
        colPctEjec = hdr(hRep, "% Ejec")
    End If

    If colEne > 0 And colDic >= colEne Then
        wsReporte.Range(wsReporte.Cells(2, colEne), wsReporte.Cells(2, colDic)).HorizontalAlignment = xlCenter

        With wsReporte.Range(wsReporte.Cells(1, colEne), wsReporte.Cells(1, colDic))
            .Merge
            .Value2 = "EJECUCIONES"
            .Font.Bold = True
            .Font.name = "Calibri"
            .Font.Size = 11
            .Font.Color = RGB(0, 0, 0)
            .Interior.Color = RGB(200, 200, 200)
            .HorizontalAlignment = xlCenter
            .VerticalAlignment = xlCenter
            .Borders.Weight = xlThin
        End With
    End If

    filaInicioDatos = 3

    Set hVals = HeaderMapCached(wsValores, 1)
    idxPG = hdr(hVals, "PG")
    idxSpg = hdr(hVals, "Spg")
    idxUE = hdr(hVals, "UE")
    idxUETexto = hdr(hVals, "UE Texto")
    idxAsig = hdr(hVals, "Suma de Asignado")
    idxAfec = hdr(hVals, "Suma de Afectado")

    If idxPG * idxSpg * idxUE * idxAsig = 0 Then
        MsgBox "LOC Sueldos: faltan columnas clave en ValoresLocSueldos.", vbCritical
        Exit Sub
    End If

    If idxUETexto = 0 Then
        MsgBox "LOC Sueldos: falta la columna UE Texto en ValoresLocSueldos.", vbCritical
        Exit Sub
    End If

    ultimaFila = wsValores.Cells(wsValores.Rows.count, idxPG).End(xlUp).row

    n = ultimaFila - 1

    Set dictRows = CreateObject("Scripting.Dictionary")
    dictRows.CompareMode = vbTextCompare

    If n > 0 Then
        ArrPG = wsValores.Range(wsValores.Cells(2, idxPG), wsValores.Cells(ultimaFila, idxPG)).Value2
        ArrSPG = wsValores.Range(wsValores.Cells(2, idxSpg), wsValores.Cells(ultimaFila, idxSpg)).Value2
        ArrUE = wsValores.Range(wsValores.Cells(2, idxUE), wsValores.Cells(ultimaFila, idxUE)).Value2
        arrUETexto = wsValores.Range(wsValores.Cells(2, idxUETexto), wsValores.Cells(ultimaFila, idxUETexto)).Value2
        arrAsig = wsValores.Range(wsValores.Cells(2, idxAsig), wsValores.Cells(ultimaFila, idxAsig)).Value2
        If idxAfec > 0 Then arrAfec = wsValores.Range(wsValores.Cells(2, idxAfec), wsValores.Cells(ultimaFila, idxAfec)).Value2

        ReDim out(1 To n, 1 To lastHeaderCol)

        For iRow = 1 To n
            If colPG > 0 Then out(iRow, colPG) = ArrPG(iRow, 1)
            If colSpg > 0 Then out(iRow, colSpg) = ArrSPG(iRow, 1)
            If colUE > 0 Then out(iRow, colUE) = arrUETexto(iRow, 1)
            If colCodUE > 0 Then out(iRow, colCodUE) = ArrUE(iRow, 1)
            If colAsignado > 0 Then out(iRow, colAsignado) = CDblFast(arrAsig(iRow, 1))
            If idxAfec > 0 And colAfectado > 0 Then
                out(iRow, colAfectado) = CDblFast(arrAfec(iRow, 1))
            End If

            key = LocSueldosKey(ArrPG(iRow, 1), ArrSPG(iRow, 1), ArrUE(iRow, 1), "CrearReporte")
            If Len(key) > 0 Then
                If Not dictRows.Exists(key) Then dictRows.Add key, iRow
            End If
        Next iRow

        wsReporte.Cells(filaInicioDatos, 1).Resize(n, lastHeaderCol).Value2 = out
    End If

    LogAdd "LOC_SUELDOS_REPORTE", "Filas volcadas", "N=" & n

    Set rowByKey = dictRows

    Set wbOrigen = wsValores.parent
    wbOrigen.Close saveChanges:=False

    ultimaFilaReporte = filaInicioDatos + n - 1

    CargarCuposEnReporte_LocSueldos wsReporte, filaInicioDatos, ultimaFilaReporte, , cuposClaves
    LogAdd "LOC_SUELDOS_REPORTE", "Cupos asignados", "Claves=" & cuposClaves

    hayDatos = (ultimaFilaReporte >= filaInicioDatos)

    Set hRep = HeaderMapCached(wsReporte, 2)
    colPG = hdr(hRep, "PG")
    colSpg = hdr(hRep, "Spg")
    colUE = hdr(hRep, "UE")
    colCodUE = hdr(hRep, "Cod UE")
    colAsignado = hdr(hRep, "Asignado")
    colCupo = hdr(hRep, "Cupo")
    colEne = hdr(hRep, "Ene")
    colDic = hdr(hRep, "Dic")
    colEjecAcum = hdr(hRep, "Ejec Acum")
    colAfectado = hdr(hRep, "Afectado")
    colComprometido = hdr(hRep, "Comprometido")
    colCompNoLiq = hdr(hRep, "Comp no liq")
    colSaldo = hdr(hRep, "Saldo")
    colCredDisp = hdr(hRep, "Cred Disp")
    colPctEjec = hdr(hRep, "% Ejec")

    lastDataCol = wsReporte.Cells(2, wsReporte.Columns.count).End(xlToLeft).Column
    monthCols = 0
    If colEne > 0 And colDic >= colEne Then monthCols = colDic - colEne + 1

    With wsReporte
        If colPG > 0 Then .Columns(colPG).NumberFormat = "0"
        If colSpg > 0 Then .Columns(colSpg).NumberFormat = "0"
        If colUE > 0 Then .Columns(colUE).NumberFormat = "@"
        If colCodUE > 0 Then .Columns(colCodUE).NumberFormat = "0"
        If colAsignado > 0 Then .Columns(colAsignado).NumberFormat = "#,##0"
        If colCupo > 0 Then .Columns(colCupo).NumberFormat = "#,##0"
        If colEne > 0 And colDic >= colEne Then
            .Range(.Cells(filaInicioDatos, colEne), .Cells(ultimaFilaReporte, colDic)).NumberFormat = "#,##0"
        End If

        firstDerivedCol = 0
        lastDerivedCol = 0
        If colEjecAcum > 0 Then
            firstDerivedCol = colEjecAcum
            lastDerivedCol = colEjecAcum
        End If
        If colAfectado > 0 Then lastDerivedCol = Application.Max(lastDerivedCol, colAfectado)
        If colComprometido > 0 Then lastDerivedCol = Application.Max(lastDerivedCol, colComprometido)
        If colCompNoLiq > 0 Then lastDerivedCol = Application.Max(lastDerivedCol, colCompNoLiq)
        If colCredDisp > 0 Then lastDerivedCol = Application.Max(lastDerivedCol, colCredDisp)
        If colSaldo > 0 Then lastDerivedCol = Application.Max(lastDerivedCol, colSaldo)

        If firstDerivedCol > 0 And lastDerivedCol >= firstDerivedCol Then
            .Range(.Cells(filaInicioDatos, firstDerivedCol), .Cells(ultimaFilaReporte, lastDerivedCol)).NumberFormat = "#,##0"
        End If

        If colPctEjec > 0 Then
            .Range(.Cells(filaInicioDatos, colPctEjec), .Cells(ultimaFilaReporte, colPctEjec)).NumberFormat = "0.00%"
        End If

        If hayDatos And lastDataCol > 0 Then
            With .Range(.Cells(filaInicioDatos, 1), .Cells(ultimaFilaReporte, lastDataCol))
                .Font.name = "Calibri"
                .Font.Size = 10
            End With

            alignStart = 0
            If colAsignado > 0 Then
                alignStart = colAsignado
            ElseIf colCupo > 0 Then
                alignStart = colCupo
            Else
                alignStart = 4
            End If
            If alignStart > 0 Then
                .Range(.Cells(filaInicioDatos, alignStart), .Cells(ultimaFilaReporte, lastDataCol)).HorizontalAlignment = xlRight
            End If

            AplicarZebra wsReporte, filaInicioDatos, ultimaFilaReporte, lastDataCol
            With .Range(.Cells(filaInicioDatos - 1, 1), .Cells(ultimaFilaReporte, lastDataCol))
                With .Borders
                    .item(xlEdgeLeft).Weight = xlThin
                    .item(xlEdgeTop).Weight = xlThin
                    .item(xlEdgeBottom).Weight = xlThin
                    .item(xlEdgeRight).Weight = xlThin
                    .item(xlInsideVertical).Weight = xlThin
                    .item(xlInsideHorizontal).Weight = xlThin
                End With
            End With
            On Error Resume Next
            .parent.Windows(1).FreezePanes = False
            .parent.Windows(1).SplitRow = Application.Max(0, filaInicioDatos - 1)
            .parent.Windows(1).SplitColumn = 0
            .parent.Windows(1).FreezePanes = True
            On Error GoTo 0
        End If
    End With

    filaTotales = ultimaFilaReporte + 1
    If colUE > 0 Then
        wsReporte.Cells(filaTotales, colUE).Value2 = "TOTAL"
    Else
        wsReporte.Cells(filaTotales, 3).Value2 = "TOTAL"
    End If

    On Error Resume Next
    wsReporte.names("FilaTotales").Delete
    On Error GoTo 0
    wsReporte.names.Add name:="FilaTotales", RefersTo:=wsReporte.Cells(filaTotales, 1)

    ActualizarTotalesReporte_LocSueldos wsReporte, filaInicioDatos, ultimaFilaReporte

    If lastDataCol > 0 Then
        With wsReporte.Range(wsReporte.Cells(filaTotales, 1), wsReporte.Cells(filaTotales, lastDataCol))
            .Font.name = "Calibri"
            .Font.Size = 10
            .Font.Bold = True
        End With
    End If

    Dim rFit As Long
    rFit = wsReporte.Cells(wsReporte.Rows.count, 1).End(xlUp).row
    wsReporte.Range(wsReporte.Cells(2, 1), wsReporte.Cells(rFit, 1)).Columns.AutoFit
    wsReporte.Columns(1).ColumnWidth = Application.Max(wsReporte.Columns(1).ColumnWidth, Len(wsReporte.Cells(2, 1).Value2) + 2)

    MigrarLogAlReporte wsReporte.parent

    On Error Resume Next
    FormatearHojaLog Nothing
    wsReporte.Activate
    On Error GoTo 0
End Sub

Private Sub CargarCuposEnReporte_LocSueldos(ByVal wsReporte As Worksheet, _
                                            ByVal filaInicioDatos As Long, _
                                            ByVal ultimaFilaReporte As Long, _
                                            Optional ByVal ruta As String = "", _
                                            Optional ByRef cuposClavesCount As Long = 0)

    On Error GoTo EH

    Dim n As Long
    n = ultimaFilaReporte - filaInicioDatos + 1
    If wsReporte Is Nothing Or n <= 0 Then Exit Sub

    Dim hRep As Object
    Set hRep = HeaderMapCached(wsReporte, 2)
    Dim colPG As Long, colSpg As Long, colCodUE As Long, colCupo As Long
    colPG = hdr(hRep, "PG")
    colSpg = hdr(hRep, "Spg")
    colCodUE = hdr(hRep, "Cod UE")
    colCupo = hdr(hRep, "Cupo")
    If colPG * colSpg * colCodUE * colCupo = 0 Then Exit Sub

    Dim ArrPG As Variant, ArrSPG As Variant, ArrUE As Variant, out() As Double
    ArrPG = wsReporte.Range(wsReporte.Cells(filaInicioDatos, colPG), wsReporte.Cells(ultimaFilaReporte, colPG)).Value2
    ArrSPG = wsReporte.Range(wsReporte.Cells(filaInicioDatos, colSpg), wsReporte.Cells(ultimaFilaReporte, colSpg)).Value2
    ArrUE = wsReporte.Range(wsReporte.Cells(filaInicioDatos, colCodUE), wsReporte.Cells(ultimaFilaReporte, colCodUE)).Value2
    ReDim out(1 To n, 1 To 1)

    cuposClavesCount = 0

    If Len(ruta) = 0 Then ruta = PathCupoLocSueldos()
    If Len(ruta) = 0 Or Len(Dir$(ruta)) = 0 Then
        If colCupo > 0 Then
            wsReporte.Range(wsReporte.Cells(filaInicioDatos, colCupo), wsReporte.Cells(ultimaFilaReporte, colCupo)).Value2 = out
        End If
        LogAdd "CUPOS_LOC", "No encontrado", ruta
        cuposClavesCount = 0
        Exit Sub
    End If

    Dim wb As Workbook, ws As Worksheet, rng As Range, h As Object
    Dim sht As Worksheet
    LogAdd "CUPOS_LOC", "Ruta origen", ruta

    Set wb = AbrirLigero(ruta, True)
    If wb Is Nothing Then GoTo SETZERO

    For Each sht In wb.Worksheets
        Set rng = RangoDatosTight(sht, 1, 1)
        If Not rng Is Nothing Then
            Set ws = sht
            Exit For
        End If
    Next sht

    If ws Is Nothing Then GoTo CLOSE_SETZERO

    Set h = Nothing
    Dim rHdr As Long
    For rHdr = 1 To 10
        Set h = HeaderMapCached(ws, rHdr)
        If Not h Is Nothing Then Exit For
    Next rHdr
    If h Is Nothing Then GoTo CLOSE_SETZERO

    Dim cPG As Long, cSpg As Long, cUE As Long, cCupo As Long
    cPG = FirstHdr(h, Array("PG Código numérico", "PG CODIGO NUMERICO", "PG", "PG CÓDIGO NUMÉRICO"))
    cSpg = FirstHdr(h, Array("Spg Código numérico", "SPG CODIGO NUMERICO", "Spg", "SPG CÓDIGO NUMÉRICO"))
    cUE = FirstHdr(h, Array("UE", "UE Código numérico", "UE CODIGO NUMERICO", "UE2"))
    cCupo = FirstHdr(h, Array("Cupo", "Importe", "Importe moneda nacional", "Monto"))

    If cPG * cSpg * cUE * cCupo = 0 Then GoTo CLOSE_SETZERO

    Dim lastRow As Long
    lastRow = ws.Cells(ws.Rows.count, cPG).End(xlUp).row
    If lastRow <= rHdr Then GoTo CLOSE_SETZERO

    Dim arrPGSrc As Variant, arrSPGSrc As Variant, arrUESrc As Variant, arrCupoSrc As Variant
    arrPGSrc = ws.Range(ws.Cells(rHdr + 1, cPG), ws.Cells(lastRow, cPG)).Value2
    arrSPGSrc = ws.Range(ws.Cells(rHdr + 1, cSpg), ws.Cells(lastRow, cSpg)).Value2
    arrUESrc = ws.Range(ws.Cells(rHdr + 1, cUE), ws.Cells(lastRow, cUE)).Value2
    arrCupoSrc = ws.Range(ws.Cells(rHdr + 1, cCupo), ws.Cells(lastRow, cCupo)).Value2

    Dim dict As Object
    Set dict = CreateObject("Scripting.Dictionary")
    dict.CompareMode = vbTextCompare

    Dim i As Long, key As String
    Dim ueKey As String
    Dim pgVal As Long, spgVal As Long
    Dim pgFallback As Boolean, spgFallback As Boolean
    Dim cupoVal As Double, cupoFallback As Boolean
    Dim reportKeys As Object: Set reportKeys = CreateObject("Scripting.Dictionary")
    reportKeys.CompareMode = vbTextCompare
    For i = 1 To n
        key = LocSueldosKey(ArrPG(i, 1), ArrSPG(i, 1), ArrUE(i, 1), "CuposReporte")
        If Len(key) > 0 Then reportKeys(key) = True
    Next i
    Integridad_MarcarFuente "Cupos"
    For i = 1 To UBound(arrPGSrc, 1)
        pgVal = CLngFast(arrPGSrc(i, 1), 0, pgFallback)
        spgVal = CLngFast(arrSPGSrc(i, 1), 0, spgFallback)

        If pgFallback Or spgFallback Then
            Integridad_RegistrarProblema "Loc Sueldos/Cupos fila " & _
                CStr(rHdr + i) & ": PG/SPG invalido."
            LogAdd "LOC_SUELDOS_CUPO", "PG/SPG inválido", _
                   "Fila=" & (rHdr + i) & " | PG=" & SafeShow(arrPGSrc(i, 1)) & _
                   " | SPG=" & SafeShow(arrSPGSrc(i, 1))
            GoTo NextCupoRow
        End If

        If pgVal <> LOC_SUELDOS_PG Or spgVal <> LOC_SUELDOS_SPG Then GoTo NextCupoRow

        ueKey = NormalizeUE_LocSueldos(arrUESrc(i, 1))
        If Len(ueKey) = 0 Then
            Integridad_RegistrarFuenteSegura wsReporte.name, "Cupos", "Cupo", _
                arrCupoSrc(i, 1), False, "UE_VACIA", _
                "Loc Sueldos/Cupos fila " & CStr(rHdr + i)
            LogAdd "LOC_SUELDOS_CUPO", "UE inválida", _
                   "Fila=" & (rHdr + i) & " | UE=" & SafeShow(arrUESrc(i, 1))
            GoTo NextCupoRow
        End If

        key = LocSueldosKey(pgVal, spgVal, ueKey, "CuposFuente")
        If Len(key) = 0 Then
            Integridad_RegistrarFuenteSegura wsReporte.name, "Cupos", "Cupo", _
                arrCupoSrc(i, 1), False, "CLAVE_VACIA", _
                "Loc Sueldos/Cupos fila " & CStr(rHdr + i)
            LogAdd "LOC_SUELDOS_CUPO", "Clave inválida", _
                   "Fila=" & (rHdr + i) & _
                   " | PG=" & SafeShow(arrPGSrc(i, 1)) & _
                   " | SPG=" & SafeShow(arrSPGSrc(i, 1)) & _
                   " | UE=" & SafeShow(arrUESrc(i, 1))
            GoTo NextCupoRow
        End If

        Integridad_RegistrarFuenteSegura wsReporte.name, "Cupos", "Cupo", _
            arrCupoSrc(i, 1), reportKeys.Exists(key), key, _
            "Loc Sueldos/Cupos fila " & CStr(rHdr + i)

        cupoVal = CDblFast(arrCupoSrc(i, 1), 0#, cupoFallback)
        If cupoFallback Then
            LogAdd "LOC_SUELDOS_CUPO", "Valor inválido", _
                   "Fila=" & (rHdr + i) & " | Campo=Cupo | Valor=" & SafeShow(arrCupoSrc(i, 1))
        End If

        If dict.Exists(key) Then
            dict(key) = dict(key) + cupoVal
        Else
            dict.Add key, CDblFast(arrCupoSrc(i, 1))
        End If

NextCupoRow:
    Next i

    For i = 1 To n
        key = LocSueldosKey(ArrPG(i, 1), ArrSPG(i, 1), ArrUE(i, 1), "CuposReporte")
        If Len(key) > 0 And dict.Exists(key) Then
            out(i, 1) = CDbl(dict(key))
        Else
            out(i, 1) = 0#
        End If
    Next i

    If colCupo > 0 Then
        wsReporte.Range(wsReporte.Cells(filaInicioDatos, colCupo), wsReporte.Cells(ultimaFilaReporte, colCupo)).Value2 = out
    End If
    LogAdd "CUPOS_LOC", "Cargados", "Claves=" & dict.count
    cuposClavesCount = dict.count
    wb.Close False
    Exit Sub

CLOSE_SETZERO:
    If Not wb Is Nothing Then wb.Close False
SETZERO:
    If colCupo > 0 Then
        wsReporte.Range(wsReporte.Cells(filaInicioDatos, colCupo), wsReporte.Cells(ultimaFilaReporte, colCupo)).Value2 = out
    End If
    LogAdd "CUPOS_LOC", "Sin datos", ruta
    cuposClavesCount = 0
    Exit Sub

EH:
    On Error Resume Next
    If Not wb Is Nothing Then wb.Close False
    cuposClavesCount = 0
    LogAdd "ERROR", "CargarCuposEnReporte_LocSueldos", Err.Number & " - " & Err.Description
End Sub

Private Function MonthNumberFromHeader_LocSueldos(ByVal header As Variant) As Long
    Dim txt As String
    txt = LCase$(Trim$(NzS(header)))

    Select Case txt
        Case "ene", "enero"
            MonthNumberFromHeader_LocSueldos = 1
        Case "feb", "febrero"
            MonthNumberFromHeader_LocSueldos = 2
        Case "mar", "marzo"
            MonthNumberFromHeader_LocSueldos = 3
        Case "abr", "abril"
            MonthNumberFromHeader_LocSueldos = 4
        Case "may", "mayo"
            MonthNumberFromHeader_LocSueldos = 5
        Case "jun", "junio"
            MonthNumberFromHeader_LocSueldos = 6
        Case "jul", "julio"
            MonthNumberFromHeader_LocSueldos = 7
        Case "ago", "agosto"
            MonthNumberFromHeader_LocSueldos = 8
        Case "set", "sep", "sept", "sept.", "septiembre"
            MonthNumberFromHeader_LocSueldos = 9
        Case "oct", "octubre"
            MonthNumberFromHeader_LocSueldos = 10
        Case "nov", "noviembre"
            MonthNumberFromHeader_LocSueldos = 11
        Case "dic", "diciembre"
            MonthNumberFromHeader_LocSueldos = 12
        Case Else
            MonthNumberFromHeader_LocSueldos = 0
    End Select
End Function

Private Function BuildMonthOffsets_LocSueldos(ByVal ws As Worksheet, _
                                              ByVal headerRow As Long, _
                                              ByVal startCol As Long, _
                                              ByVal endCol As Long) As Object

    Dim d As Object: Set d = CreateObject("Scripting.Dictionary")
    d.CompareMode = vbTextCompare

    If ws Is Nothing Then Set BuildMonthOffsets_LocSueldos = d: Exit Function
    If startCol < 1 Or endCol < startCol Then Set BuildMonthOffsets_LocSueldos = d: Exit Function

    Dim col As Long, headerText As String, monthNum As Long

    For col = startCol To endCol
        headerText = NzS(ws.Cells(headerRow, col).Value2)
        monthNum = MonthNumberFromHeader_LocSueldos(headerText)
        If monthNum >= 1 And monthNum <= 12 Then
            If Not d.Exists(CStr(monthNum)) Then
                d.Add CStr(monthNum), col - startCol + 1
            End If
        End If
    Next col

    Set BuildMonthOffsets_LocSueldos = d
End Function

Private Sub ProcesarEjecucionesPorMes_SinPivot_LocSueldos( _
    wsReporte As Worksheet, _
    filaInicioDatos As Long, _
    ultimaFilaReporte As Long, _
    ByRef fechaReporte As Date, _
    Optional ByVal pRowByKey As Object = Nothing)

    Dim carpetaEjec As String, ultPath As String
    Dim wb As Workbook, ws As Worksheet, rng As Range
    Dim h As Object
    Dim nRows As Long, r As Long
    Dim cPG As Long, cSpg As Long, cUE As Long, cFecha As Long, cImporte As Long, cEstado As Long
    Dim relPG As Long, relSpg As Long, relUE As Long, relFecha As Long, relImporte As Long, relEstado As Long
    Dim ArrPG As Variant, ArrSPG As Variant, ArrUE As Variant, ArrFecha As Variant, ArrImporte As Variant, ArrEstado As Variant
    Dim ArrMesDerived As Variant
    Dim inact As VbMsgBoxResult
    Dim rowByKey As Object
    Dim n As Long
    Dim outArr() As Double
    Dim ueExec As String
    Dim pgFallback As Boolean, spgFallback As Boolean, impFallback As Boolean
    Dim pgVal As Long, spgVal As Long
    Dim importe As Double
    Dim srcRow As Long
    Dim vMes As Long, key As String, iRep As Long
    Dim isOkEstado As Boolean
    Dim monthOffsets As Object
    Dim missingMonthMap As Object
    Dim monthOffset As Long

    If wsReporte Is Nothing Then Err.Raise 9301, , "wsReporte Nothing"
    If filaInicioDatos <= 0 Or ultimaFilaReporte < filaInicioDatos Then Err.Raise 9302, , "Rango inv" & ChrW(225) & "lido"

    n = ultimaFilaReporte - filaInicioDatos + 1
    If n <= 0 Then Exit Sub

    If pRowByKey Is Nothing Then
        Set rowByKey = BuildRowByKey_LocSueldos(wsReporte, filaInicioDatos, ultimaFilaReporte)
    Else
        Set rowByKey = pRowByKey
    End If

    Dim hRep As Object
    Set hRep = HeaderMapCached(wsReporte, 2)
    Dim colEne As Long, colDic As Long, monthCols As Long
    colEne = hdr(hRep, "Ene")
    colDic = hdr(hRep, "Dic")
    If colEne = 0 Or colDic = 0 Then Exit Sub
    monthCols = colDic - colEne + 1
    If monthCols <= 0 Then Exit Sub

    Set monthOffsets = BuildMonthOffsets_LocSueldos(wsReporte, 2, colEne, colDic)
    If monthOffsets Is Nothing Then Exit Sub
    If monthOffsets.count = 0 Then Exit Sub

    Set missingMonthMap = CreateObject("Scripting.Dictionary")
    missingMonthMap.CompareMode = vbTextCompare

    ReDim outArr(1 To n, 1 To monthCols)

    carpetaEjec = PathEjecuciones()
    ultPath = UltimoExcelPorCreacion(carpetaEjec)
    If Len(ultPath) = 0 Then Err.Raise 9303, , "No hay archivo en " & carpetaEjec

    fechaReporte = FileCreationDate(ultPath)
    Set wb = AbrirLigero(ultPath, True)
    Set ws = wb.Sheets(1)

    inact = ResolverProcesarInactivas(REPORTE_LOC_SUELDOS)

    Set rng = RangoDatosTight(ws, 1, 1)
    If rng Is Nothing Then wb.Close False: Err.Raise 9304, , "Sin datos"

    Set h = HeaderMapCached(ws, 1)

    cPG = FirstHdr(h, Array("PG Código numérico", "PG CODIGO NUMERICO", "PG CÓDIGO NUMÉRICO"))
    cSpg = FirstHdr(h, Array("Spg Código numérico", "SPG CODIGO NUMERICO", "SPG CÓDIGO NUMÉRICO"))
    cUE = FirstHdr(h, Array("UE Código numérico", "UE CODIGO NUMERICO", "UE CÓDIGO NUMÉRICO", "UE"))
    cFecha = FirstHdr(h, Array("Fecha valor", "FECHA VALOR", "FECHA"))
    cImporte = FirstHdr(h, Array("Importe moneda nacional", "IMPORTE MONEDA NACIONAL", "IMPORTE", "MONTO"))
    cEstado = FirstHdr(h, Array("Estado", "ESTADO"))

    If cPG * cSpg * cUE * cFecha * cImporte = 0 Then
        wb.Close False
        Err.Raise 9305, , "Faltan columnas clave (Ejecuciones)."
    End If
    Integridad_MarcarFuente "Ejecuciones"

    relPG = cPG - rng.Column + 1
    relSpg = cSpg - rng.Column + 1
    relUE = cUE - rng.Column + 1
    relFecha = cFecha - rng.Column + 1
    relImporte = cImporte - rng.Column + 1
    If cEstado > 0 Then relEstado = cEstado - rng.Column + 1

    Dim topRow As Long, botRow As Long
    topRow = rng.row
    botRow = rng.row + rng.Rows.count - 1

    ArrPG = ws.Range(ws.Cells(topRow, cPG), ws.Cells(botRow, cPG)).Value2
    ArrSPG = ws.Range(ws.Cells(topRow, cSpg), ws.Cells(botRow, cSpg)).Value2
    ArrUE = ws.Range(ws.Cells(topRow, cUE), ws.Cells(botRow, cUE)).Value2
    ArrFecha = ws.Range(ws.Cells(topRow, cFecha), ws.Cells(botRow, cFecha)).Value2
    ArrImporte = ws.Range(ws.Cells(topRow, cImporte), ws.Cells(botRow, cImporte)).Value2
    If cEstado > 0 Then ArrEstado = ws.Range(ws.Cells(topRow, cEstado), ws.Cells(botRow, cEstado)).Value2

    nRows = rng.Rows.count
    If nRows < 2 Then wb.Close False: GoTo VOLCAR

    ReDim ArrMesDerived(1 To nRows, 1 To 1)
    Dim monthCache As Object: Set monthCache = CreateObject("Scripting.Dictionary")
    monthCache.CompareMode = vbTextCompare

    Dim rr As Long, fv As Variant, keyMes As String, mm As Long
    For rr = 2 To nRows
        fv = ArrFecha(rr, 1)
        If IsDate(fv) Then
            mm = Month(CDate(fv))
        ElseIf IsNumeric(fv) Then
            mm = Month(CDate(CDbl(fv)))
        Else
            keyMes = CStr(fv)
            If monthCache.Exists(keyMes) Then
                mm = monthCache(keyMes)
            Else
                mm = TryGetMonth(fv)
                monthCache.Add keyMes, mm
            End If
        End If
        ArrMesDerived(rr, 1) = mm
    Next rr

    For r = 2 To nRows
        srcRow = topRow + r - 1
        pgVal = CLngFast(ArrPG(r, 1), 0, pgFallback)
        spgVal = CLngFast(ArrSPG(r, 1), 0, spgFallback)

        If pgFallback Or spgFallback Then
            LogAdd "LOC_SUELDOS_EJEC", "PG/SPG inválido", _
                   "Fila=" & srcRow & " | PG=" & SafeShow(ArrPG(r, 1)) & _
                   " | SPG=" & SafeShow(ArrSPG(r, 1))
            GoTo NextEjecRow
        End If

        If pgVal = LOC_SUELDOS_PG And spgVal = LOC_SUELDOS_SPG Then
            If relEstado > 0 Then
                isOkEstado = (inact = vbYes) Or (CStr(ArrEstado(r, 1)) = ITEM_ACTIVA)
            Else
                isOkEstado = True
            End If

            If isOkEstado Then
                vMes = ArrMesDerived(r, 1)
                If vMes >= 1 And vMes <= 12 Then
                    importe = CDblFast(ArrImporte(r, 1), 0#, impFallback)
                    If impFallback Then
                        Integridad_RegistrarProblema "Loc Sueldos/Ejecuciones fila " & CStr(srcRow) & _
                            ": importe no numerico [" & SafeShow(ArrImporte(r, 1)) & "]"
                        GoTo NextEjecRow
                    End If
                    ueExec = NormalizeUE_LocSueldos(ArrUE(r, 1))
                    If Len(ueExec) = 0 Then
                        LogAdd "LOC_SUELDOS_EJEC", "UE inválida", _
                               "Fila=" & srcRow & " | UE=" & SafeShow(ArrUE(r, 1))
                        Integridad_RegistrarFuente wsReporte.name, "Ejecuciones", _
                            Integridad_MesHeader(vMes), importe, False, "UE_VACIA"
                        GoTo NextEjecRow
                    End If

                    key = LocSueldosKey(pgVal, spgVal, ueExec, "Ejecuciones")
                    If Len(key) = 0 Then
                        LogAdd "LOC_SUELDOS_EJEC", "Clave inválida", _
                               "Fila=" & srcRow & _
                               " | PG=" & SafeShow(ArrPG(r, 1)) & _
                               " | SPG=" & SafeShow(ArrSPG(r, 1)) & _
                               " | UE=" & SafeShow(ArrUE(r, 1))
                        Integridad_RegistrarFuente wsReporte.name, "Ejecuciones", _
                            Integridad_MesHeader(vMes), importe, False, "CLAVE_VACIA"
                    ElseIf rowByKey.Exists(key) Then
                        iRep = rowByKey(key)
                        If vMes >= 1 And vMes <= 12 Then
                            If monthOffsets.Exists(CStr(vMes)) Then
                                monthOffset = CLng(monthOffsets(CStr(vMes)))
                                If monthOffset >= LBound(outArr, 2) And monthOffset <= UBound(outArr, 2) Then
                                    outArr(iRep, monthOffset) = outArr(iRep, monthOffset) + importe
                                    Integridad_RegistrarFuente wsReporte.name, "Ejecuciones", _
                                        Integridad_MesHeader(vMes), importe, True, key
                                Else
                                    Integridad_RegistrarFuente wsReporte.name, "Ejecuciones", _
                                        Integridad_MesHeader(vMes), importe, False, key & "|OFFSET_INVALIDO"
                                End If
                            Else
                                Integridad_RegistrarFuente wsReporte.name, "Ejecuciones", _
                                    Integridad_MesHeader(vMes), importe, False, key & "|MES_SIN_COLUMNA"
                                If Not missingMonthMap.Exists(CStr(vMes)) Then
                                    LogAdd "LOC_SUELDOS_EJEC", "Mes sin columna", _
                                           "Mes=" & vMes & " | PG=" & SafeShow(ArrPG(r, 1)) & _
                                           " | SPG=" & SafeShow(ArrSPG(r, 1))
                                    missingMonthMap.Add CStr(vMes), True
                                End If
                            End If
                        End If
                    Else
                        Integridad_RegistrarFuente wsReporte.name, "Ejecuciones", _
                            Integridad_MesHeader(vMes), importe, False, key
                    End If
                Else
                    Integridad_RegistrarProblema "Loc Sueldos/Ejecuciones fila " & CStr(srcRow) & _
                        ": fecha o mes invalido [" & SafeShow(ArrFecha(r, 1)) & "]"
                End If
            End If
        End If

NextEjecRow:
    Next r

VOLCAR:
    If colEne > 0 And colDic > 0 Then
        wsReporte.Range(wsReporte.Cells(filaInicioDatos, colEne), wsReporte.Cells(ultimaFilaReporte, colDic)).Value2 = outArr
    End If
    wb.Close False
End Sub

Private Sub ProcesarCompromisosAcumulado_SinPivot_LocSueldos( _
    wsReporte As Worksheet, _
    filaInicioDatos As Long, _
    ultimaFilaReporte As Long, _
    ByRef fechaCompromisos As Date, _
    Optional ByVal pRowByKey As Object = Nothing)

    Dim carpeta As String, ultPath As String
    Dim wb As Workbook, ws As Worksheet, rng As Range
    Dim h As Object
    Dim cPG As Long, cSpg As Long, cUE As Long, cValor As Long, cEstado As Long
    Dim relPG As Long, relSpg As Long, relUE As Long, relValor As Long, relEstado As Long
    Dim pg As Variant, spg As Variant, ue As Variant, val As Variant, EST As Variant
    Dim nRows As Long, r As Long, n As Long
    Dim rowByKey As Object
    Dim outComp() As Double
    Dim inact As VbMsgBoxResult
    Dim key As String, iRep As Long, isOkEstado As Boolean
    Dim ueComp As String
    Dim srcRow As Long

    If wsReporte Is Nothing Then Err.Raise 9401, , "wsReporte Nothing"
    If filaInicioDatos <= 0 Or ultimaFilaReporte < filaInicioDatos Then Err.Raise 9402, , "Rango inv" & ChrW(225) & "lido"

    n = ultimaFilaReporte - filaInicioDatos + 1
    If n <= 0 Then Exit Sub

    If pRowByKey Is Nothing Then
        Set rowByKey = BuildRowByKey_LocSueldos(wsReporte, filaInicioDatos, ultimaFilaReporte)
    Else
        Set rowByKey = pRowByKey
    End If

    Dim hRep As Object
    Set hRep = HeaderMapCached(wsReporte, 2)
    Dim colComprometido As Long
    colComprometido = hdr(hRep, "Comprometido")
    If colComprometido = 0 Then Exit Sub

    ReDim outComp(1 To (ultimaFilaReporte - filaInicioDatos + 1), 1 To 1)

    carpeta = PathCompromisos()
    ultPath = UltimoExcelPorCreacion(carpeta, 15#)
    If Len(ultPath) = 0 Then Err.Raise 9403, , "No hay archivo compromisos"

    fechaCompromisos = FileDateTime(ultPath)
    Set wb = AbrirLigero(ultPath, True)
    Set ws = wb.Sheets(1)

    inact = ResolverProcesarInactivas(REPORTE_LOC_SUELDOS)

    Set rng = RangoDatosTight(ws, 1, 1)
    If rng Is Nothing Then wb.Close False: Err.Raise 9404, , "Sin datos compromisos"

    Set h = HeaderMapCached(ws, 1)

    cPG = FirstHdr(h, Array("PG Código numérico", "PG CODIGO NUMERICO", "PG CÓDIGO NUMÉRICO"))
    cSpg = FirstHdr(h, Array("Spg Código numérico", "SPG CODIGO NUMERICO", "SPG CÓDIGO NUMÉRICO"))
    cUE = FirstHdr(h, Array("UE Código numérico", "UE CODIGO NUMERICO", "UE CÓDIGO NUMÉRICO", "UE"))
    cValor = FirstHdr(h, Array("Importe moneda nacional", "IMPORTE MONEDA NACIONAL", "Importe", "Monto"))
    cEstado = FirstHdr(h, Array("Estado", "ESTADO"))

    If cPG * cSpg * cUE * cValor = 0 Then
        wb.Close False
        Err.Raise 9405, , "Faltan columnas clave (Compromisos)."
    End If
    Integridad_MarcarFuente "Compromisos"

    relPG = cPG - rng.Column + 1
    relSpg = cSpg - rng.Column + 1
    relUE = cUE - rng.Column + 1
    relValor = cValor - rng.Column + 1
    If cEstado > 0 Then relEstado = cEstado - rng.Column + 1

    nRows = rng.Rows.count
    If nRows < 2 Then wb.Close False: GoTo VOLCAR

    Dim topRow As Long, botRow As Long
    topRow = rng.row
    botRow = rng.row + rng.Rows.count - 1

    pg = ws.Range(ws.Cells(topRow, cPG), ws.Cells(botRow, cPG)).Value2
    spg = ws.Range(ws.Cells(topRow, cSpg), ws.Cells(botRow, cSpg)).Value2
    ue = ws.Range(ws.Cells(topRow, cUE), ws.Cells(botRow, cUE)).Value2
    val = ws.Range(ws.Cells(topRow, cValor), ws.Cells(botRow, cValor)).Value2
    If cEstado > 0 Then EST = ws.Range(ws.Cells(topRow, cEstado), ws.Cells(botRow, cEstado)).Value2

    For r = 2 To nRows
        Dim pgNum As Double, spgNum As Double
        Dim importe As Double
        Dim pgError As Boolean, spgError As Boolean, impError As Boolean

        pgNum = CDblFast(pg(r, 1), 0#, pgError)
        spgNum = CDblFast(spg(r, 1), 0#, spgError)
        importe = CDblFast(val(r, 1), 0#, impError)

        If pgError Or spgError Or impError Then
            LogAdd "COMP_LOC_SUELDOS", "Fila omitida por overflow/no numerico", _
                   "UE=" & SafeShow(ue(r, 1)) & " | PG=" & SafeShow(pg(r, 1)) & _
                   " | SPG=" & SafeShow(spg(r, 1)) & " | Importe=" & SafeShow(val(r, 1))
            Integridad_RegistrarProblema "Loc Sueldos/Compromisos fila " & CStr(topRow + r - 1) & _
                ": PG, SPG o importe no numerico"
            GoTo NextR
        End If

        If pgNum = LOC_SUELDOS_PG And spgNum = LOC_SUELDOS_SPG Then
            If relEstado > 0 Then
                isOkEstado = (inact = vbYes) Or (CStr(EST(r, 1)) = ITEM_ACTIVA)
            Else
                isOkEstado = True
            End If

            If isOkEstado Then
                ueComp = NormalizeUE_LocSueldos(ue(r, 1))
                srcRow = topRow + r - 1
                If Len(ueComp) = 0 Then
                    LogAdd "LOC_SUELDOS_COMP", "UE inválida", _
                           "Fila=" & srcRow & " | UE=" & SafeShow(ue(r, 1))
                    Integridad_RegistrarFuente wsReporte.name, "Compromisos", _
                        "Comprometido", importe, False, "UE_VACIA"
                    GoTo NextR
                End If

                key = LocSueldosKey(pgNum, spgNum, ueComp, "Compromisos")
                If Len(key) = 0 Then
                    LogAdd "LOC_SUELDOS_COMP", "Clave inválida", _
                           "Fila=" & srcRow & _
                           " | PG=" & SafeShow(pg(r, 1)) & _
                           " | SPG=" & SafeShow(spg(r, 1)) & _
                           " | UE=" & SafeShow(ue(r, 1))
                    Integridad_RegistrarFuente wsReporte.name, "Compromisos", _
                        "Comprometido", importe, False, "CLAVE_VACIA"
                    GoTo NextR
                End If

                If rowByKey.Exists(key) Then
                    iRep = CLng(rowByKey(key))
                    outComp(iRep, 1) = outComp(iRep, 1) + importe
                    Integridad_RegistrarFuente wsReporte.name, "Compromisos", _
                        "Comprometido", importe, True, key
                Else
                    Integridad_RegistrarFuente wsReporte.name, "Compromisos", _
                        "Comprometido", importe, False, key
                End If
            End If
        End If
NextR:
    Next r

VOLCAR:
    If colComprometido > 0 Then
        wsReporte.Range(wsReporte.Cells(filaInicioDatos, colComprometido), wsReporte.Cells(ultimaFilaReporte, colComprometido)).Value2 = outComp
    End If
    wb.Close False

    RecalcularDerivadosReporte_LocSueldos wsReporte, filaInicioDatos, ultimaFilaReporte
    RecalcularFilaTotales_LocSueldos wsReporte
End Sub

Private Function ParseDoubleWithLog(ByVal rawVal As Variant, ByRef hadFallback As Boolean) As Double
    hadFallback = False

    If IsError(rawVal) Or IsNull(rawVal) Then
        hadFallback = True
        ParseDoubleWithLog = 0#
        Exit Function
    End If

    Dim s As String
    s = Trim$(CStr(rawVal))
    If Len(s) = 0 Then
        hadFallback = True
        ParseDoubleWithLog = 0#
        Exit Function
    End If

    ParseDoubleWithLog = CDblFast(rawVal, 0#, hadFallback)
End Function

Private Sub RecalcularDerivadosReporte_LocSueldos(ByVal ws As Worksheet, _
                                                  ByVal firstRow As Long, _
                                                  ByVal lastRow As Long)
    If ws Is Nothing Then Exit Sub
    If lastRow < firstRow Then Exit Sub

    Dim n As Long, i As Long, j As Long
    Dim arrMeses As Variant, arrAsignado As Variant, arrCupo As Variant, arrComp As Variant
    ' Arrays de salida TIPADOS (evita coerción a Integer)
    Dim arrAcum() As Double, arrAcVsComp() As Double
    Dim arrCredDisp() As Double, arrSaldo() As Double, arrPctEjec() As Double
    Dim sumMes As Double, asignado As Double, cupo As Double, comp As Double

    n = lastRow - firstRow + 1

    arrMeses = ws.Range(ws.Cells(firstRow, 7), ws.Cells(lastRow, 18)).Value2  ' Ene..Dic
    arrAsignado = ws.Range(ws.Cells(firstRow, 5), ws.Cells(lastRow, 5)).Value2 ' Asignado
    arrCupo = ws.Range(ws.Cells(firstRow, 6), ws.Cells(lastRow, 6)).Value2      ' Cupo
    arrComp = ws.Range(ws.Cells(firstRow, 21), ws.Cells(lastRow, 21)).Value2  ' Comprometido

    ReDim arrAcum(1 To n, 1 To 1)
    ReDim arrAcVsComp(1 To n, 1 To 1)
    ReDim arrCredDisp(1 To n, 1 To 1)
    ReDim arrSaldo(1 To n, 1 To 1)
    ReDim arrPctEjec(1 To n, 1 To 1)

    For i = 1 To n
        sumMes = 0#
        For j = 1 To 12
            If IsNumeric(arrMeses(i, j)) Then sumMes = sumMes + CDbl(arrMeses(i, j))
        Next j

        asignado = 0#: If IsNumeric(arrAsignado(i, 1)) Then asignado = CDbl(arrAsignado(i, 1))
        cupo = 0#: If IsNumeric(arrCupo(i, 1)) Then cupo = CDbl(arrCupo(i, 1))
        comp = 0#: If IsNumeric(arrComp(i, 1)) Then comp = CDbl(arrComp(i, 1))

        arrAcum(i, 1) = sumMes
        arrAcVsComp(i, 1) = sumMes - comp
        arrCredDisp(i, 1) = asignado - comp
        arrSaldo(i, 1) = cupo - sumMes

        If cupo <> 0# Then
            arrPctEjec(i, 1) = sumMes / cupo
        Else
            arrPctEjec(i, 1) = 0#
        End If
    Next i

    ws.Range(ws.Cells(firstRow, 19), ws.Cells(lastRow, 19)).Value2 = arrAcum
    ws.Range(ws.Cells(firstRow, 22), ws.Cells(lastRow, 22)).Value2 = arrAcVsComp
    ws.Range(ws.Cells(firstRow, 23), ws.Cells(lastRow, 23)).Value2 = arrCredDisp
    ws.Range(ws.Cells(firstRow, 24), ws.Cells(lastRow, 24)).Value2 = arrSaldo
    ws.Range(ws.Cells(firstRow, 25), ws.Cells(lastRow, 25)).Value2 = arrPctEjec

    ws.Range(ws.Cells(firstRow, 19), ws.Cells(lastRow, 24)).NumberFormat = "#,##0.00"
    ws.Range(ws.Cells(firstRow, 25), ws.Cells(lastRow, 25)).NumberFormat = "0.00%"
End Sub

Private Function SumRangeDouble(ByVal rng As Range) As Double
    On Error GoTo Fail
    If rng Is Nothing Then Exit Function
    SumRangeDouble = CDbl(Application.Sum(rng))
    Exit Function
Fail:
    SumRangeDouble = 0#
    Err.Clear
End Function

Private Sub ActualizarTotalesReporte_LocSueldos(ByVal ws As Worksheet, _
                                                ByVal filaInicioDatos As Long, _
                                                ByVal ultimaFilaReporte As Long)

    If ws Is Nothing Then Exit Sub

    Dim filaTotales As Long
    filaTotales = ultimaFilaReporte + 1
    If filaTotales <= 0 Then Exit Sub

    Dim hRep As Object
    Set hRep = HeaderMapCached(ws, 2)
    If hRep Is Nothing Then Exit Sub

    Dim colAsignado As Long, colCupo As Long, colEjecAcum As Long
    Dim colAfectado As Long, colComprometido As Long, colCompNoLiq As Long
    Dim colCredDisp As Long, colSaldo As Long, colPctEjec As Long
    Dim colEne As Long, colDic As Long

    colAsignado = hdr(hRep, "Asignado")
    colCupo = hdr(hRep, "Cupo")
    colEjecAcum = hdr(hRep, "Ejec Acum")
    colAfectado = hdr(hRep, "Afectado")
    colComprometido = hdr(hRep, "Comprometido")
    colCompNoLiq = hdr(hRep, "Comp no liq")
    colCredDisp = hdr(hRep, "Cred Disp")
    colSaldo = hdr(hRep, "Saldo")
    colPctEjec = hdr(hRep, "% Ejec")
    colEne = hdr(hRep, "Ene")
    colDic = hdr(hRep, "Dic")

    Dim hayDatos As Boolean
    hayDatos = (filaInicioDatos > 0 And ultimaFilaReporte >= filaInicioDatos)

    Dim totalAsignado As Double, totalCupo As Double, totalEjecAcum As Double
    Dim totalAfectado As Double, totalComprometido As Double, totalCompNoLiq As Double
    Dim totalCredDisp As Double, totalSaldo As Double, totalMes As Double
    Dim rngTot As Range
    Dim i As Long
    Dim fmtTotales As String

    fmtTotales = "#,##0"

    totalAsignado = 0#: totalCupo = 0#: totalEjecAcum = 0#
    totalAfectado = 0#: totalComprometido = 0#: totalCompNoLiq = 0#
    totalCredDisp = 0#: totalSaldo = 0#

    If hayDatos Then
        If colAsignado > 0 Then
            Set rngTot = ws.Range(ws.Cells(filaInicioDatos, colAsignado), ws.Cells(ultimaFilaReporte, colAsignado))
            totalAsignado = SumRangeDouble(rngTot)
            ws.Cells(filaTotales, colAsignado).Value2 = totalAsignado
            ws.Cells(filaTotales, colAsignado).NumberFormat = fmtTotales
        End If

        If colCupo > 0 Then
            Set rngTot = ws.Range(ws.Cells(filaInicioDatos, colCupo), ws.Cells(ultimaFilaReporte, colCupo))
            totalCupo = SumRangeDouble(rngTot)
            ws.Cells(filaTotales, colCupo).Value2 = totalCupo
            ws.Cells(filaTotales, colCupo).NumberFormat = fmtTotales
        End If

        If colEjecAcum > 0 Then
            Set rngTot = ws.Range(ws.Cells(filaInicioDatos, colEjecAcum), ws.Cells(ultimaFilaReporte, colEjecAcum))
            totalEjecAcum = SumRangeDouble(rngTot)
            ws.Cells(filaTotales, colEjecAcum).Value2 = totalEjecAcum
            ws.Cells(filaTotales, colEjecAcum).NumberFormat = fmtTotales
        End If

        If colAfectado > 0 Then
            Set rngTot = ws.Range(ws.Cells(filaInicioDatos, colAfectado), ws.Cells(ultimaFilaReporte, colAfectado))
            totalAfectado = SumRangeDouble(rngTot)
            ws.Cells(filaTotales, colAfectado).Value2 = totalAfectado
            ws.Cells(filaTotales, colAfectado).NumberFormat = fmtTotales
        End If

        If colComprometido > 0 Then
            Set rngTot = ws.Range(ws.Cells(filaInicioDatos, colComprometido), ws.Cells(ultimaFilaReporte, colComprometido))
            totalComprometido = SumRangeDouble(rngTot)
            ws.Cells(filaTotales, colComprometido).Value2 = totalComprometido
            ws.Cells(filaTotales, colComprometido).NumberFormat = fmtTotales
        End If

        If colCompNoLiq > 0 Then
            Set rngTot = ws.Range(ws.Cells(filaInicioDatos, colCompNoLiq), ws.Cells(ultimaFilaReporte, colCompNoLiq))
            totalCompNoLiq = SumRangeDouble(rngTot)
            ws.Cells(filaTotales, colCompNoLiq).Value2 = totalCompNoLiq
            ws.Cells(filaTotales, colCompNoLiq).NumberFormat = fmtTotales
        End If

        If colCredDisp > 0 Then
            Set rngTot = ws.Range(ws.Cells(filaInicioDatos, colCredDisp), ws.Cells(ultimaFilaReporte, colCredDisp))
            totalCredDisp = SumRangeDouble(rngTot)
            ws.Cells(filaTotales, colCredDisp).Value2 = totalCredDisp
            ws.Cells(filaTotales, colCredDisp).NumberFormat = fmtTotales
        End If

        If colEne > 0 And colDic >= colEne Then
            For i = colEne To colDic
                Set rngTot = ws.Range(ws.Cells(filaInicioDatos, i), ws.Cells(ultimaFilaReporte, i))
                totalMes = SumRangeDouble(rngTot)
                ws.Cells(filaTotales, i).Value2 = totalMes
                ws.Cells(filaTotales, i).NumberFormat = fmtTotales
            Next i
        End If

        If colSaldo > 0 Then
            totalSaldo = totalCupo - totalEjecAcum
            ws.Cells(filaTotales, colSaldo).Value2 = totalSaldo
            ws.Cells(filaTotales, colSaldo).NumberFormat = fmtTotales
        End If

        If colPctEjec > 0 Then
            If totalCupo <> 0# Then
                ws.Cells(filaTotales, colPctEjec).Value2 = totalEjecAcum / totalCupo
            Else
                ws.Cells(filaTotales, colPctEjec).Value2 = 0#
            End If
        End If
    Else
        If colAsignado > 0 Then
            ws.Cells(filaTotales, colAsignado).Value2 = 0#
            ws.Cells(filaTotales, colAsignado).NumberFormat = fmtTotales
        End If
        If colCupo > 0 Then
            ws.Cells(filaTotales, colCupo).Value2 = 0#
            ws.Cells(filaTotales, colCupo).NumberFormat = fmtTotales
        End If
        If colEjecAcum > 0 Then
            ws.Cells(filaTotales, colEjecAcum).Value2 = 0#
            ws.Cells(filaTotales, colEjecAcum).NumberFormat = fmtTotales
        End If
        If colAfectado > 0 Then
            ws.Cells(filaTotales, colAfectado).Value2 = 0#
            ws.Cells(filaTotales, colAfectado).NumberFormat = fmtTotales
        End If
        If colComprometido > 0 Then
            ws.Cells(filaTotales, colComprometido).Value2 = 0#
            ws.Cells(filaTotales, colComprometido).NumberFormat = fmtTotales
        End If
        If colCompNoLiq > 0 Then
            ws.Cells(filaTotales, colCompNoLiq).Value2 = 0#
            ws.Cells(filaTotales, colCompNoLiq).NumberFormat = fmtTotales
        End If
        If colCredDisp > 0 Then
            ws.Cells(filaTotales, colCredDisp).Value2 = 0#
            ws.Cells(filaTotales, colCredDisp).NumberFormat = fmtTotales
        End If
        If colSaldo > 0 Then
            ws.Cells(filaTotales, colSaldo).Value2 = 0#
            ws.Cells(filaTotales, colSaldo).NumberFormat = fmtTotales
        End If
        If colEne > 0 And colDic >= colEne Then
            For i = colEne To colDic
                ws.Cells(filaTotales, i).Value2 = 0#
                ws.Cells(filaTotales, i).NumberFormat = fmtTotales
            Next i
        End If
        If colPctEjec > 0 Then ws.Cells(filaTotales, colPctEjec).Value2 = 0#
    End If

    If colPctEjec > 0 Then ws.Cells(filaTotales, colPctEjec).NumberFormat = "0.00%"
End Sub

Private Sub RecalcularFilaTotales_LocSueldos(ByVal ws As Worksheet)
    If ws Is Nothing Then Exit Sub

    Dim nm As name, filaTot As Long
    On Error Resume Next
    Set nm = ws.names("FilaTotales")
    On Error GoTo 0
    If nm Is Nothing Then Exit Sub

    On Error Resume Next
    filaTot = nm.RefersToRange.row
    On Error GoTo 0
    If filaTot < 1 Then Exit Sub

    Dim filaInicioDatos As Long
    filaInicioDatos = 3
    Dim ultimaFilaReporte As Long
    ultimaFilaReporte = filaTot - 1

    ActualizarTotalesReporte_LocSueldos ws, filaInicioDatos, ultimaFilaReporte
End Sub

Private Sub Paso5_FinYGuardar_LocSueldos(ByVal wsReporte As Worksheet, _
                                          ByVal filaInicioDatos As Long, _
                                          ByVal ultimaFilaReporte As Long, _
                                          ByVal fechaReporte As Date)

    AgregarCuadroResumenEjecucion_LocSueldos wsReporte, filaInicioDatos, ultimaFilaReporte, fechaReporte
    GuardarReporteLocSueldos wsReporte, fechaReporte
End Sub

Private Sub AgregarCuadroResumenEjecucion_LocSueldos( _
    wsReporte As Worksheet, _
    filaInicioDatos As Long, _
    ultimaFilaReporte As Long, _
    ByVal fechaReporte As Date)

    If wsReporte Is Nothing Then Exit Sub
    If filaInicioDatos <= 0 Or ultimaFilaReporte < filaInicioDatos Then Exit Sub

    Dim anio As Long, inicioAnio As Date, inicioSiguiente As Date
    Dim diasTot As Long, diasTrans As Long, pctLineal As Double
    Dim filaTotales As Long, r0 As Long
    Dim celLinea As Range, rngEjec As Range
    Dim hRep As Object
    Dim colPct As Long, colLabelStart As Long, colLabelEnd As Long

    anio = Year(fechaReporte)
    inicioAnio = DateSerial(anio, 1, 1)
    inicioSiguiente = DateSerial(anio + 1, 1, 1)
    diasTot = inicioSiguiente - inicioAnio
    diasTrans = DateDiff("d", inicioAnio, fechaReporte) + 1
    If diasTot <= 0 Then Exit Sub
    pctLineal = diasTrans / diasTot

    Set hRep = HeaderMapCached(wsReporte, 2)
    colPct = hdr(hRep, "% Ejec")
    If colPct = 0 Then Exit Sub

    filaTotales = ultimaFilaReporte + 1
    r0 = filaTotales + 2
    colLabelStart = Application.Max(1, colPct - 2)
    colLabelEnd = colPct - 1
    If colLabelEnd < colLabelStart Then colLabelEnd = colLabelStart

    With wsReporte
        If colLabelEnd >= colLabelStart Then
            .Range(.Cells(r0 + 0, colLabelStart), .Cells(r0 + 0, colLabelEnd)).Merge
            .Range(.Cells(r0 + 1, colLabelStart), .Cells(r0 + 1, colLabelEnd)).Merge
            .Range(.Cells(r0 + 2, colLabelStart), .Cells(r0 + 2, colLabelEnd)).Merge
        End If

        .Cells(r0 + 0, colLabelStart).Value2 = "Ejec. lineal"
        .Cells(r0 + 1, colLabelStart).Value2 = "Ejec. real"
        .Cells(r0 + 2, colLabelStart).Value2 = "Diferencia"

        .Cells(r0 + 0, colPct).Value2 = pctLineal
        .Cells(r0 + 1, colPct).formula = "=" & .Cells(filaTotales, colPct).Address(False, False)
        .Cells(r0 + 2, colPct).formula = "=" & .Cells(r0 + 0, colPct).Address(False, False) & _
                                        "-" & .Cells(r0 + 1, colPct).Address(False, False)

        .Range(.Cells(r0, colPct), .Cells(r0 + 2, colPct)).NumberFormat = "0.00%"

        With .Range(.Cells(r0, colLabelStart), .Cells(r0 + 2, colPct))
            .Font.name = "Calibri": .Font.Size = 10
            .Borders(xlEdgeLeft).Weight = xlThin
            .Borders(xlEdgeTop).Weight = xlThin
            .Borders(xlEdgeBottom).Weight = xlThin
            .Borders(xlEdgeRight).Weight = xlThin
            .Borders(xlInsideVertical).Weight = xlThin
            .Borders(xlInsideHorizontal).Weight = xlThin
        End With

        .Range(.Cells(r0, colLabelStart), .Cells(r0 + 2, colLabelEnd)).Interior.Color = RGB(230, 230, 230)

        Set celLinea = .Cells(r0, colPct)
        Set rngEjec = .Range(.Cells(filaInicioDatos, colPct), .Cells(ultimaFilaReporte, colPct))

        If rngEjec.FormatConditions.count > 0 Then rngEjec.FormatConditions.Delete

        With rngEjec.FormatConditions.Add(Type:=xlExpression, _
            Formula1:="=" & rngEjec.Cells(1, 1).Address(False, False) & ">" & celLinea.Address(True, True))
            .Interior.Color = RGB(255, 192, 0)
        End With
    End With

    LogAdd "LOC_SUELDOS_FIN", "Linea", "MesCorte=" & Month(fechaReporte) & " | PctLineal=" & Format(pctLineal, "0.00%")
End Sub

Private Sub GuardarReporteLocSueldos(wsReporte As Worksheet, ByVal fechaReporte As Date)
    If wsReporte Is Nothing Then Exit Sub

    Dim t0 As Double: t0 = Timer
    Dim usuarioActual As String
    usuarioActual = Environ$("Username")

    EscribirFechaReporteVisible wsReporte, fechaReporte, "A1:F1"

    Dim carpetaBase As String, rutaMes As String, nombreArchivo As String
    Dim wb As Workbook: Set wb = wsReporte.parent
    carpetaBase = PathReportesGenerados()
    rutaMes = CombinePathsStrict(carpetaBase, Format(fechaReporte, "mm-yyyy"))
    EnsureFolder carpetaBase
    EnsureFolder rutaMes
    nombreArchivo = NombreArchivoReporteSeguimiento("Reporte_Loc_Sueldos", fechaReporte, ".xlsx")

    RecalcularFilaTotales_LocSueldos wsReporte
    AutoFitSeguroReporte wsReporte

    On Error Resume Next
    wsReporte.Activate
    wsReporte.parent.Windows(1).ScrollRow = 1
    wsReporte.parent.Windows(1).ScrollColumn = 1
    On Error GoTo 0

    Application.DisplayAlerts = False
    Dim rutaGuardado As String
    rutaGuardado = CombinePathsStrict(rutaMes, nombreArchivo)
    SaveReportWorkbook wb, rutaGuardado, "Loc Sueldos", "Loc_Sueldos"
    Application.DisplayAlerts = True

    LogAdd "GUARDAR", "LOC Sueldos", "Usuario=" & usuarioActual & " | Ruta=" & rutaGuardado & " | Tiempo=" & DuracionTexto(Timer - t0)

    wb.Close saveChanges:=False
End Sub

' ================================
'  REPORTE: GASTOS ESTRATGICOS
'  - Sin Cupos
'  - Filtro Asignados/Ejec/Comp: PG=2, SPG=93
'  - Clave: PG-Spg-Rubro-R.Aux-UE2-Proy
' ================================

' ============
' PUNTO DE ENTRADA
' ============

Public Sub GenerarReporteGastosEstrategicos()
    Dim prevCalc As XlCalculation, prevScr As Boolean, prevEv As Boolean
    Dim prevStatusBar As Variant, t0 As Double: t0 = Timer
    Dim wsValores As Worksheet, wsRep As Worksheet
    Dim firstRow As Long, lastRow As Long
    Dim fechaEjec As Date, fechaComp As Date

    InitReportContext True
    Integridad_IniciarReporte "Gastos Estrategicos"
    Dim wbAsig As Workbook, wbEjec As Workbook
    Set wbAsig = OpenAsignadosWB()
    Set wbEjec = OpenEjecucionesWB()

    prevCalc = Application.Calculation
    prevScr = Application.ScreenUpdating
    prevEv = Application.EnableEvents
    prevStatusBar = Application.StatusBar
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual

    Set gLogBook = Nothing

    ' >>> FIX: Inicializar el log **adjuntndolo** a un libro temporal
    ' (de esta forma, todos los LogAdd desde ac quedarn en memoria
    ' y luego se migrarn al libro final cuando exista):
    LogInitLegacy GetLogWorkbookLite()

    LogAdd "INICIO", "GenerarReporteGastosEstrategicos"

    On Error GoTo EH

    ClearHeaderMapCache
    If Not gSilent Then gTieneDecisionInactivas = False
    If gSilent Then gProcesarInactivas = gDefaultInactivas: gTieneDecisionInactivas = True

    LogPasoStart "PASO 1", "Valores base (Asignado/Afectado)"
    Paso1_GE_PrepararDatosBase wsValores
    If wsValores Is Nothing Then GoTo FIN
    LogPasoEnd "PASO 1", "OK"

    Dim wbRep As Workbook
    Set wbRep = Application.Workbooks.Add(xlWBATWorksheet)

    ' >>> FIX: Migrar el log acumulado al reporte y dejarlo como destino

    LogAdd "LOG", "Migrado el log al reporte; se seguir escribiendo aqu"

    On Error Resume Next: FormatearHojaLog Nothing: On Error GoTo 0

    Dim map As Object
    LogPasoStart "PASO 2", "Crear reporte y volcar base"
    Paso2_GE_CrearReporte wsValores, wsRep, firstRow, lastRow, wbRep, map
    If wsRep Is Nothing Then GoTo FIN
    LogPasoEnd "PASO 2", "Filas=" & (lastRow - firstRow + 1)

    LogPasoStart "PASO 3", "Ejecuciones por mes"
    If map Is Nothing Then Set map = BuildRowByKey_GE(wsRep, firstRow, lastRow)
    ProcesarEjecucionesPorMes_SinPivot_GE wsRep, firstRow, lastRow, fechaEjec, map
    LogPasoEnd "PASO 3", "Fecha=" & Format(fechaEjec, "dd/mm/yyyy")

    Dim compromisosArr As Variant
    LogPasoStart "PASO 4", "Compromisos acumulados"
    ProcesarCompromisosAcumulado_SinPivot_GE wsRep, firstRow, lastRow, fechaComp, map, compromisosArr
    LogPasoEnd "PASO 4", "Fecha=" & Format(fechaComp, "dd/mm/yyyy")

    LogPasoStart "PASO 5", "Derivados + Resumen + Guardar"
    Paso5_GE_FinYGuardar wsRep, firstRow, lastRow, fechaEjec, compromisosArr
    LogPasoEnd "PASO 5", "OK"

FIN:
    Application.Calculation = prevCalc
    Application.EnableEvents = prevEv
    Application.ScreenUpdating = prevScr
    On Error Resume Next
    Application.StatusBar = "Reporte GE listo en " & Format(Timer - t0, "0.0") & " s."
    DoEvents
    Application.StatusBar = prevStatusBar
    If Not wbAsig Is Nothing Then wbAsig.Close saveChanges:=False
    If Not wbEjec Is Nothing Then wbEjec.Close saveChanges:=False
    On Error GoTo 0
    LogAdd "FIN", "OK", "Duracin=" & DuracionTexto(Timer - t0)
    Exit Sub

EH:
    MsgBox "Error en GenerarReporteGastosEstrategicos (" & Err.Number & "): " & Err.Description, vbExclamation
    LogAdd "ERROR", "GenerarReporteGastosEstrategicos", "N=" & Err.Number & " - " & Err.Description
    Resume FIN
End Sub

' ==========================
' PASO 1: preparar base SIN pivot
' ==========================
Private Sub Paso1_GE_PrepararDatosBase(ByRef wsValores As Worksheet)
    Dim wsSrc As Worksheet
    Set wsValores = Nothing

    Set wsSrc = AbrirUltimoAsignado() ' ya existente en tu proyecto
    If wsSrc Is Nothing Then Exit Sub

    ' construir hoja "ValoresGE"
    Set wsValores = CrearValoresGE_SinPivot(wsSrc)
End Sub

' Construye una hoja compacta: PG,Spg,Rubro,R.Aux,Desc,UE,UE2,Proy,Asignado,Afectado,CONCATENAR
Private Function CrearValoresGE_SinPivot(ByVal wsSrc As Worksheet) As Worksheet
    Dim rng As Range, h As Object, wb As Workbook, wsOut As Worksheet
    Dim cPG As Long, cSpg As Long, cRub As Long, cRAux As Long, cDesc As Long
    Dim cUE As Long, cProy As Long, cAsig As Long, cAfec As Long

    Set rng = RangoDatosTight(wsSrc, 1, 1): If rng Is Nothing Then Exit Function
    Set h = HeaderMapCached(wsSrc, 1)

    cPG = FirstHdr(h, Array("PG"))
    cSpg = FirstHdr(h, Array("Spg"))
    cRub = FirstHdr(h, Array("Rubro", "Rubro Código numérico"))
    cRAux = FirstHdr(h, Array("R. Aux", "R. Aux Código numérico", "R. AUX"))
    cDesc = FirstHdr(h, Array("Descripcin R.Aux.", "Descripcion R.Aux.", "DESCRIPCIN R.AUX."))
    cUE = FirstHdr(h, Array("UE"))
    cProy = FirstHdr(h, Array("Proy", "Proyecto"))
    cAsig = FirstHdr(h, Array("Asignado", "Suma de Asignado"))
    cAfec = FirstHdr(h, Array("Afectado", "Suma de Afectado"))

    If cPG * cSpg * cRub * cRAux * cUE * cProy * cAsig = 0 Then Exit Function

    Dim A_PG, A_SPG, A_R, A_RA, A_D, A_UE, A_P, A_As, A_Af
    A_PG = rng.Columns(cPG - rng.Column + 1).Value2
    A_SPG = rng.Columns(cSpg - rng.Column + 1).Value2
    A_R = rng.Columns(cRub - rng.Column + 1).Value2
    A_RA = rng.Columns(cRAux - rng.Column + 1).Value2
    If cDesc > 0 Then A_D = rng.Columns(cDesc - rng.Column + 1).Value2
    A_UE = rng.Columns(cUE - rng.Column + 1).Value2
    A_P = rng.Columns(cProy - rng.Column + 1).Value2
    A_As = rng.Columns(cAsig - rng.Column + 1).Value2
    If cAfec > 0 Then A_Af = rng.Columns(cAfec - rng.Column + 1).Value2

    Dim dict As Object: Set dict = CreateObject("Scripting.Dictionary"): dict.CompareMode = vbTextCompare
    Dim r As Long, n As Long: n = rng.Rows.count
    Dim k As String, v As Variant, ue2 As String, descRA As String
    Integridad_MarcarFuente "AsignadosGastos"

    For r = 2 To n
        If CLngFast(A_PG(r, 1)) = GE_PG And CLngFast(A_SPG(r, 1)) = GE_SPG Then
            ue2 = NormalizeUE(A_UE(r, 1))
            If Len(ue2) = 0 Then
                Integridad_RegistrarFuenteSegura INTEGRITY_PRIMARY_SHEET, "AsignadosGastos", _
                    "Asignado", A_As(r, 1), False, "UE_VACIA", _
                    "Gastos Estrategicos/Asignados fila " & CStr(rng.row + r - 1)
                If cAfec > 0 Then Integridad_RegistrarFuenteSegura INTEGRITY_PRIMARY_SHEET, _
                    "AsignadosGastos", "Afectado", A_Af(r, 1), False, "UE_VACIA", _
                    "Gastos Estrategicos/Afectado fila " & CStr(rng.row + r - 1)
                GoTo NextR
            End If
            If cDesc > 0 Then descRA = CStr(A_D(r, 1)) Else descRA = ""

            k = CStr(CLngFast(A_PG(r, 1))) & "-" & _
                CStr(CLngFast(A_SPG(r, 1))) & "-" & _
                CStr(A_R(r, 1)) & "-" & _
                CStr(A_RA(r, 1)) & "-" & _
                ue2 & "-" & _
                CStr(A_P(r, 1))

            Integridad_RegistrarFuenteSegura INTEGRITY_PRIMARY_SHEET, "AsignadosGastos", _
                "Asignado", A_As(r, 1), True, k, _
                "Gastos Estrategicos/Asignados fila " & CStr(rng.row + r - 1)
            If cAfec > 0 Then Integridad_RegistrarFuenteSegura INTEGRITY_PRIMARY_SHEET, _
                "AsignadosGastos", "Afectado", A_Af(r, 1), True, k, _
                "Gastos Estrategicos/Afectado fila " & CStr(rng.row + r - 1)

            If Not dict.Exists(k) Then
                dict.Add k, Array(A_PG(r, 1), A_SPG(r, 1), A_R(r, 1), A_RA(r, 1), _
                                  descRA, A_UE(r, 1), ue2, A_P(r, 1), 0#, 0#)
            End If
            v = dict(k)
            v(8) = v(8) + CDblFast(A_As(r, 1))                 ' Asignado
            If cAfec > 0 Then v(9) = v(9) + CDblFast(A_Af(r, 1)) ' Afectado
            dict(k) = v
        End If
NextR:
    Next r

    Set wb = wsSrc.parent
    On Error Resume Next: Application.DisplayAlerts = False: wb.Sheets("ValoresGE").Delete: Application.DisplayAlerts = True: On Error GoTo 0
    Set wsOut = wb.Sheets.Add: wsOut.name = "ValoresGE"
    wsOut.Columns("A").NumberFormat = "@"
    wsOut.Range("A1:K1").Value2 = Array("PG", "Spg", "Rubro", "R. Aux", "Descripcin R.Aux.", _
                                        "UE", "UE2", "Proy", "Asignado", "Afectado", "CONCATENAR")
    If dict.count > 0 Then
        Dim out(), keys, i As Long
        keys = dict.keys
        ReDim out(1 To dict.count, 1 To 11)
        For i = 0 To dict.count - 1
            v = dict(keys(i))
            out(i + 1, 1) = v(0)
            out(i + 1, 2) = v(1)
            out(i + 1, 3) = v(2)
            out(i + 1, 4) = v(3)
            out(i + 1, 5) = v(4)
            out(i + 1, 6) = v(5)
            out(i + 1, 7) = v(6)
            out(i + 1, 8) = v(7)
            out(i + 1, 9) = v(8)
            out(i + 1, 10) = v(9)
            out(i + 1, 11) = keys(i)
        Next i
        wsOut.Range("A2").Resize(dict.count, 11).Value2 = out
    End If

    Set CrearValoresGE_SinPivot = wsOut
End Function

' ==========================
' PASO 2: crear reporte y volcar base
' ==========================
Private Sub Paso2_GE_CrearReporte( _
    ByVal wsValores As Worksheet, _
    ByRef wsRep As Worksheet, _
    ByRef firstRow As Long, _
    ByRef lastRow As Long, _
    ByVal wb As Workbook, _
    ByRef rowByKey As Object)

    If wsValores Is Nothing Then Exit Sub
    Set wsRep = wb.Sheets(1)
    wsRep.name = "GastosEstrategicos"

    Dim headers
    headers = Array( _
        "PG", "Spg", "Rubro", "R. Aux", "Descripcin R.Aux.", "UE", "Cod UE", "Proy", _
        "Asignado", _
        "Ene", "Feb", "Mar", "Abr", "May", "Jun", "Jul", "Ago", "Set", "Oct", "Nov", "Dic", _
        "Acumulado", "Afectado", "Comp. no liq.", "Saldo", "% Ejecutado" _
    )
    Dim i As Long, totalCols As Long
    For i = LBound(headers) To UBound(headers)
        wsRep.Cells(2, i + 1).Value2 = headers(i)
    Next i

    totalCols = UBound(headers) + 1

    With wsRep.Range("A1:D1")
        .Merge
        .Value2 = "Fecha de reporte: (se definir luego)"
        .Font.Size = 11
        .HorizontalAlignment = xlLeft
        .VerticalAlignment = xlCenter
    End With
    On Error Resume Next
    wsRep.Range("A1").Characters(1, 18).Font.Bold = True
    On Error GoTo 0

    With wsRep.Range(wsRep.Cells(2, 1), wsRep.Cells(2, totalCols))
        .Font.Bold = True
        .Font.name = "Calibri"
        .Font.Size = 11
        .Interior.Color = RGB(184, 204, 228)
        .Font.Color = RGB(0, 0, 0)
        .HorizontalAlignment = xlLeft
        .VerticalAlignment = xlCenter
        .Borders.Weight = xlThin
    End With

    With wsRep.Range(wsRep.Cells(1, 10), wsRep.Cells(1, 21))
        .Merge
        .Value2 = "EJECUCIONES"
        .Font.Bold = True
        .Font.Size = 11
        .Interior.Color = RGB(200, 200, 200)
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
        .Borders.Weight = xlThin
    End With
    wsRep.Range(wsRep.Cells(2, 10), wsRep.Cells(2, 21)).HorizontalAlignment = xlCenter

    firstRow = 3

    ' Mapear y escribir desde ValoresGE
    Dim h As Object: Set h = HeaderMapCached(wsValores, 1)
    Dim cPG As Long, cSpg As Long, cR As Long, cRA As Long, cDesc As Long
    Dim cUE As Long, cUE2 As Long, cP As Long, cAs As Long, cAf As Long
    cPG = FirstHdr(h, Array("PG")): cSpg = FirstHdr(h, Array("Spg"))
    cR = FirstHdr(h, Array("Rubro")): cRA = FirstHdr(h, Array("R. Aux"))
    cDesc = FirstHdr(h, Array("Descripcin R.Aux.", "Descripcion R.Aux."))
    cUE = FirstHdr(h, Array("UE")): cUE2 = FirstHdr(h, Array("UE2"))
    cP = FirstHdr(h, Array("Proy", "Proyecto"))
    cAs = FirstHdr(h, Array("Asignado"))
    cAf = FirstHdr(h, Array("Afectado"))
    If cPG * cSpg * cR * cRA * cUE * cUE2 * cP * cAs = 0 Then Exit Sub

    Dim lastV As Long: lastV = wsValores.Cells(wsValores.Rows.count, cPG).End(xlUp).row
    Dim n As Long: n = lastV - 1: If n <= 0 Then lastRow = firstRow - 1: Exit Sub

    Dim aPG, aSPG, aR, aRA, aDesc, aUE, aUE2, aP, aAs, aAf, out
    aPG = wsValores.Range(wsValores.Cells(2, cPG), wsValores.Cells(lastV, cPG)).Value2
    aSPG = wsValores.Range(wsValores.Cells(2, cSpg), wsValores.Cells(lastV, cSpg)).Value2
    aR = wsValores.Range(wsValores.Cells(2, cR), wsValores.Cells(lastV, cR)).Value2
    aRA = wsValores.Range(wsValores.Cells(2, cRA), wsValores.Cells(lastV, cRA)).Value2
    If cDesc > 0 Then aDesc = wsValores.Range(wsValores.Cells(2, cDesc), wsValores.Cells(lastV, cDesc)).Value2
    aUE = wsValores.Range(wsValores.Cells(2, cUE), wsValores.Cells(lastV, cUE)).Value2
    aUE2 = wsValores.Range(wsValores.Cells(2, cUE2), wsValores.Cells(lastV, cUE2)).Value2
    aP = wsValores.Range(wsValores.Cells(2, cP), wsValores.Cells(lastV, cP)).Value2
    aAs = wsValores.Range(wsValores.Cells(2, cAs), wsValores.Cells(lastV, cAs)).Value2
    If cAf > 0 Then aAf = wsValores.Range(wsValores.Cells(2, cAf), wsValores.Cells(lastV, cAf)).Value2
    ReDim out(1 To n, 1 To UBound(headers) + 1)
    Dim r As Long
    Dim keyMap As Object
    Set keyMap = CreateObject("Scripting.Dictionary")
    keyMap.CompareMode = vbTextCompare
    For r = 1 To n
        out(r, 1) = aPG(r, 1)
        out(r, 2) = aSPG(r, 1)
        out(r, 3) = aR(r, 1)
        out(r, 4) = aRA(r, 1)
        If cDesc > 0 Then out(r, 5) = aDesc(r, 1) Else out(r, 5) = ""
        Dim codUE As String
        codUE = NormalizeUE(aUE2(r, 1))
        If Len(codUE) = 0 Then codUE = NormalizeUE(aUE(r, 1))
        out(r, 6) = aUE(r, 1)
        out(r, 7) = codUE
        out(r, 8) = aP(r, 1)
        out(r, 9) = CDblFast(aAs(r, 1))
        out(r, 23) = IIf(cAf > 0, CDblFast(aAf(r, 1)), 0) ' Afectado

        Dim key As String
        key = CStr(CLngFast(aPG(r, 1))) & "-" & _
              CStr(CLngFast(aSPG(r, 1))) & "-" & _
              CStr(aR(r, 1)) & "-" & _
              CStr(aRA(r, 1)) & "-" & _
              codUE & "-" & _
              CStr(aP(r, 1))
        If Len(key) > 0 Then
            If Not keyMap.Exists(key) Then keyMap.Add key, r
        End If
    Next r

    wsRep.Cells(firstRow, 1).Resize(n, UBound(headers) + 1).Value2 = out
    lastRow = firstRow + n - 1

    Set rowByKey = keyMap

    ' Formatos
    With wsRep
        .Range(.Cells(firstRow, 9), .Cells(lastRow, 9)).NumberFormat = "#,##0"       ' Asignado
        .Range(.Cells(firstRow, 10), .Cells(lastRow, 21)).NumberFormat = "#,##0"     ' Meses
        .Range(.Cells(firstRow, 22), .Cells(lastRow, 25)).NumberFormat = "#,##0"     ' Acum/Afect/CompNL/Saldo
        .Range(.Cells(firstRow, 26), .Cells(lastRow, 26)).NumberFormat = "0.00%"     ' % Ejecutado
        .Range(.Cells(firstRow, 1), .Cells(lastRow, totalCols)).Font.name = "Calibri"
        .Range(.Cells(firstRow, 1), .Cells(lastRow, totalCols)).Font.Size = 10
        AplicarZebra wsRep, firstRow, lastRow, totalCols
        With .Range(.Cells(2, 1), .Cells(lastRow, totalCols)).Borders
            .item(xlEdgeLeft).Weight = xlThin
            .item(xlEdgeTop).Weight = xlThin
            .item(xlEdgeBottom).Weight = xlThin
            .item(xlEdgeRight).Weight = xlThin
            .item(xlInsideVertical).Weight = xlThin
            .item(xlInsideHorizontal).Weight = xlThin
        End With
        On Error Resume Next
        .parent.Windows(1).FreezePanes = False
        .parent.Windows(1).SplitRow = Application.Max(0, firstRow - 1)
        .parent.Windows(1).SplitColumn = 0
        .parent.Windows(1).FreezePanes = True
        On Error GoTo 0
    End With

    ' Totales
    Dim filaTot As Long: filaTot = lastRow + 1
    wsRep.Cells(filaTot, 5).Value2 = "TOTAL"
    Dim c As Long
    For c = 9 To 25
        wsRep.Cells(filaTot, c).formula = "=SUM(" & wsRep.Cells(firstRow, c).Address(False, False) & ":" & wsRep.Cells(lastRow, c).Address(False, False) & ")"
    Next c
    On Error Resume Next: wsRep.names("FilaTotales").Delete: On Error GoTo 0
    wsRep.names.Add name:="FilaTotales", RefersTo:=wsRep.Cells(filaTot, 1)

    ' % (totales)
    wsRep.Cells(filaTot, 26).formulaR1C1 = "=IFERROR(RC[-4]/RC[-17],0)" ' Acum/Asignado
    wsRep.Range(wsRep.Cells(filaTot, 26), wsRep.Cells(filaTot, 26)).NumberFormat = "0.00%"
    wsRep.Range(wsRep.Cells(filaTot, 9), wsRep.Cells(filaTot, 26)).Calculate

    On Error GoTo 0

        ' === CERRAR el libro origen (Asignados) una vez volcado al reporte ===
    On Error Resume Next
    Dim wbOrigenGE As Workbook
    Set wbOrigenGE = wsValores.parent          ' la hoja ValoresGE vive en Asignados
    If Not wbOrigenGE Is Nothing Then wbOrigenGE.Close saveChanges:=False
    Set wsValores = Nothing                    ' liberar referencia
    On Error GoTo 0
End Sub

' ==========================
' PASO 3: Ejecuciones mensuales (Ene..Dic)
' ==========================
Private Sub ProcesarEjecucionesPorMes_SinPivot_GE( _
    ByVal wsRep As Worksheet, ByVal firstRow As Long, ByVal lastRow As Long, _
    ByRef fechaRep As Date, Optional ByVal rowByKey As Object = Nothing)

    If wsRep Is Nothing Or lastRow < firstRow Then Exit Sub

    Dim map As Object
    If rowByKey Is Nothing Then
        Set map = BuildRowByKey_GE(wsRep, firstRow, lastRow)
    Else
        Set map = rowByKey
        If map Is Nothing Then Set map = BuildRowByKey_GE(wsRep, firstRow, lastRow)
    End If

    Dim ult As String: ult = UltimoExcelPorCreacion(PathEjecuciones())
    If Len(ult) = 0 Then Exit Sub
    fechaRep = FileCreationDate(ult)
    LogAdd "EJEC_GE", "Fuente", ult

    Dim wb As Workbook, ws As Worksheet, rng As Range, h As Object
    Dim cPG As Long, cSpg As Long, cRub As Long, cRAux As Long, cUE As Long, cProy As Long
    Dim cF As Long, cI As Long, cE As Long
    Dim A_PG, A_SPG, A_R, A_RA, A_UE, A_P, A_F, A_I, A_E
    Dim r As Long, nRows As Long, inact As VbMsgBoxResult

    Set wb = AbrirLigero(ult, True): If wb Is Nothing Then Exit Sub
    Set ws = wb.Sheets(1)

    If Not gTieneDecisionInactivas Then gProcesarInactivas = PreguntarInactivas(): gTieneDecisionInactivas = True
    inact = gProcesarInactivas

    Set rng = RangoDatosTight(ws, 1, 1): If rng Is Nothing Then wb.Close False: Exit Sub
    Set h = HeaderMapCached(ws, 1)

    cPG = FirstHdr(h, Array("PG Código numérico", "PG CODIGO NUMERICO", "PG"))
    cSpg = FirstHdr(h, Array("Spg Código numérico", "SPG CODIGO NUMERICO", "SPG"))
    cRub = FirstHdr(h, Array("Rubro Código numérico", "RUBRO CODIGO NUMERICO", "Rubro"))
    cRAux = FirstHdr(h, Array("R. Aux Código numérico", "R. AUX CODIGO NUMERICO", "R. Aux"))
    cUE = FirstHdr(h, Array("UE Código numérico", "UE CODIGO NUMERICO", "UE"))
    cProy = FirstHdr(h, Array("Proyecto", "Proy"))
    cF = FirstHdr(h, Array("Fecha valor", "FECHA VALOR", "FECHA"))
    cI = FirstHdr(h, Array("Importe moneda nacional", "IMPORTE MONEDA NACIONAL", "IMPORTE", "MONTO"))
    cE = FirstHdr(h, Array("Estado", "ESTADO"))

    If cPG * cSpg * cRub * cRAux * cUE * cProy * cF * cI = 0 Then wb.Close False: Exit Sub
    Integridad_MarcarFuente "Ejecuciones"

    A_PG = rng.Columns(cPG - rng.Column + 1).Value2
    A_SPG = rng.Columns(cSpg - rng.Column + 1).Value2
    A_R = rng.Columns(cRub - rng.Column + 1).Value2
    A_RA = rng.Columns(cRAux - rng.Column + 1).Value2
    A_UE = rng.Columns(cUE - rng.Column + 1).Value2
    A_P = rng.Columns(cProy - rng.Column + 1).Value2
    A_F = rng.Columns(cF - rng.Column + 1).Value2
    A_I = rng.Columns(cI - rng.Column + 1).Value2
    If cE > 0 Then A_E = rng.Columns(cE - rng.Column + 1).Value2

    Dim n As Long: n = lastRow - firstRow + 1
    Dim out() As Double: ReDim out(1 To n, 1 To 12)
    Dim k As String, rr As Long, mm As Long

    Dim hasMap As Boolean: hasMap = Not map Is Nothing

    For r = 2 To rng.Rows.count
        If CLngFast(A_PG(r, 1)) = GE_PG And CLngFast(A_SPG(r, 1)) = GE_SPG Then
            If (cE = 0) Or (inact = vbYes) Or (CStr(A_E(r, 1)) = ITEM_ACTIVA) Then
                ' mes
                If IsDate(A_F(r, 1)) Then
                    mm = Month(CDate(A_F(r, 1)))
                ElseIf IsNumeric(A_F(r, 1)) Then
                    mm = Month(CDate(CDbl(A_F(r, 1))))
                Else
                    mm = TryGetMonth(A_F(r, 1))
                End If
                If mm >= 1 And mm <= 12 Then
                    k = CStr(GE_PG) & "-" & CStr(GE_SPG) & "-" & _
                        CStr(A_R(r, 1)) & "-" & CStr(A_RA(r, 1)) & "-" & _
                        NormalizeUE(A_UE(r, 1)) & "-" & CStr(A_P(r, 1))
                    If hasMap Then
                        If map.Exists(k) Then
                            rr = map(k)
                            If Integridad_RegistrarFuenteSegura(wsRep.name, "Ejecuciones", _
                                Integridad_MesHeader(mm), A_I(r, 1), True, k, _
                                "Gastos Estrategicos/Ejecuciones fila " & CStr(rng.row + r - 1)) Then _
                                out(rr, mm) = out(rr, mm) + CDblFast(A_I(r, 1))
                        Else
                            Integridad_RegistrarFuenteSegura wsRep.name, "Ejecuciones", _
                                Integridad_MesHeader(mm), A_I(r, 1), False, k, _
                                "Gastos Estrategicos/Ejecuciones fila " & CStr(rng.row + r - 1)
                        End If
                    Else
                        Integridad_RegistrarProblema "Gastos Estrategicos/Ejecuciones: mapa de filas inexistente."
                    End If
                Else
                    Integridad_RegistrarProblema "Gastos Estrategicos/Ejecuciones fila " & _
                        CStr(rng.row + r - 1) & ": fecha invalida."
                End If
            End If
        End If
    Next r

    wsRep.Range(wsRep.Cells(firstRow, 10), wsRep.Cells(lastRow, 21)).Value2 = out
    wb.Close False
End Sub

' ==========================
' PASO 4: Compromisos acumulados (insumo para Comp. no liq.)
' ==========================
Private Sub ProcesarCompromisosAcumulado_SinPivot_GE( _
    ByVal wsRep As Worksheet, ByVal firstRow As Long, ByVal lastRow As Long, _
    ByRef fechaComp As Date, Optional ByVal rowByKey As Object = Nothing, _
    Optional ByRef compromisosOut As Variant)

    If wsRep Is Nothing Or lastRow < firstRow Then Exit Sub

    Dim map As Object
    If rowByKey Is Nothing Then
        Set map = BuildRowByKey_GE(wsRep, firstRow, lastRow)
    Else
        Set map = rowByKey
        If map Is Nothing Then Set map = BuildRowByKey_GE(wsRep, firstRow, lastRow)
    End If

    Dim ult As String: ult = UltimoExcelPorCreacion(PathCompromisos(), 15#)
    If Len(ult) = 0 Then Exit Sub
    fechaComp = FileDateTime(ult)
    LogAdd "COMP_GE", "Fuente", ult

    Dim wb As Workbook, ws As Worksheet, rng As Range, h As Object
    Dim cPG As Long, cSpg As Long, cRub As Long, cRAux As Long, cUE As Long, cProy As Long
    Dim cI As Long, cE As Long
    Dim A_PG, A_SPG, A_R, A_RA, A_UE, A_P, A_I, A_E
    Dim r As Long, inact As VbMsgBoxResult

    Set wb = AbrirLigero(ult, True): If wb Is Nothing Then Exit Sub
    Set ws = wb.Sheets(1)

    If Not gTieneDecisionInactivas Then gProcesarInactivas = PreguntarInactivas(): gTieneDecisionInactivas = True
    inact = gProcesarInactivas

    Set rng = RangoDatosTight(ws, 1, 1): If rng Is Nothing Then wb.Close False: Exit Sub
    Set h = HeaderMapCached(ws, 1)

    cPG = FirstHdr(h, Array("PG Código numérico", "PG CODIGO NUMERICO", "PG"))
    cSpg = FirstHdr(h, Array("Spg Código numérico", "SPG CODIGO NUMERICO", "SPG"))
    cRub = FirstHdr(h, Array("Rubro Código numérico", "RUBRO CODIGO NUMERICO", "Rubro"))
    cRAux = FirstHdr(h, Array("R. Aux Código numérico", "R. AUX CODIGO NUMERICO", "R. Aux"))
    cUE = FirstHdr(h, Array("UE Código numérico", "UE CODIGO NUMERICO", "UE"))
    cProy = FirstHdr(h, Array("Proyecto", "Proy"))
    cI = FirstHdr(h, Array("Importe moneda nacional", "IMPORTE MONEDA NACIONAL", "IMPORTE", "MONTO"))
    cE = FirstHdr(h, Array("Estado", "ESTADO"))

    If cPG * cSpg * cRub * cRAux * cUE * cProy * cI = 0 Then wb.Close False: Exit Sub
    Integridad_MarcarFuente "Compromisos"

    A_PG = rng.Columns(cPG - rng.Column + 1).Value2
    A_SPG = rng.Columns(cSpg - rng.Column + 1).Value2
    A_R = rng.Columns(cRub - rng.Column + 1).Value2
    A_RA = rng.Columns(cRAux - rng.Column + 1).Value2
    A_UE = rng.Columns(cUE - rng.Column + 1).Value2
    A_P = rng.Columns(cProy - rng.Column + 1).Value2
    A_I = rng.Columns(cI - rng.Column + 1).Value2
    If cE > 0 Then A_E = rng.Columns(cE - rng.Column + 1).Value2

    Dim n As Long: n = lastRow - firstRow + 1
    Dim out() As Double: ReDim out(1 To n, 1 To 1)
    Dim k As String, rr As Long

    Dim hasMap As Boolean: hasMap = Not map Is Nothing

    For r = 2 To rng.Rows.count
        If CLngFast(A_PG(r, 1)) = GE_PG And CLngFast(A_SPG(r, 1)) = GE_SPG Then
            If (cE = 0) Or (inact = vbYes) Or (CStr(A_E(r, 1)) = ITEM_ACTIVA) Then
                k = CStr(GE_PG) & "-" & CStr(GE_SPG) & "-" & _
                    CStr(A_R(r, 1)) & "-" & CStr(A_RA(r, 1)) & "-" & _
                    NormalizeUE(A_UE(r, 1)) & "-" & CStr(A_P(r, 1))
                If hasMap Then
                    If map.Exists(k) Then
                        rr = map(k)
                        If Integridad_RegistrarFuenteSegura(wsRep.name, "Compromisos", _
                            "Comprometido", A_I(r, 1), True, k, _
                            "Gastos Estrategicos/Compromisos fila " & CStr(rng.row + r - 1)) Then _
                            out(rr, 1) = out(rr, 1) + CDblFast(A_I(r, 1))
                    Else
                        Integridad_RegistrarFuenteSegura wsRep.name, "Compromisos", _
                            "Comprometido", A_I(r, 1), False, k, _
                            "Gastos Estrategicos/Compromisos fila " & CStr(rng.row + r - 1)
                    End If
                Else
                    Integridad_RegistrarProblema "Gastos Estrategicos/Compromisos: mapa de filas inexistente."
                End If
            End If
        End If
    Next r

    If Not IsMissing(compromisosOut) Then compromisosOut = out
    wb.Close False
End Sub

' ==========================
' PASO 5: derivados + resumen + guardar
' ==========================

Private Sub Paso5_GE_FinYGuardar( _
    ByVal wsRep As Worksheet, ByVal firstRow As Long, ByVal lastRow As Long, ByVal fechaRep As Date, _
    Optional ByVal compromisosArr As Variant)

    If wsRep Is Nothing Or lastRow < firstRow Then Exit Sub

    Dim n As Long: n = lastRow - firstRow + 1
    Dim arrMes, arrAsig, arrAfec
    Dim i As Long, j As Long
    Dim arrAcum(), arrCompNL(), arrSaldo(), arrPEjec()

    arrMes = wsRep.Range(wsRep.Cells(firstRow, 10), wsRep.Cells(lastRow, 21)).Value2 ' Ene..Dic
    arrAsig = wsRep.Range(wsRep.Cells(firstRow, 9), wsRep.Cells(lastRow, 9)).Value2  ' Asignado
    arrAfec = wsRep.Range(wsRep.Cells(firstRow, 23), wsRep.Cells(lastRow, 23)).Value2 ' Afectado

    ReDim arrAcum(1 To n, 1 To 1)
    ReDim arrCompNL(1 To n, 1 To 1)
    ReDim arrSaldo(1 To n, 1 To 1)
    ReDim arrPEjec(1 To n, 1 To 1)

    Dim s As Double, a As Double, c As Double
    Dim hasComp As Boolean: hasComp = IsArray(compromisosArr)
    For i = 1 To n
        s = 0
        For j = 1 To 12
            If IsNumeric(arrMes(i, j)) Then s = s + CDbl(arrMes(i, j))
        Next j
        arrAcum(i, 1) = s
        a = 0: If IsNumeric(arrAsig(i, 1)) Then a = CDbl(arrAsig(i, 1))
        c = 0
        If hasComp Then
            On Error Resume Next
            If IsNumeric(compromisosArr(i, 1)) Then c = CDbl(compromisosArr(i, 1))
            On Error GoTo 0
        End If
        arrCompNL(i, 1) = c - s
        arrSaldo(i, 1) = a - s
        If a <> 0 Then
            arrPEjec(i, 1) = s / a              ' % Ejecutado = Acum/Asignado
        Else
            arrPEjec(i, 1) = 0
        End If
    Next i

    wsRep.Range(wsRep.Cells(firstRow, 22), wsRep.Cells(lastRow, 22)).Value2 = arrAcum           ' Acumulado
    wsRep.Range(wsRep.Cells(firstRow, 24), wsRep.Cells(lastRow, 24)).Value2 = arrCompNL         ' Comp. no liq.
    wsRep.Range(wsRep.Cells(firstRow, 25), wsRep.Cells(lastRow, 25)).Value2 = arrSaldo          ' Saldo
    wsRep.Range(wsRep.Cells(firstRow, 26), wsRep.Cells(lastRow, 26)).Value2 = arrPEjec          ' % Ejecutado

    With wsRep
        .Range(.Cells(firstRow, 22), .Cells(lastRow, 25)).NumberFormat = "#,##0"
        .Range(.Cells(firstRow, 26), .Cells(lastRow, 26)).NumberFormat = "0.00%"
    End With

    RecalcularFilaTotales wsRep

    ' Cuadro resumen
    AgregarCuadroResumen_GE wsRep, firstRow, lastRow, fechaRep

    ' === Migrar el LOG una sola vez, aqu ===
    On Error Resume Next
    Application.DisplayAlerts = False
    wsRep.parent.Worksheets("Log").Delete   ' Limpio un log previo si vena de otra corrida
    Application.DisplayAlerts = True
    On Error GoTo 0

    MigrarLogAlReporte wsRep.parent          ' <<--- NICA migracin
    On Error Resume Next
    FormatearHojaLog Nothing                 ' o FormatearHojaLog wsRep.Parent si tu firma lo permite
    On Error GoTo 0

    ' Ajustes visuales previos al guardado
    With wsRep
        .Columns("A:AC").EntireColumn.AutoFit
        On Error Resume Next
        .Activate
        With .parent.Windows(1)
            .FreezePanes = False: .SplitRow = 0: .SplitColumn = 0
        End With
        .Range("A3").Select
        With .parent.Windows(1): .FreezePanes = True: End With
        On Error GoTo 0
    End With

    GuardarReporteGE wsRep, fechaRep
End Sub

Private Sub GuardarReporteGE(ByVal wsRep As Worksheet, ByVal fechaRep As Date)
    If wsRep Is Nothing Then Exit Sub
    Dim wb As Workbook: Set wb = wsRep.parent

    Dim base As String: base = PathReportesGenerados()
    Dim rutaMes As String: rutaMes = base & Format(fechaRep, "mm-yyyy") & "\"
    EnsureFolder base: EnsureFolder rutaMes

    EscribirFechaReporteVisible wsRep, fechaRep, "A1:F1"
    RecalcularFilaTotales wsRep
    AplicarFormatoComunReporte wsRep, 3, wsRep.Cells(wsRep.Rows.count, 1).End(xlUp).row

    Dim nombre As String, fullPath As String
    nombre = NombreArchivoReporteSeguimiento("Reporte_GastosEstrategicos", fechaRep, ".xlsx")
    fullPath = rutaMes & nombre

    ' (Opcional) ltimo LogAdd antes de guardar; el buffer ya fue MIGRADO arriba
    LogAdd "GUARDAR", "GastosEstrategicos", fullPath

    Application.DisplayAlerts = False
    SaveReportWorkbook wb, fullPath, "Gastos Estrategicos", "Gastos Estrategicos"
    Application.DisplayAlerts = True

    wb.Close saveChanges:=False
End Sub

Private Sub AgregarCuadroResumen_GE( _
    ByVal wsRep As Worksheet, ByVal firstRow As Long, ByVal lastRow As Long, ByVal fechaRep As Date)

    Dim anio As Long, inicio As Date, sig As Date
    anio = Year(fechaRep)
    inicio = DateSerial(anio, 1, 1): sig = DateSerial(anio + 1, 1, 1)
    Dim pctLineal As Double
    If sig > inicio Then pctLineal = (DateDiff("d", inicio, fechaRep) + 1) / (sig - inicio) Else pctLineal = 0

    Dim filaTot As Long: filaTot = wsRep.names("FilaTotales").RefersToRange.row
    Dim r0 As Long: r0 = filaTot + 2

    Dim hRep As Object
    Set hRep = HeaderMapCached(wsRep, 2)
    Dim colPct As Long
    colPct = hdr(hRep, "% Ejecutado")
    If colPct < 1 Then colPct = 26
    Dim c0 As Long: c0 = Application.Max(1, colPct - 2)

    With wsRep
        .Range(.Cells(r0 + 0, c0), .Cells(r0 + 0, c0 + 1)).Merge
        .Range(.Cells(r0 + 1, c0), .Cells(r0 + 1, c0 + 1)).Merge
        .Range(.Cells(r0 + 2, c0), .Cells(r0 + 2, c0 + 1)).Merge

        .Cells(r0 + 0, c0).Value2 = "Ejec. lineal"
        .Cells(r0 + 1, c0).Value2 = "Ejec. real"
        .Cells(r0 + 2, c0).Value2 = "Diferencia"

        .Cells(r0 + 0, colPct).Value2 = pctLineal
        .Cells(r0 + 1, colPct).formula = "=" & .Cells(filaTot, colPct).Address(False, False) ' % Ejecutado total
        .Cells(r0 + 2, colPct).formula = "=" & .Cells(r0 + 0, colPct).Address(False, False) & "-" & .Cells(r0 + 1, colPct).Address(False, False)
        .Range(.Cells(r0, colPct), .Cells(r0 + 2, colPct)).NumberFormat = "0.00%"

        With .Range(.Cells(r0, c0), .Cells(r0 + 2, c0 + 2))
            .Font.name = "Calibri": .Font.Size = 10
            .Borders(xlEdgeLeft).Weight = xlThin
            .Borders(xlEdgeTop).Weight = xlThin
            .Borders(xlEdgeBottom).Weight = xlThin
            .Borders(xlEdgeRight).Weight = xlThin
            .Borders(xlInsideVertical).Weight = xlThin
            .Borders(xlInsideHorizontal).Weight = xlThin
        End With
        .Range(.Cells(r0, c0), .Cells(r0 + 2, c0 + 1)).Interior.Color = RGB(230, 230, 230)
    End With
    
    ' --- Formato condicional: pinta % que superen la ejecucin lineal ---
    Dim rE As Range, celLinea As Range
    With wsRep
        Set celLinea = .Cells(r0, colPct)
        Set rE = .Range(.Cells(firstRow, colPct), .Cells(lastRow, colPct)) ' % Ejecutado
    End With
    If Not rE Is Nothing Then
        On Error Resume Next
        rE.FormatConditions.Delete
        On Error GoTo 0
        With rE.FormatConditions.Add(Type:=xlExpression, _
            Formula1:="=" & rE.Cells(1, 1).Address(False, False) & ">" & celLinea.Address(True, True))
            .Interior.Color = RGB(255, 192, 0): .Font.Bold = True: .Font.Color = vbBlack
        End With
    End If

End Sub
' ===========================================
'  REPORTE: GASTOS OPERATIVOS  (PG=2, SPG=92)
'  - Sin Cupos
'  - Clave: PG-Spg-R.Aux-UE2-Serv   (UE2 = UE solo dgitos)
'  - Columnas extra: Descripcin R.Aux. y Descripcin Serv.
' ===========================================
' ============
' PUNTO DE ENTRADA
' ============
Public Sub GenerarReporteGastosOperativos()
    Dim prevCalc As XlCalculation, prevScr As Boolean, prevEv As Boolean
    Dim prevStatusBar As Variant, t0 As Double: t0 = Timer
    Dim wsValores As Worksheet, wsRep As Worksheet
    Dim firstRow As Long, lastRow As Long
    Dim fechaEjec As Date, fechaComp As Date

    InitReportContext True
    Integridad_IniciarReporte "Gastos Operativos"
    Dim wbAsig As Workbook, wbEjec As Workbook
    Set wbAsig = OpenAsignadosWB()
    Set wbEjec = OpenEjecucionesWB()

    prevCalc = Application.Calculation
    prevScr = Application.ScreenUpdating
    prevEv = Application.EnableEvents
    prevStatusBar = Application.StatusBar
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual

    ' --- LOG a buffer temporal, luego se migra al reporte ---
    LogInitLegacy GetLogWorkbookLite()
    LogAdd "INICIO", "GenerarReporteGastosOperativos"

    On Error GoTo EH
    ClearHeaderMapCache
    If Not gSilent Then gTieneDecisionInactivas = False
    If gSilent Then gProcesarInactivas = gDefaultInactivas: gTieneDecisionInactivas = True

    ' PASO 1
    LogPasoStart "PASO 1", "Valores base (Asignado/Afectado)"
    Paso1_GO_PrepararDatosBase wsValores
    If wsValores Is Nothing Then GoTo FIN
    LogPasoEnd "PASO 1", "OK"

    ' Crear libro de reporte
    Dim wbRep As Workbook
    Set wbRep = Application.Workbooks.Add(xlWBATWorksheet)

    ' PASO 2
    LogPasoStart "PASO 2", "Crear reporte y volcar base"
    Paso2_GO_CrearReporte wsValores, wsRep, firstRow, lastRow, wbRep
    If wsRep Is Nothing Then GoTo FIN
    LogPasoEnd "PASO 2", "Filas=" & (lastRow - firstRow + 1)

    ' PASO 3
    LogPasoStart "PASO 3", "Ejecuciones por mes"
    Dim map As Object
    Set map = BuildRowByKey(wsRep, firstRow, lastRow, 10)  ' col 10 = CONCATENAR
    ProcesarEjecucionesPorMes_SinPivot_GO wsRep, firstRow, lastRow, fechaEjec, map
    LogPasoEnd "PASO 3", "Fecha=" & Format(fechaEjec, "dd/mm/yyyy")

    ' PASO 4
    LogPasoStart "PASO 4", "Compromisos acumulados"
    ProcesarCompromisosAcumulado_SinPivot_GO wsRep, firstRow, lastRow, fechaComp, map
    LogPasoEnd "PASO 4", "Fecha=" & Format(fechaComp, "dd/mm/yyyy")

    ' PASO 5
    LogPasoStart "PASO 5", "Derivados + Resumen + Guardar"
    Paso5_GO_FinYGuardar wsRep, firstRow, lastRow, fechaEjec
    LogPasoEnd "PASO 5", "OK"

FIN:
    Application.Calculation = prevCalc
    Application.EnableEvents = prevEv
    Application.ScreenUpdating = prevScr
    On Error Resume Next
    Application.StatusBar = "Reporte GO listo en " & Format(Timer - t0, "0.0") & " s."
    DoEvents
    Application.StatusBar = prevStatusBar
    If Not wbAsig Is Nothing Then wbAsig.Close saveChanges:=False
    If Not wbEjec Is Nothing Then wbEjec.Close saveChanges:=False
    On Error GoTo 0
    LogAdd "FIN", "OK", "Duracin=" & DuracionTexto(Timer - t0)
    Exit Sub

EH:
    MsgBox "Error en GenerarReporteGastosOperativos (" & Err.Number & "): " & Err.Description, vbExclamation
    LogAdd "ERROR", "GenerarReporteGastosOperativos", "N=" & Err.Number & " - " & Err.Description
    Resume FIN
End Sub

' ==========================
' PASO 1: preparar base SIN pivot
' ==========================
Private Sub Paso1_GO_PrepararDatosBase(ByRef wsValores As Worksheet)
    Dim wsSrc As Worksheet
    Set wsValores = Nothing

    Set wsSrc = AbrirUltimoAsignado()  ' ya existente en tu proyecto
    If wsSrc Is Nothing Then Exit Sub

    ' construir hoja "ValoresGO"
    Set wsValores = CrearValoresGO_SinPivot(wsSrc)
End Sub

' Construye hoja compacta:
' PG, Spg, R. Aux, Desc R.Aux., UE, UE2, Serv, Desc Serv., Asignado, Afectado, CONCATENAR

Private Function CrearValoresGO_SinPivot(ByVal wsSrc As Worksheet) As Worksheet
    Dim rng As Range, h As Object, wb As Workbook, wsOut As Worksheet
    Dim cPG As Long, cSpg As Long, cRAux As Long, cDRA As Long
    Dim cUE As Long, cServ As Long, cDServ As Long, cAsig As Long, cAfec As Long
    Dim cDep As Long, cDDep As Long
    Dim colServ As Long, colDServ As Long

    Set rng = RangoDatosTight(wsSrc, 1, 1): If rng Is Nothing Then Exit Function
    Set h = HeaderMapCached(wsSrc, 1)

    cPG = FirstHdr(h, Array("PG"))
    cSpg = FirstHdr(h, Array("Spg"))
    cRAux = FirstHdr(h, Array("R. Aux", "R. Aux Código numérico", "R. AUX"))
    cDRA = FirstHdr(h, Array("Descripcin R.Aux.", "Descripcion R.Aux.", "DESCRIPCIN R.AUX."))
    cUE = FirstHdr(h, Array("UE"))
    cServ = FirstHdr(h, Array("Serv", "SERV"))
    cDServ = FirstHdr(h, Array("Descripcin Serv.", "Descripcion Serv.", "DESCRIPCIN SERV."))
    cDep = FirstHdr(h, Array("Dep", "DEP", "Dep Código numérico", "Dep Codigo numerico", _
                             "Dependencia", "Dependencia Código numérico", "Dependencia Codigo numerico", _
                             "Dependencia Código numérico"))
    cDDep = FirstHdr(h, Array("Descripcin Dep.", "Descripcion Dep.", "DESCRIPCIN DEP.", _
                              "Descripcin Dependencia", "Descripcion Dependencia", "DESCRIPCIN DEPENDENCIA"))
    cAsig = FirstHdr(h, Array("Asignado", "Suma de Asignado"))
    cAfec = FirstHdr(h, Array("Afectado", "Suma de Afectado"))

    colServ = cServ
    If colServ = 0 Then colServ = cDep

    colDServ = cDServ
    If colDServ = 0 Then colDServ = cDDep

    If cPG * cSpg * cRAux * cUE * colServ * cAsig = 0 Then Exit Function

    Dim A_PG As Variant, A_SPG As Variant, A_RA As Variant, A_DRA As Variant
    Dim A_UE As Variant, A_Serv As Variant, A_DServ As Variant
    Dim A_As As Variant, A_Af As Variant

    A_PG = rng.Columns(cPG - rng.Column + 1).Value2
    A_SPG = rng.Columns(cSpg - rng.Column + 1).Value2
    A_RA = rng.Columns(cRAux - rng.Column + 1).Value2
    If cDRA > 0 Then A_DRA = rng.Columns(cDRA - rng.Column + 1).Value2
    A_UE = rng.Columns(cUE - rng.Column + 1).Value2
    If colServ = cServ Then
        A_Serv = rng.Columns(cServ - rng.Column + 1).Value2
    ElseIf colServ = cDep Then
        A_Serv = rng.Columns(cDep - rng.Column + 1).Value2
    End If
    If colDServ = cDServ And cDServ > 0 Then
        A_DServ = rng.Columns(cDServ - rng.Column + 1).Value2
    ElseIf colDServ = cDDep And cDDep > 0 Then
        A_DServ = rng.Columns(cDDep - rng.Column + 1).Value2
    End If
    A_As = rng.Columns(cAsig - rng.Column + 1).Value2
    If cAfec > 0 Then A_Af = rng.Columns(cAfec - rng.Column + 1).Value2

    Dim dict As Object: Set dict = CreateObject("Scripting.Dictionary"): dict.CompareMode = vbTextCompare
    Dim r As Long, n As Long: n = rng.Rows.count
    Dim k As String, v As Variant, ue2 As String, dRA As String, dServ As String
    Integridad_MarcarFuente "AsignadosGastos"

    For r = 2 To n
        If CLngFast(A_PG(r, 1)) = GO_PG And CLngFast(A_SPG(r, 1)) = GO_SPG Then
            ue2 = NormalizeUE(A_UE(r, 1))
            If Len(ue2) = 0 Then
                Integridad_RegistrarFuenteSegura INTEGRITY_PRIMARY_SHEET, "AsignadosGastos", _
                    "Asignado", A_As(r, 1), False, "UE_VACIA", _
                    "Gastos Operativos/Asignados fila " & CStr(rng.row + r - 1)
                If cAfec > 0 Then Integridad_RegistrarFuenteSegura INTEGRITY_PRIMARY_SHEET, _
                    "AsignadosGastos", "Afectado", A_Af(r, 1), False, "UE_VACIA", _
                    "Gastos Operativos/Afectado fila " & CStr(rng.row + r - 1)
                GoTo NextR
            End If

            If cDRA > 0 Then dRA = CStr(A_DRA(r, 1)) Else dRA = ""
            If colDServ > 0 Then dServ = CStr(A_DServ(r, 1)) Else dServ = ""

            k = CStr(GO_PG) & "-" & CStr(GO_SPG) & "-" & _
                CStr(A_RA(r, 1)) & "-" & ue2 & "-" & CStr(A_Serv(r, 1))

            Integridad_RegistrarFuenteSegura INTEGRITY_PRIMARY_SHEET, "AsignadosGastos", _
                "Asignado", A_As(r, 1), True, k, _
                "Gastos Operativos/Asignados fila " & CStr(rng.row + r - 1)
            If cAfec > 0 Then Integridad_RegistrarFuenteSegura INTEGRITY_PRIMARY_SHEET, _
                "AsignadosGastos", "Afectado", A_Af(r, 1), True, k, _
                "Gastos Operativos/Afectado fila " & CStr(rng.row + r - 1)

            If Not dict.Exists(k) Then
                dict.Add k, Array(A_PG(r, 1), A_SPG(r, 1), A_RA(r, 1), dRA, _
                                  A_UE(r, 1), ue2, A_Serv(r, 1), dServ, 0#, 0#)
            End If
            v = dict(k)
            v(8) = v(8) + CDblFast(A_As(r, 1))                 ' Asignado
            If cAfec > 0 Then v(9) = v(9) + CDblFast(A_Af(r, 1)) ' Afectado
            dict(k) = v
        End If
NextR:
    Next r

    Set wb = wsSrc.parent
    On Error Resume Next: Application.DisplayAlerts = False: wb.Sheets("ValoresGO").Delete: Application.DisplayAlerts = True: On Error GoTo 0
    Set wsOut = wb.Sheets.Add: wsOut.name = "ValoresGO"

    wsOut.Range("A1:K1").Value2 = Array( _
        "PG", "Spg", "R. Aux", "Descripcin R.Aux.", _
        "UE", "UE2", "Serv", "Descripcin Serv.", _
        "Asignado", "Afectado", "CONCATENAR")

    If dict.count > 0 Then
        Dim out As Variant, keys As Variant, i As Long
        keys = dict.keys
        ReDim out(1 To dict.count, 1 To 11)
        For i = 0 To dict.count - 1
            v = dict(keys(i))
            out(i + 1, 1) = v(0)  ' PG
            out(i + 1, 2) = v(1)  ' Spg
            out(i + 1, 3) = v(2)  ' R.Aux
            out(i + 1, 4) = v(3)  ' Desc R.Aux
            out(i + 1, 5) = v(4)  ' UE
            out(i + 1, 6) = v(5)  ' UE2
            out(i + 1, 7) = v(6)  ' Serv
            out(i + 1, 8) = v(7)  ' Desc Serv
            out(i + 1, 9) = v(8)  ' Asignado
            out(i + 1, 10) = v(9) ' Afectado
            out(i + 1, 11) = keys(i) ' CONCATENAR
        Next i
        wsOut.Range("A2").Resize(dict.count, 11).Value2 = out
    End If

    Set CrearValoresGO_SinPivot = wsOut
End Function

' ==========================
' PASO 2: crear reporte y volcar base
' ==========================
Private Sub Paso2_GO_CrearReporte( _
    ByVal wsValores As Worksheet, _
    ByRef wsRep As Worksheet, _
    ByRef firstRow As Long, _
    ByRef lastRow As Long, _
    ByVal wb As Workbook)

    If wsValores Is Nothing Then Exit Sub
    Set wsRep = wb.Sheets(1)
    wsRep.name = "GastosOperativos"

    Dim headers As Variant
    headers = Array( _
        "PG", "Spg", "R. Aux", "Descripcin R.Aux.", _
        "UE", "UE2", "Serv", "Descripcin Serv.", _
        "Asignado", "CONCATENAR", _
        "Ene", "Feb", "Mar", "Abr", "May", "Jun", "Jul", "Ago", "Set", "Oct", "Nov", "Dic", _
        "Acumulado", "Afectado", "Comprometido", "Comp. no liq.", "Saldo", "% Ejecutado", "% Comp" _
    )

    Dim i As Long
    For i = LBound(headers) To UBound(headers)
        wsRep.Cells(2, i + 1).Value2 = headers(i)
    Next i

    With wsRep.Range("A1:D1")
        .Merge: .Value2 = "Fecha de reporte: (se definir luego)": .Font.Size = 11
    End With
    On Error Resume Next: wsRep.Range("A1").Characters(1, 18).Font.Bold = True: On Error GoTo 0

    With wsRep.Range(wsRep.Cells(1, 11), wsRep.Cells(1, 22))
        .Merge: .Value2 = "EJECUTADO": .Font.Bold = True: .Font.Size = 11
        .HorizontalAlignment = xlCenter: .VerticalAlignment = xlCenter
        .Interior.Color = RGB(200, 200, 200): .Borders.Weight = xlThin
    End With
    wsRep.Range(wsRep.Cells(2, 11), wsRep.Cells(2, 22)).HorizontalAlignment = xlCenter

    firstRow = 3

    ' Mapear y escribir desde ValoresGO
    Dim h As Object: Set h = HeaderMapCached(wsValores, 1)
    Dim cPG As Long, cSpg As Long, cRAux As Long, cDRA As Long
    Dim cUE As Long, cUE2 As Long
    Dim cServ As Long, cDServ As Long, cDep As Long, cDDep As Long
    Dim cAsig As Long, cAfec As Long, cK As Long
    Dim colServ As Long, colDServ As Long

    cPG = FirstHdr(h, Array("PG"))
    cSpg = FirstHdr(h, Array("Spg"))
    cRAux = FirstHdr(h, Array("R. Aux"))
    cDRA = FirstHdr(h, Array("Descripcin R.Aux.", "Descripcion R.Aux."))
    cUE = FirstHdr(h, Array("UE"))
    cUE2 = FirstHdr(h, Array("UE2"))
    cServ = FirstHdr(h, Array("Serv", "SERV"))
    cDServ = FirstHdr(h, Array("Descripcin Serv.", "Descripcion Serv.", "DESCRIPCIN SERV."))
    cDep = FirstHdr(h, Array("Dep", "DEP", "Dependencia", "Dependencia Código numérico", "Dependencia Codigo numerico", _
                             "Dep Código numérico", "Dep Codigo numerico", "Dependencia Código numérico"))
    cDDep = FirstHdr(h, Array("Descripcin Dep.", "Descripcion Dep.", "DESCRIPCIN DEP.", "Descripcin Dependencia", _
                              "Descripcion Dependencia", "DESCRIPCIN DEPENDENCIA"))
    cAsig = FirstHdr(h, Array("Asignado", "Suma de Asignado"))
    cAfec = FirstHdr(h, Array("Afectado", "Suma de Afectado"))
    cK = FirstHdr(h, Array("CONCATENAR"))

    colServ = cServ
    If colServ = 0 Then colServ = cDep

    colDServ = cDServ
    If colDServ = 0 Then colDServ = cDDep

    If cPG = 0 Or cSpg = 0 Or cRAux = 0 Or cUE = 0 Or cUE2 = 0 Or _
       colServ = 0 Or cAsig = 0 Or cK = 0 Then Exit Sub

    Dim lastV As Long: lastV = wsValores.Cells(wsValores.Rows.count, cK).End(xlUp).row
    Dim n As Long: n = lastV - 1: If n <= 0 Then lastRow = firstRow - 1: Exit Sub

    Dim A_PG As Variant, A_SPG As Variant, A_RA As Variant, A_DRA As Variant
    Dim A_UE As Variant, A_UE2 As Variant, A_Serv As Variant, A_DServ As Variant
    Dim A_As As Variant, A_Af As Variant, A_K As Variant, out As Variant

    A_PG = wsValores.Range(wsValores.Cells(2, cPG), wsValores.Cells(lastV, cPG)).Value2
    A_SPG = wsValores.Range(wsValores.Cells(2, cSpg), wsValores.Cells(lastV, cSpg)).Value2
    A_RA = wsValores.Range(wsValores.Cells(2, cRAux), wsValores.Cells(lastV, cRAux)).Value2
    If cDRA > 0 Then A_DRA = wsValores.Range(wsValores.Cells(2, cDRA), wsValores.Cells(lastV, cDRA)).Value2
    A_UE = wsValores.Range(wsValores.Cells(2, cUE), wsValores.Cells(lastV, cUE)).Value2
    A_UE2 = wsValores.Range(wsValores.Cells(2, cUE2), wsValores.Cells(lastV, cUE2)).Value2
    If colServ = cServ Then
        A_Serv = wsValores.Range(wsValores.Cells(2, cServ), wsValores.Cells(lastV, cServ)).Value2
    ElseIf colServ = cDep Then
        A_Serv = wsValores.Range(wsValores.Cells(2, cDep), wsValores.Cells(lastV, cDep)).Value2
    End If
    If colDServ = cDServ And cDServ > 0 Then
        A_DServ = wsValores.Range(wsValores.Cells(2, cDServ), wsValores.Cells(lastV, cDServ)).Value2
    ElseIf colDServ = cDDep And cDDep > 0 Then
        A_DServ = wsValores.Range(wsValores.Cells(2, cDDep), wsValores.Cells(lastV, cDDep)).Value2
    End If
    A_As = wsValores.Range(wsValores.Cells(2, cAsig), wsValores.Cells(lastV, cAsig)).Value2
    If cAfec > 0 Then A_Af = wsValores.Range(wsValores.Cells(2, cAfec), wsValores.Cells(lastV, cAfec)).Value2
    A_K = wsValores.Range(wsValores.Cells(2, cK), wsValores.Cells(lastV, cK)).Value2

    ReDim out(1 To n, 1 To UBound(headers) + 1)
    Dim r As Long
    For r = 1 To n
        out(r, 1) = A_PG(r, 1)
        out(r, 2) = A_SPG(r, 1)
        out(r, 3) = A_RA(r, 1)
        If cDRA > 0 Then out(r, 4) = A_DRA(r, 1) Else out(r, 4) = ""
        out(r, 5) = A_UE(r, 1)
        out(r, 6) = A_UE2(r, 1)
        out(r, 7) = A_Serv(r, 1)
        If colDServ > 0 Then
            out(r, 8) = A_DServ(r, 1)
        Else
            out(r, 8) = ""
        End If
        out(r, 9) = CDblFast(A_As(r, 1))
        out(r, 10) = A_K(r, 1)                               ' CONCATENAR
        out(r, 24) = IIf(cAfec > 0, CDblFast(A_Af(r, 1)), 0) ' Afectado
    Next r

    wsRep.Cells(firstRow, 1).Resize(n, UBound(headers) + 1).Value2 = out
    lastRow = firstRow + n - 1

    ' Formatos
    With wsRep
        .Range(.Cells(firstRow, 9), .Cells(lastRow, 9)).NumberFormat = "#,##0"       ' Asignado
        .Range(.Cells(firstRow, 11), .Cells(lastRow, 23)).NumberFormat = "#,##0"     ' Meses + Acum
        .Range(.Cells(firstRow, 24), .Cells(lastRow, 27)).NumberFormat = "#,##0"     ' Afect/Comp/AcVsC/Saldo
        .Range(.Cells(firstRow, 28), .Cells(lastRow, 29)).NumberFormat = "0.00%"     ' %
        AplicarZebra wsRep, firstRow, lastRow, 29
        With .Range(.Cells(2, 1), .Cells(lastRow, 29)).Borders
            .item(xlEdgeLeft).Weight = xlThin
            .item(xlEdgeTop).Weight = xlThin
            .item(xlEdgeBottom).Weight = xlThin
            .item(xlEdgeRight).Weight = xlThin
            .item(xlInsideVertical).Weight = xlThin
            .item(xlInsideHorizontal).Weight = xlThin
        End With
        On Error Resume Next
        .Activate: .Range("A3").Select
        With .parent.Windows(1)
            .FreezePanes = False: .SplitRow = 0: .SplitColumn = 0: .FreezePanes = True
        End With
        On Error GoTo 0
    End With

    ' Totales
    Dim filaTot As Long: filaTot = lastRow + 1
    wsRep.Cells(filaTot, 4).Value2 = "TOTAL"
    Dim c As Long
    For c = 9 To 27
        If c <> 10 Then
            wsRep.Cells(filaTot, c).formula = "=SUM(" & wsRep.Cells(firstRow, c).Address(False, False) & ":" & wsRep.Cells(lastRow, c).Address(False, False) & ")"
        End If
    Next c
    On Error Resume Next: wsRep.names("FilaTotales").Delete: On Error GoTo 0
    wsRep.names.Add name:="FilaTotales", RefersTo:=wsRep.Cells(filaTot, 1)

    ' % (totales)
    wsRep.Cells(filaTot, 28).formulaR1C1 = "=IFERROR(RC[-5]/RC[-19],0)" ' Acumulado / Asignado
    wsRep.Cells(filaTot, 29).formulaR1C1 = "=IFERROR(RC[-4]/RC[-20],0)" ' Comprometido / Asignado
    wsRep.Range(wsRep.Cells(filaTot, 28), wsRep.Cells(filaTot, 29)).NumberFormat = "0.00%"
    wsRep.Range(wsRep.Cells(filaTot, 9), wsRep.Cells(filaTot, 29)).Calculate

    ' Cerrar asignados (la hoja ValoresGO vive all)
    On Error Resume Next
    Dim wbOrigenGO As Workbook
    Set wbOrigenGO = wsValores.parent
    If Not wbOrigenGO Is Nothing Then wbOrigenGO.Close saveChanges:=False
    Set wsValores = Nothing
    On Error GoTo 0
End Sub

' ==========================
' PASO 3: Ejecuciones mensuales (Ene..Dic)
' ==========================
Private Sub ProcesarEjecucionesPorMes_SinPivot_GO( _
    ByVal wsRep As Worksheet, ByVal firstRow As Long, ByVal lastRow As Long, _
    ByRef fechaRep As Date, Optional ByVal rowByKey As Object = Nothing)

    If wsRep Is Nothing Or lastRow < firstRow Then Exit Sub

    Dim ult As String: ult = UltimoExcelPorCreacion(PathEjecuciones())
    If Len(ult) = 0 Then Exit Sub
    fechaRep = FileCreationDate(ult)
    LogAdd "EJEC_GO", "Fuente", ult

    Dim wb As Workbook, ws As Worksheet, rng As Range, h As Object
    Dim cPG As Long, cSpg As Long, cRAux As Long, cUE As Long, cServ As Long
    Dim cF As Long, cI As Long, cE As Long
    Dim A_PG As Variant, A_SPG As Variant, A_RA As Variant, A_UE As Variant, A_Serv As Variant
    Dim A_F As Variant, A_I As Variant, A_E As Variant
    Dim r As Long, inact As VbMsgBoxResult

    Set wb = AbrirLigero(ult, True): If wb Is Nothing Then Exit Sub
    Set ws = wb.Sheets(1)

    If Not gTieneDecisionInactivas Then gProcesarInactivas = PreguntarInactivas(): gTieneDecisionInactivas = True
    inact = gProcesarInactivas

    Set rng = RangoDatosTight(ws, 1, 1): If rng Is Nothing Then wb.Close False: Exit Sub
    Set h = HeaderMapCached(ws, 1)

    cPG = FirstHdr(h, Array("PG Código numérico", "PG CODIGO NUMERICO", "PG"))
    cSpg = FirstHdr(h, Array("Spg Código numérico", "SPG CODIGO NUMERICO", "SPG"))
    cRAux = FirstHdr(h, Array("R. Aux Código numérico", "R. AUX CODIGO NUMERICO", "R. Aux"))
    cUE = FirstHdr(h, Array("UE Código numérico", "UE CODIGO NUMERICO", "UE"))
    cServ = FirstHdr(h, Array("Serv Código numérico", "SERV CODIGO NUMERICO", "Serv"))
    cF = FirstHdr(h, Array("Fecha valor", "FECHA VALOR", "FECHA"))
    cI = FirstHdr(h, Array("Importe moneda nacional", "IMPORTE MONEDA NACIONAL", "IMPORTE", "MONTO"))
    cE = FirstHdr(h, Array("Estado", "ESTADO"))

    If cPG * cSpg * cRAux * cUE * cServ * cF * cI = 0 Then wb.Close False: Exit Sub
    Integridad_MarcarFuente "Ejecuciones"

    A_PG = rng.Columns(cPG - rng.Column + 1).Value2
    A_SPG = rng.Columns(cSpg - rng.Column + 1).Value2
    A_RA = rng.Columns(cRAux - rng.Column + 1).Value2
    A_UE = rng.Columns(cUE - rng.Column + 1).Value2
    A_Serv = rng.Columns(cServ - rng.Column + 1).Value2
    A_F = rng.Columns(cF - rng.Column + 1).Value2
    A_I = rng.Columns(cI - rng.Column + 1).Value2
    If cE > 0 Then A_E = rng.Columns(cE - rng.Column + 1).Value2

    Dim n As Long: n = lastRow - firstRow + 1
    Dim out() As Double: ReDim out(1 To n, 1 To 12)
    Dim k As String, rr As Long, mm As Long
    For r = 2 To rng.Rows.count
        If CLngFast(A_PG(r, 1)) = GO_PG And CLngFast(A_SPG(r, 1)) = GO_SPG Then
            If (cE = 0) Or (inact = vbYes) Or (CStr(A_E(r, 1)) = ITEM_ACTIVA) Then
                ' mes
                If IsDate(A_F(r, 1)) Then
                    mm = Month(CDate(A_F(r, 1)))
                ElseIf IsNumeric(A_F(r, 1)) Then
                    mm = Month(CDate(CDbl(A_F(r, 1))))
                Else
                    mm = TryGetMonth(A_F(r, 1))
                End If
                If mm >= 1 And mm <= 12 Then
                    k = CStr(GO_PG) & "-" & NzS(A_SPG(r, 1)) & "-" & _
                        NzS(A_RA(r, 1)) & "-" & NormalizeUE(A_UE(r, 1)) & "-" & NzS(A_Serv(r, 1))
                    If rowByKey.Exists(k) Then
                        rr = rowByKey(k)
                        If Integridad_RegistrarFuenteSegura(wsRep.name, "Ejecuciones", _
                            Integridad_MesHeader(mm), A_I(r, 1), True, k, _
                            "Gastos Operativos/Ejecuciones fila " & CStr(rng.row + r - 1)) Then _
                            out(rr, mm) = out(rr, mm) + CDblFast(A_I(r, 1))
                    Else
                        Integridad_RegistrarFuenteSegura wsRep.name, "Ejecuciones", _
                            Integridad_MesHeader(mm), A_I(r, 1), False, k, _
                            "Gastos Operativos/Ejecuciones fila " & CStr(rng.row + r - 1)
                    End If
                Else
                    Integridad_RegistrarProblema "Gastos Operativos/Ejecuciones fila " & _
                        CStr(rng.row + r - 1) & ": fecha invalida."
                End If
            End If
        End If
    Next r

    wsRep.Range(wsRep.Cells(firstRow, 11), wsRep.Cells(lastRow, 22)).Value2 = out
    wb.Close False
End Sub

' ==========================
' PASO 4: Compromisos acumulados (col 25)
' ==========================
Private Sub ProcesarCompromisosAcumulado_SinPivot_GO( _
    ByVal wsRep As Worksheet, ByVal firstRow As Long, ByVal lastRow As Long, _
    ByRef fechaComp As Date, Optional ByVal rowByKey As Object = Nothing)

    If wsRep Is Nothing Or lastRow < firstRow Then Exit Sub

    Dim ult As String: ult = UltimoExcelPorCreacion(PathCompromisos(), 15#)
    If Len(ult) = 0 Then Exit Sub
    fechaComp = FileDateTime(ult)
    LogAdd "COMP_GO", "Fuente", ult

    Dim wb As Workbook, ws As Worksheet, rng As Range, h As Object
    Dim cPG As Long, cSpg As Long, cRAux As Long, cUE As Long, cServ As Long
    Dim cI As Long, cE As Long
    Dim A_PG As Variant, A_SPG As Variant, A_RA As Variant, A_UE As Variant, A_Serv As Variant
    Dim A_I As Variant, A_E As Variant
    Dim r As Long, inact As VbMsgBoxResult

    Set wb = AbrirLigero(ult, True): If wb Is Nothing Then Exit Sub
    Set ws = wb.Sheets(1)

    If Not gTieneDecisionInactivas Then gProcesarInactivas = PreguntarInactivas(): gTieneDecisionInactivas = True
    inact = gProcesarInactivas

    Set rng = RangoDatosTight(ws, 1, 1): If rng Is Nothing Then wb.Close False: Exit Sub
    Set h = HeaderMapCached(ws, 1)

    cPG = FirstHdr(h, Array("PG Código numérico", "PG CODIGO NUMERICO", "PG"))
    cSpg = FirstHdr(h, Array("Spg Código numérico", "SPG CODIGO NUMERICO", "SPG"))
    cRAux = FirstHdr(h, Array("R. Aux Código numérico", "R. AUX CODIGO NUMERICO", "R. Aux"))
    cUE = FirstHdr(h, Array("UE Código numérico", "UE CODIGO NUMERICO", "UE"))
    cServ = FirstHdr(h, Array("Serv Código numérico", "SERV CODIGO NUMERICO", "Serv"))
    cI = FirstHdr(h, Array("Importe moneda nacional", "IMPORTE MONEDA NACIONAL", "IMPORTE", "MONTO"))
    cE = FirstHdr(h, Array("Estado", "ESTADO"))

    If cPG * cSpg * cRAux * cUE * cServ * cI = 0 Then wb.Close False: Exit Sub
    Integridad_MarcarFuente "Compromisos"

    A_PG = rng.Columns(cPG - rng.Column + 1).Value2
    A_SPG = rng.Columns(cSpg - rng.Column + 1).Value2
    A_RA = rng.Columns(cRAux - rng.Column + 1).Value2
    A_UE = rng.Columns(cUE - rng.Column + 1).Value2
    A_Serv = rng.Columns(cServ - rng.Column + 1).Value2
    A_I = rng.Columns(cI - rng.Column + 1).Value2
    If cE > 0 Then A_E = rng.Columns(cE - rng.Column + 1).Value2

   Dim n As Long: n = lastRow - firstRow + 1

    Dim out() As Double: ReDim out(1 To n, 1 To 1)

    Dim k As String, rr As Long

    For r = 2 To rng.Rows.count
        If CLngFast(A_PG(r, 1)) = GO_PG And CLngFast(A_SPG(r, 1)) = GO_SPG Then
            If (cE = 0) Or (inact = vbYes) Or (CStr(A_E(r, 1)) = ITEM_ACTIVA) Then
                k = CStr(GO_PG) & "-" & CStr(GO_SPG) & "-" & _
                    CStr(A_RA(r, 1)) & "-" & NormalizeUE(A_UE(r, 1)) & "-" & CStr(A_Serv(r, 1))
                If rowByKey.Exists(k) Then
                    rr = rowByKey(k)
                    If Integridad_RegistrarFuenteSegura(wsRep.name, "Compromisos", _
                        "Comprometido", A_I(r, 1), True, k, _
                        "Gastos Operativos/Compromisos fila " & CStr(rng.row + r - 1)) Then _
                        out(rr, 1) = out(rr, 1) + CDblFast(A_I(r, 1))
                Else
                    Integridad_RegistrarFuenteSegura wsRep.name, "Compromisos", _
                        "Comprometido", A_I(r, 1), False, k, _
                        "Gastos Operativos/Compromisos fila " & CStr(rng.row + r - 1)
                End If
            End If
        End If
    Next r

    wsRep.Range(wsRep.Cells(firstRow, 25), wsRep.Cells(lastRow, 25)).Value2 = out
    wb.Close False
End Sub

' ==========================
' PASO 5: derivados + resumen + guardar
' ==========================
Private Sub Paso5_GO_FinYGuardar( _
    ByVal wsRep As Worksheet, ByVal firstRow As Long, ByVal lastRow As Long, ByVal fechaRep As Date)

    If wsRep Is Nothing Or lastRow < firstRow Then Exit Sub

    Dim n As Long: n = lastRow - firstRow + 1
    Dim arrMes As Variant, arrAsig As Variant, arrComp As Variant, arrAfec As Variant
    Dim i As Long, j As Long
    Dim arrAcum() As Double, arrAcVsComp() As Double, arrSaldo() As Double
    Dim arrPEjec() As Double, arrPComp() As Double

    arrMes = wsRep.Range(wsRep.Cells(firstRow, 11), wsRep.Cells(lastRow, 22)).Value2 ' Ene..Dic
    arrAsig = wsRep.Range(wsRep.Cells(firstRow, 9), wsRep.Cells(lastRow, 9)).Value2   ' Asignado
    arrAfec = wsRep.Range(wsRep.Cells(firstRow, 24), wsRep.Cells(lastRow, 24)).Value2 ' Afectado
    arrComp = wsRep.Range(wsRep.Cells(firstRow, 25), wsRep.Cells(lastRow, 25)).Value2 ' Comprometido

    ReDim arrAcum(1 To n, 1 To 1)
    ReDim arrAcVsComp(1 To n, 1 To 1)
    ReDim arrSaldo(1 To n, 1 To 1)
    ReDim arrPEjec(1 To n, 1 To 1)
    ReDim arrPComp(1 To n, 1 To 1)

    Dim s As Double, a As Double, c As Double
    For i = 1 To n
        s = 0
        For j = 1 To 12
            If IsNumeric(arrMes(i, j)) Then s = s + CDbl(arrMes(i, j))
        Next j
        arrAcum(i, 1) = s
        a = 0: If IsNumeric(arrAsig(i, 1)) Then a = CDbl(arrAsig(i, 1))
        c = 0: If IsNumeric(arrComp(i, 1)) Then c = CDbl(arrComp(i, 1))
        arrAcVsComp(i, 1) = c - s
        arrSaldo(i, 1) = a - s
        If a <> 0 Then
            arrPEjec(i, 1) = s / a              ' % Ejecutado = Acum/Asignado
            arrPComp(i, 1) = c / a              ' % Comp = Comp/Asignado
        Else
            arrPEjec(i, 1) = 0
            arrPComp(i, 1) = 0
        End If
    Next i

    wsRep.Range(wsRep.Cells(firstRow, 23), wsRep.Cells(lastRow, 23)).Value2 = arrAcum           ' Acumulado
    wsRep.Range(wsRep.Cells(firstRow, 26), wsRep.Cells(lastRow, 26)).Value2 = arrAcVsComp       ' Comp. no liq.
    wsRep.Range(wsRep.Cells(firstRow, 27), wsRep.Cells(lastRow, 27)).Value2 = arrSaldo          ' Saldo
    wsRep.Range(wsRep.Cells(firstRow, 28), wsRep.Cells(lastRow, 28)).Value2 = arrPEjec          ' % Ejecutado
    wsRep.Range(wsRep.Cells(firstRow, 29), wsRep.Cells(lastRow, 29)).Value2 = arrPComp          ' % Comp

    With wsRep
        .Range(.Cells(firstRow, 23), .Cells(lastRow, 27)).NumberFormat = "#,##0"
        .Range(.Cells(firstRow, 28), .Cells(lastRow, 29)).NumberFormat = "0.00%"
    End With

    RecalcularFilaTotales wsRep

    ' Resumen lineal vs real (usa % Ejecutado total col 28)
    AgregarCuadroResumen_GO wsRep, firstRow, lastRow, fechaRep

    ' --- Migrar LOG una vez, antes de guardar ---
    On Error Resume Next
    Application.DisplayAlerts = False
    wsRep.parent.Worksheets("Log").Delete
    Application.DisplayAlerts = True
    On Error GoTo 0

    MigrarLogAlReporte wsRep.parent
    On Error Resume Next: FormatearHojaLog Nothing: On Error GoTo 0

    ' Ajustes y guardado
    With wsRep
        .Columns("A:AC").EntireColumn.AutoFit
        On Error Resume Next
        .Activate
        With .parent.Windows(1)
            .FreezePanes = False: .SplitRow = 0: .SplitColumn = 0
        End With
        .Range("A3").Select
        With .parent.Windows(1): .FreezePanes = True: End With
        On Error GoTo 0
    End With

    GuardarReporteGO wsRep, fechaRep
End Sub

Private Sub AgregarCuadroResumen_GO( _
    ByVal wsRep As Worksheet, ByVal firstRow As Long, ByVal lastRow As Long, ByVal fechaRep As Date)

    Dim anio As Long, inicio As Date, sig As Date
    anio = Year(fechaRep)
    inicio = DateSerial(anio, 1, 1): sig = DateSerial(anio + 1, 1, 1)
    Dim pctLineal As Double
    If sig > inicio Then pctLineal = (DateDiff("d", inicio, fechaRep) + 1) / (sig - inicio) Else pctLineal = 0

    Dim filaTot As Long: filaTot = wsRep.names("FilaTotales").RefersToRange.row
    Dim r0 As Long: r0 = filaTot + 2
    Dim c0 As Long: c0 = 26

    With wsRep
        .Range(.Cells(r0 + 0, c0), .Cells(r0 + 0, c0 + 1)).Merge
        .Range(.Cells(r0 + 1, c0), .Cells(r0 + 1, c0 + 1)).Merge
        .Range(.Cells(r0 + 2, c0), .Cells(r0 + 2, c0 + 1)).Merge

        .Cells(r0 + 0, c0).Value2 = "Ejec. lineal"
        .Cells(r0 + 1, c0).Value2 = "Ejec. real"
        .Cells(r0 + 2, c0).Value2 = "Diferencia"

        .Cells(r0 + 0, c0 + 2).Value2 = pctLineal
        .Cells(r0 + 1, c0 + 2).formula = "=" & .Cells(filaTot, 28).Address(False, False)
        .Cells(r0 + 2, c0 + 2).formula = "=" & .Cells(r0 + 0, c0 + 2).Address(False, False) & "-" & .Cells(r0 + 1, c0 + 2).Address(False, False)
        .Range(.Cells(r0, c0 + 2), .Cells(r0 + 2, c0 + 2)).NumberFormat = "0.00%"

        With .Range(.Cells(r0, c0), .Cells(r0 + 2, c0 + 2))
            .Font.name = "Calibri": .Font.Size = 10
            .Borders(xlEdgeLeft).Weight = xlThin
            .Borders(xlEdgeTop).Weight = xlThin
            .Borders(xlEdgeBottom).Weight = xlThin
            .Borders(xlEdgeRight).Weight = xlThin
            .Borders(xlInsideVertical).Weight = xlThin
            .Borders(xlInsideHorizontal).Weight = xlThin
        End With
        .Range(.Cells(r0, c0), .Cells(r0 + 2, c0 + 1)).Interior.Color = RGB(230, 230, 230)
    End With
    
    ' --- Formato condicional: pinta % que superen la ejecucin lineal ---
    Dim rE As Range, celLinea As Range
    With wsRep
        Set celLinea = .Cells(r0, c0 + 2)
        Set rE = .Range(.Cells(firstRow, 28), .Cells(lastRow, 28)) ' % Ejecutado
    End With
    If Not rE Is Nothing Then
        On Error Resume Next
        rE.FormatConditions.Delete
        On Error GoTo 0
        With rE.FormatConditions.Add(Type:=xlExpression, _
            Formula1:="=" & rE.Cells(1, 1).Address(False, False) & ">" & celLinea.Address(True, True))
            .Interior.Color = RGB(255, 192, 0): .Font.Bold = True: .Font.Color = vbBlack
        End With
    End If

End Sub

Private Sub AgregarChachoResumen_GO( _
    ByVal wsRep As Worksheet, ByVal firstRow As Long, ByVal lastRow As Long, ByVal fechaRep As Date)

    ' Compatibilidad: alias para versiones anteriores que utilizaban el nombre
    ' AgregarChachoResumen_GO. Redirige a la implementacin vigente.
    AgregarCuadroResumen_GO wsRep, firstRow, lastRow, fechaRep

End Sub

Private Sub GuardarReporteGO(ByVal wsRep As Worksheet, ByVal fechaRep As Date)
    If wsRep Is Nothing Then Exit Sub
    Dim wb As Workbook: Set wb = wsRep.parent

    Dim base As String: base = PathReportesGenerados()
    Dim rutaMes As String: rutaMes = base & Format(fechaRep, "mm-yyyy") & "\"
    EnsureFolder base: EnsureFolder rutaMes

    EscribirFechaReporteVisible wsRep, fechaRep, "A1:F1"
    RecalcularFilaTotales wsRep
    EliminarColumnaPorEncabezado wsRep, "CONCATENAR", 2
    AplicarFormatoComunReporte wsRep, 3, wsRep.Cells(wsRep.Rows.count, 1).End(xlUp).row

    Dim nombre As String, fullPath As String
    nombre = NombreArchivoReporteSeguimiento("Reporte_GastosOperativos", fechaRep, ".xlsx")
    fullPath = rutaMes & nombre

    LogAdd "GUARDAR", "GastosOperativos", fullPath

    Application.DisplayAlerts = False
    SaveReportWorkbook wb, fullPath, "Gastos Operativos", "Gastos Operativos"
    Application.DisplayAlerts = True

    wb.Close saveChanges:=False
End Sub

' ======================================

'  REPORTE: VITICOS (subset de GO)

'  - Filtra rubros y descripciones asociadas a viticos

' ======================================

Public Sub GenerarReporteViaticos()
    Dim prevCalc As XlCalculation, prevScr As Boolean, prevEv As Boolean
    Dim prevStatusBar As Variant, t0 As Double: t0 = Timer
    Dim wsValores As Worksheet, wsRep As Worksheet
    Dim firstRow As Long, lastRow As Long
    Dim fechaEjec As Date, fechaComp As Date

    InitReportContext True
    Integridad_IniciarReporte "Viaticos"
    Dim wbAsig As Workbook, wbEjec As Workbook
    Set wbAsig = OpenAsignadosWB()
    Set wbEjec = OpenEjecucionesWB()


    prevCalc = Application.Calculation
    prevScr = Application.ScreenUpdating
    prevEv = Application.EnableEvents
    prevStatusBar = Application.StatusBar
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual

    LogInitLegacy GetLogWorkbookLite()
    LogAdd "INICIO", "GenerarReporteViaticos"

    On Error GoTo EH
    ClearHeaderMapCache
    If Not gSilent Then gTieneDecisionInactivas = False
    If gSilent Then
        gProcesarInactivas = gDefaultInactivas
        gTieneDecisionInactivas = True
    End If

    LogPasoStart "PASO 1", "Valores base (Asignado/Afectado)"
    Paso1_VIA_PrepararDatosBase wsValores
    If wsValores Is Nothing Then GoTo FIN
    LogPasoEnd "PASO 1", "OK"

    Dim wbRep As Workbook
    Set wbRep = Application.Workbooks.Add(xlWBATWorksheet)

    LogPasoStart "PASO 2", "Crear reporte y volcar base"
    Paso2_VIA_CrearReporte wsValores, wsRep, firstRow, lastRow, wbRep
    If wsRep Is Nothing Then GoTo FIN
    LogPasoEnd "PASO 2", "Filas=" & (lastRow - firstRow + 1)

    LogPasoStart "PASO 3", "Ejecuciones por mes"
    Dim map As Object
    Set map = BuildRowByKey_Via(wsRep, firstRow, lastRow)
    ProcesarEjecucionesPorMes_SinPivot_VIA wsRep, firstRow, lastRow, fechaEjec, map
    LogPasoEnd "PASO 3", "Fecha=" & Format(fechaEjec, "dd/mm/yyyy")
    LogPasoStart "PASO 4", "Compromisos acumulados"
    ProcesarCompromisosAcumulado_SinPivot_VIA wsRep, firstRow, lastRow, fechaComp, map
    LogPasoEnd "PASO 4", "Fecha=" & Format(fechaComp, "dd/mm/yyyy")
    LogPasoStart "PASO 5", "Derivados + Resumen + Guardar"
    Paso5_VIA_FinYGuardar wsRep, firstRow, lastRow, fechaEjec
    LogPasoEnd "PASO 5", "OK"
FIN:
    Application.Calculation = prevCalc
    Application.EnableEvents = prevEv
    Application.ScreenUpdating = prevScr
    On Error Resume Next
    Application.StatusBar = "Reporte Vi" & ChrW(225) & "ticos listo en " & Format(Timer - t0, "0.0") & " s."
    DoEvents
    Application.StatusBar = prevStatusBar
    If Not wbAsig Is Nothing Then wbAsig.Close saveChanges:=False
    If Not wbEjec Is Nothing Then wbEjec.Close saveChanges:=False
    On Error GoTo 0
    LogAdd "FIN", "OK", "Duracin=" & DuracionTexto(Timer - t0)
    Exit Sub
EH:
    MsgBox "Error en GenerarReporteViaticos (" & Err.Number & "): " & Err.Description, vbExclamation
    LogAdd "ERROR", "GenerarReporteViaticos", "N=" & Err.Number & " - " & Err.Description
    Resume FIN
End Sub

Private Sub Paso1_VIA_PrepararDatosBase(ByRef wsValores As Worksheet)
    Dim wsSrc As Worksheet
    Set wsValores = Nothing
    Set wsSrc = AbrirUltimoAsignado()
    If wsSrc Is Nothing Then Exit Sub
    Set wsValores = CrearValoresViaticos_SinPivot(wsSrc)
End Sub

Private Function CrearValoresViaticos_SinPivot(ByVal wsSrc As Worksheet) As Worksheet
    Dim rng As Range, h As Object
    Dim cPG As Long, cSpg As Long, cRA As Long, cDRA As Long
    Dim cUE As Long, cDep As Long, cDDep As Long, cAsig As Long, cAfec As Long
    Dim A_PG As Variant, A_SPG As Variant, A_RA As Variant, A_DRA As Variant
    Dim A_UE As Variant, A_Dep As Variant, A_DDep As Variant
    Dim A_As As Variant, A_Af As Variant
    Dim dict As Object
    Dim r As Long, n As Long
    Dim key As String, valItem As Variant
    Dim ue2 As String, depCode As String, depText As String
    Dim raCode As String
    Dim sDescRA As String, sDescDep As String
    Dim pgVal As Long
    Dim spgVal As Long
    Dim wb As Workbook, wsTmp As Worksheet

    Set rng = RangoDatosTight(wsSrc, 1, 1)
    If rng Is Nothing Then Exit Function
    Set h = HeaderMapCached(wsSrc, 1)

    cPG = FirstHdr(h, Array("PG"))
    cSpg = FirstHdr(h, Array("Spg"))
    cRA = FirstHdr(h, Array("R. Aux", "R. Aux Código numérico", "R. AUX"))
    cDRA = FirstHdr(h, Array("Descripcin R.Aux.", "Descripcion R.Aux.", "DESCRIPCIN R.AUX."))
    cUE = FirstHdr(h, Array("UE"))
    cDep = FirstHdr(h, Array("Dep", "DEP", "Dep Código numérico", "Dep Codigo numerico", "Dep Código numérico", "Dependencia", "Dependencia Código numérico", "Dependencia Codigo numerico", "Dependencia Código numérico", "Serv", "SERV"))
    cDDep = FirstHdr(h, Array("Descripcin Dep.", "Descripcion Dep.", "DESCRIPCIN DEP.", "Descripcin Dependencia", "Descripcion Dependencia", "DESCRIPCIN DEPENDENCIA", "Descripcin Serv.", "Descripcion Serv.", "DESCRIPCIN SERV."))
    cAsig = FirstHdr(h, Array("Asignado", "Suma de Asignado"))
    cAfec = FirstHdr(h, Array("Afectado", "Suma de Afectado"))

    If cPG * cSpg * cRA * cUE * cDep * cAsig = 0 Then Exit Function

    A_PG = rng.Columns(cPG - rng.Column + 1).Value2
    A_SPG = rng.Columns(cSpg - rng.Column + 1).Value2
    A_RA = rng.Columns(cRA - rng.Column + 1).Value2
    If cDRA > 0 Then A_DRA = rng.Columns(cDRA - rng.Column + 1).Value2
    A_UE = rng.Columns(cUE - rng.Column + 1).Value2
    A_Dep = rng.Columns(cDep - rng.Column + 1).Value2
    If cDDep > 0 Then A_DDep = rng.Columns(cDDep - rng.Column + 1).Value2
    A_As = rng.Columns(cAsig - rng.Column + 1).Value2
    If cAfec > 0 Then A_Af = rng.Columns(cAfec - rng.Column + 1).Value2

    Set dict = CreateObject("Scripting.Dictionary")
    dict.CompareMode = vbTextCompare
    Integridad_MarcarFuente "AsignadosGastos"

    n = rng.Rows.count
    For r = 2 To n
        pgVal = CLngFast(A_PG(r, 1))
        spgVal = CLngFast(A_SPG(r, 1))
        If pgVal = VIA_PG And spgVal = VIA_SPG Then
            If cDRA > 0 Then sDescRA = NzS(A_DRA(r, 1)) Else sDescRA = ""
            raCode = OnlyDigits(NzS(A_RA(r, 1)))
            If cDDep > 0 Then sDescDep = NzS(A_DDep(r, 1)) Else sDescDep = ""
            ue2 = NormalizeUE(A_UE(r, 1))
            If Len(ue2) = 0 Then
                Integridad_RegistrarFuenteSegura INTEGRITY_PRIMARY_SHEET, "AsignadosGastos", _
                    "Asignado", A_As(r, 1), False, "UE_VACIA", _
                    "Viaticos/Asignados fila " & CStr(rng.row + r - 1)
                If cAfec > 0 Then Integridad_RegistrarFuenteSegura INTEGRITY_PRIMARY_SHEET, _
                    "AsignadosGastos", "Afectado", A_Af(r, 1), False, "UE_VACIA", _
                    "Viaticos/Afectado fila " & CStr(rng.row + r - 1)
                GoTo NextR
            End If
            depText = NzS(A_Dep(r, 1))
            depCode = OnlyDigits(depText)
            If Len(depCode) = 0 Then
                Integridad_RegistrarFuenteSegura INTEGRITY_PRIMARY_SHEET, "AsignadosGastos", _
                    "Asignado", A_As(r, 1), False, "DEPENDENCIA_VACIA", _
                    "Viaticos/Asignados fila " & CStr(rng.row + r - 1)
                If cAfec > 0 Then Integridad_RegistrarFuenteSegura INTEGRITY_PRIMARY_SHEET, _
                    "AsignadosGastos", "Afectado", A_Af(r, 1), False, "DEPENDENCIA_VACIA", _
                    "Viaticos/Afectado fila " & CStr(rng.row + r - 1)
                GoTo NextR
            End If
            key = CStr(pgVal) & "-" & CStr(spgVal) & "-" & raCode & "-" & ue2 & "-" & depCode
            Integridad_RegistrarFuenteSegura INTEGRITY_PRIMARY_SHEET, "AsignadosGastos", _
                "Asignado", A_As(r, 1), True, key, _
                "Viaticos/Asignados fila " & CStr(rng.row + r - 1)
            If cAfec > 0 Then Integridad_RegistrarFuenteSegura INTEGRITY_PRIMARY_SHEET, _
                "AsignadosGastos", "Afectado", A_Af(r, 1), True, key, _
                "Viaticos/Afectado fila " & CStr(rng.row + r - 1)
            If Not dict.Exists(key) Then
                dict.Add key, Array(A_PG(r, 1), A_SPG(r, 1), A_RA(r, 1), sDescRA, _
                                    A_UE(r, 1), ue2, depText, depCode, 0#, 0#)
            End If
            valItem = dict(key)
            valItem(8) = valItem(8) + CDblFast(A_As(r, 1))
            If cAfec > 0 Then valItem(9) = valItem(9) + CDblFast(A_Af(r, 1))
            dict(key) = valItem
        End If
NextR:
    Next r
    Set wb = wsSrc.parent
    On Error Resume Next
    Application.DisplayAlerts = False
    wb.Sheets("ValoresViaticos").Delete
    Application.DisplayAlerts = True
    On Error GoTo 0
        Set wsTmp = wb.Sheets.Add
    wsTmp.name = "ValoresViaticos"
    wsTmp.Range("A1:K1").Value2 = Array( _
        "PG", "Spg", "R. Aux", "Descripcin R.Aux.", _
        "UE", "UE2", "Dep", "Cod Dep", _
        "Asignado", "Afectado", "CONCATENAR")

    If dict.count > 0 Then
        Dim out() As Variant, keys As Variant, i As Long
        keys = dict.keys
        ReDim out(1 To dict.count, 1 To 11)
        For i = 0 To dict.count - 1
            valItem = dict(keys(i))
            out(i + 1, 1) = valItem(0)
            out(i + 1, 2) = valItem(1)
            out(i + 1, 3) = valItem(2)
            out(i + 1, 4) = valItem(3)
            out(i + 1, 5) = valItem(4)
            out(i + 1, 6) = valItem(5)
            out(i + 1, 7) = valItem(6)
            out(i + 1, 8) = valItem(7)
            out(i + 1, 9) = valItem(8)
            out(i + 1, 10) = valItem(9)
            out(i + 1, 11) = keys(i)
        Next i
        wsTmp.Range("A2").Resize(dict.count, 11).Value2 = out
    End If
    Set CrearValoresViaticos_SinPivot = wsTmp
End Function

Private Function EsLineaViaticos(ByVal codigoRAux As Variant, _
                                 ByVal descRAux As Variant, _
                                 ByVal descServ As Variant) As Boolean
    If EsCodigoViaticos(codigoRAux) Then
        EsLineaViaticos = True
    ElseIf EsDescripcionViaticos(descRAux) Then
        EsLineaViaticos = True
    ElseIf EsDescripcionViaticos(descServ) Then
        EsLineaViaticos = True
    End If
End Function

Private Function EsCodigoViaticos(ByVal codigo As Variant) As Boolean
    Dim pref As String
    pref = PrimerosTresDigitos(codigo)
    Select Case pref
        Case "142", "143"
            EsCodigoViaticos = True
    End Select
End Function

Private Function PrimerosTresDigitos(ByVal valor As Variant) As String
    Dim s As String
    Dim i As Long
    Dim ch As String
    Dim res As String

    If IsError(valor) Then Exit Function
    s = CStr(valor)
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If ch >= "0" And ch <= "9" Then
            res = res & ch
            If Len(res) = 3 Then Exit For
        End If
    Next i
    PrimerosTresDigitos = res
End Function

Private Function EsDescripcionViaticos(ByVal texto As Variant) As Boolean
    Dim norm As String
    norm = NormalizarTextoViaticos(texto)
    If Len(norm) = 0 Then Exit Function
    If InStr(norm, "VIATIC") > 0 Then
        EsDescripcionViaticos = True
    ElseIf InStr(norm, "PASAJES") > 0 Then
        EsDescripcionViaticos = True
    End If
End Function

Private Function NormalizarTextoViaticos(ByVal texto As Variant) As String
    Dim t As String
    If IsError(texto) Then Exit Function
    If IsNull(texto) Then Exit Function
    t = CStr(texto)
    If Len(t) = 0 Then Exit Function
    t = UCase$(t)
    t = Replace(t, "", "A")
    t = Replace(t, "", "A")
    t = Replace(t, "", "A")
    t = Replace(t, "", "A")
    t = Replace(t, "", "A")
    t = Replace(t, "", "E")
    t = Replace(t, "", "E")
    t = Replace(t, "", "E")
    t = Replace(t, "", "E")
    t = Replace(t, "", "I")
    t = Replace(t, "", "I")
    t = Replace(t, "", "I")
    t = Replace(t, "", "I")
    t = Replace(t, "", "O")
    t = Replace(t, "", "O")
    t = Replace(t, "", "O")
    t = Replace(t, "", "O")
    t = Replace(t, "", "O")
    t = Replace(t, "", "U")
    t = Replace(t, "", "U")
    t = Replace(t, "", "U")
    t = Replace(t, "", "U")
    t = Replace(t, "", "N")
    NormalizarTextoViaticos = t

End Function

Private Sub Paso2_VIA_CrearReporte(ByVal wsValores As Worksheet, _
                                   ByRef wsRep As Worksheet, _
                                   ByRef firstRow As Long, _
                                   ByRef lastRow As Long, _
                                   ByVal wb As Workbook)

    Paso2_GO_CrearReporte wsValores, wsRep, firstRow, lastRow, wb
    If wsRep Is Nothing Then Exit Sub
    With wsRep
        .Cells(2, 6).Value2 = "Cod UE"
        .Cells(2, 7).Value2 = "Dep"
        .Cells(2, 8).Value2 = "Cod Dep"
    End With

    If lastRow >= firstRow Then
        Dim arrDep As Variant, arrCod() As Variant
        Dim rCount As Long, idx As Long
        arrDep = wsRep.Range(wsRep.Cells(firstRow, 7), wsRep.Cells(lastRow, 7)).Value2
        rCount = UBound(arrDep, 1)
        If rCount > 0 Then
            ReDim arrCod(1 To rCount, 1 To 1)
            For idx = 1 To rCount
                arrCod(idx, 1) = OnlyDigits(NzS(arrDep(idx, 1)))
            Next idx
            wsRep.Range(wsRep.Cells(firstRow, 8), wsRep.Cells(lastRow, 8)).Value2 = arrCod
        End If
    End If

    On Error Resume Next
    wsRep.name = "Viaticos"
    On Error GoTo 0

End Sub

Private Sub ProcesarEjecucionesPorMes_SinPivot_VIA( _
    ByVal wsRep As Worksheet, ByVal firstRow As Long, ByVal lastRow As Long, _
    ByRef fechaRep As Date, Optional ByVal rowByKey As Object = Nothing)

    If wsRep Is Nothing Or lastRow < firstRow Then Exit Sub



    Dim ult As String: ult = UltimoExcelPorCreacion(PathEjecuciones())

    If Len(ult) = 0 Then Exit Sub

    fechaRep = FileCreationDate(ult)

    LogAdd "EJEC_VIA", "Fuente", ult



    Dim wb As Workbook, ws As Worksheet, rng As Range, h As Object

    Dim cPG As Long, cSpg As Long, cRAux As Long, cUE As Long, cDep As Long

    Dim cF As Long, cI As Long, cE As Long

    Dim A_PG As Variant, A_SPG As Variant, A_RA As Variant, A_UE As Variant, A_Dep As Variant

    Dim A_F As Variant, A_I As Variant, A_E As Variant

    Dim r As Long, inact As VbMsgBoxResult



    Set wb = AbrirLigero(ult, True): If wb Is Nothing Then Exit Sub

    Set ws = wb.Sheets(1)



    If Not gTieneDecisionInactivas Then gProcesarInactivas = PreguntarInactivas(): gTieneDecisionInactivas = True

    inact = gProcesarInactivas



    Set rng = RangoDatosTight(ws, 1, 1): If rng Is Nothing Then wb.Close False: Exit Sub

    Set h = HeaderMapCached(ws, 1)



    cPG = FirstHdr(h, Array("PG Código numérico", "PG Codigo numerico", "PG Código numérico", "PG CODIGO NUMERICO", "PG"))

    cSpg = FirstHdr(h, Array("Spg Código numérico", "Spg Codigo numerico", "Spg Código numérico", "SPG CODIGO NUMERICO", "SPG"))

    cRAux = FirstHdr(h, Array("R. Aux Código numérico", "R. Aux Codigo numerico", "R. Aux Código numérico", "R. AUX CODIGO NUMERICO", "R. Aux"))

    cUE = FirstHdr(h, Array("UE Código numérico", "UE Codigo numerico", "UE Código numérico", "UE CODIGO NUMERICO", "UE"))

    cDep = FirstHdr(h, Array("Dep Código numérico", "Dep Codigo numerico", "Dep Código numérico", "DEP CODIGO NUMERICO", "Dep", "Dependencia", "Dependencia Código numérico", "Dependencia Codigo numerico", "Dependencia Código numérico", "Serv Código numérico", "Serv Codigo numerico", "Serv Código numérico", "SERV CODIGO NUMERICO", "Serv"))

    cF = FirstHdr(h, Array("Fecha valor", "FECHA VALOR", "FECHA"))

    cI = FirstHdr(h, Array("Importe moneda nacional", "IMPORTE MONEDA NACIONAL", "IMPORTE", "MONTO"))

    cE = FirstHdr(h, Array("Estado", "ESTADO"))



    If cPG * cSpg * cRAux * cUE * cDep * cF * cI = 0 Then wb.Close False: Exit Sub
    Integridad_MarcarFuente "Ejecuciones"



    A_PG = rng.Columns(cPG - rng.Column + 1).Value2

    A_SPG = rng.Columns(cSpg - rng.Column + 1).Value2

    A_RA = rng.Columns(cRAux - rng.Column + 1).Value2

    A_UE = rng.Columns(cUE - rng.Column + 1).Value2

    A_Dep = rng.Columns(cDep - rng.Column + 1).Value2

    A_F = rng.Columns(cF - rng.Column + 1).Value2

    A_I = rng.Columns(cI - rng.Column + 1).Value2

    If cE > 0 Then A_E = rng.Columns(cE - rng.Column + 1).Value2



    Dim n As Long: n = lastRow - firstRow + 1

    Dim out() As Double: ReDim out(1 To n, 1 To 12)

    Dim k As String, rr As Long, mm As Long

    Dim depKey As String, ueKey As String, raKeyVal As String



    For r = 2 To rng.Rows.count

        If CLngFast(A_PG(r, 1)) = VIA_PG And CLngFast(A_SPG(r, 1)) = VIA_SPG Then

            If (cE = 0) Or (inact = vbYes) Or (CStr(A_E(r, 1)) = ITEM_ACTIVA) Then

                If IsDate(A_F(r, 1)) Then

                    mm = Month(CDate(A_F(r, 1)))

                ElseIf IsNumeric(A_F(r, 1)) Then

                    mm = Month(CDate(CDbl(A_F(r, 1))))

                Else

                    mm = TryGetMonth(A_F(r, 1))

                End If

                If mm >= 1 And mm <= 12 Then

                    ueKey = NormalizeUE(A_UE(r, 1))

                    depKey = OnlyDigits(NzS(A_Dep(r, 1)))

                    raKeyVal = OnlyDigits(NzS(A_RA(r, 1)))

                    If Len(ueKey) > 0 And Len(depKey) > 0 Then
                        k = CStr(VIA_PG) & "-" & CStr(VIA_SPG) & "-" & _
                            raKeyVal & "-" & ueKey & "-" & depKey

                        If rowByKey.Exists(k) Then

                            rr = rowByKey(k)

                            If Integridad_RegistrarFuenteSegura(wsRep.name, "Ejecuciones", _
                                Integridad_MesHeader(mm), A_I(r, 1), True, k, _
                                "Viaticos/Ejecuciones fila " & CStr(rng.row + r - 1)) Then _
                                out(rr, mm) = out(rr, mm) + CDblFast(A_I(r, 1))

                        Else
                            Integridad_RegistrarFuenteSegura wsRep.name, "Ejecuciones", _
                                Integridad_MesHeader(mm), A_I(r, 1), False, k, _
                                "Viaticos/Ejecuciones fila " & CStr(rng.row + r - 1)
                        End If
                    Else
                        Integridad_RegistrarFuenteSegura wsRep.name, "Ejecuciones", _
                            Integridad_MesHeader(mm), A_I(r, 1), False, "CLAVE_VACIA", _
                            "Viaticos/Ejecuciones fila " & CStr(rng.row + r - 1)
                    End If

                Else
                    Integridad_RegistrarProblema "Viaticos/Ejecuciones fila " & _
                        CStr(rng.row + r - 1) & ": fecha invalida."
                End If

            End If

        End If

NextEjecRow:
    Next r



    wsRep.Range(wsRep.Cells(firstRow, 11), wsRep.Cells(lastRow, 22)).Value2 = out

    wb.Close False


End Sub

Private Sub ProcesarCompromisosAcumulado_SinPivot_VIA( _
    ByVal wsRep As Worksheet, ByVal firstRow As Long, ByVal lastRow As Long, _
    ByRef fechaComp As Date, Optional ByVal rowByKey As Object = Nothing)

    If wsRep Is Nothing Or lastRow < firstRow Then Exit Sub

    Dim ult As String: ult = UltimoExcelPorCreacion(PathCompromisos(), 15#)
    If Len(ult) = 0 Then Exit Sub
    fechaComp = FileDateTime(ult)
    LogAdd "COMP_VIA", "Fuente", ult

    Dim wb As Workbook, ws As Worksheet, rng As Range, h As Object
    Dim cPG As Long, cSpg As Long, cRAux As Long, cUE As Long, cDep As Long
    Dim cI As Long, cE As Long
    Dim A_PG As Variant, A_SPG As Variant, A_RA As Variant, A_UE As Variant, A_Dep As Variant
    Dim A_I As Variant, A_E As Variant
    Dim r As Long, inact As VbMsgBoxResult
    Dim depKey As String, ueKey As String, raKeyVal As String, k As String, rr As Long

    Set wb = AbrirLigero(ult, True): If wb Is Nothing Then Exit Sub
    Set ws = wb.Sheets(1)

    If Not gTieneDecisionInactivas Then gProcesarInactivas = PreguntarInactivas(): gTieneDecisionInactivas = True
    inact = gProcesarInactivas

    Set rng = RangoDatosTight(ws, 1, 1): If rng Is Nothing Then wb.Close False: Exit Sub
    Set h = HeaderMapCached(ws, 1)

    cPG = FirstHdr(h, Array("PG Código numérico", "PG Codigo numerico", "PG Código numérico", "PG CODIGO NUMERICO", "PG"))
    cSpg = FirstHdr(h, Array("Spg Código numérico", "Spg Codigo numerico", "Spg Código numérico", "SPG CODIGO NUMERICO", "SPG"))
    cRAux = FirstHdr(h, Array("R. Aux Código numérico", "R. Aux Codigo numerico", "R. Aux Código numérico", "R. AUX CODIGO NUMERICO", "R. Aux"))
    cUE = FirstHdr(h, Array("UE Código numérico", "UE Codigo numerico", "UE Código numérico", "UE CODIGO NUMERICO", "UE"))
    cDep = FirstHdr(h, Array("Dep Código numérico", "Dep Codigo numerico", "Dep Código numérico", "DEP CODIGO NUMERICO", "Dep", "Dependencia", "Dependencia Código numérico", "Dependencia Codigo numerico", "Dependencia Código numérico", "Serv Código numérico", "Serv Codigo numerico", "Serv Código numérico", "SERV CODIGO NUMERICO", "Serv"))
    cI = FirstHdr(h, Array("Importe moneda nacional", "IMPORTE MONEDA NACIONAL", "IMPORTE", "MONTO"))
    cE = FirstHdr(h, Array("Estado", "ESTADO"))

    If cPG * cSpg * cRAux * cUE * cDep * cI = 0 Then wb.Close False: Exit Sub
    Integridad_MarcarFuente "Compromisos"

    A_PG = rng.Columns(cPG - rng.Column + 1).Value2
    A_SPG = rng.Columns(cSpg - rng.Column + 1).Value2
    A_RA = rng.Columns(cRAux - rng.Column + 1).Value2
    A_UE = rng.Columns(cUE - rng.Column + 1).Value2
    A_Dep = rng.Columns(cDep - rng.Column + 1).Value2
    A_I = rng.Columns(cI - rng.Column + 1).Value2
    If cE > 0 Then A_E = rng.Columns(cE - rng.Column + 1).Value2

    Dim n As Long: n = lastRow - firstRow + 1
    Dim out() As Double: ReDim out(1 To n, 1 To 1)

    For r = 2 To rng.Rows.count
        If CLngFast(A_PG(r, 1)) = VIA_PG And CLngFast(A_SPG(r, 1)) = VIA_SPG Then
            If (cE = 0) Or (inact = vbYes) Or (CStr(A_E(r, 1)) = ITEM_ACTIVA) Then
                ueKey = NormalizeUE(A_UE(r, 1))
                depKey = OnlyDigits(NzS(A_Dep(r, 1)))
                raKeyVal = OnlyDigits(NzS(A_RA(r, 1)))
                If Len(ueKey) > 0 And Len(depKey) > 0 Then
                    k = CStr(VIA_PG) & "-" & CStr(VIA_SPG) & "-" & _
                        raKeyVal & "-" & ueKey & "-" & depKey
                    If rowByKey.Exists(k) Then
                        rr = rowByKey(k)
                        If Integridad_RegistrarFuenteSegura(wsRep.name, "Compromisos", _
                            "Comprometido", A_I(r, 1), True, k, _
                            "Viaticos/Compromisos fila " & CStr(rng.row + r - 1)) Then _
                            out(rr, 1) = out(rr, 1) + CDblFast(A_I(r, 1))
                    Else
                        Integridad_RegistrarFuenteSegura wsRep.name, "Compromisos", _
                            "Comprometido", A_I(r, 1), False, k, _
                            "Viaticos/Compromisos fila " & CStr(rng.row + r - 1)
                    End If
                Else
                    Integridad_RegistrarFuenteSegura wsRep.name, "Compromisos", _
                        "Comprometido", A_I(r, 1), False, "CLAVE_VACIA", _
                        "Viaticos/Compromisos fila " & CStr(rng.row + r - 1)
                End If
            End If
        End If
NextCompRow:
    Next r

    wsRep.Range(wsRep.Cells(firstRow, 25), wsRep.Cells(lastRow, 25)).Value2 = out
    wb.Close False
End Sub

Private Sub Paso5_VIA_FinYGuardar( _
    ByVal wsRep As Worksheet, ByVal firstRow As Long, ByVal lastRow As Long, ByVal fechaRep As Date)

    If wsRep Is Nothing Or lastRow < firstRow Then Exit Sub

    Dim n As Long: n = lastRow - firstRow + 1

    Dim headerRow As Long: headerRow = firstRow - 1
    Dim h As Object: Set h = HeaderMapCached(wsRep, headerRow)
    If h Is Nothing Then Exit Sub

    Dim cAsignado As Long, cAcumulado As Long, cAfectado As Long
    Dim cComprometido As Long, cCompNoLiq As Long, cSaldo As Long
    Dim cPctEjec As Long, cPctComp As Long, cConcat As Long
    Dim monthNames As Variant, monthCols(1 To 12) As Long
    Dim j As Long

    cAsignado = FirstHdr(h, Array("Asignado"))
    cAcumulado = FirstHdr(h, Array("Acumulado"))
    cAfectado = FirstHdr(h, Array("Afectado"))
    cComprometido = FirstHdr(h, Array("Comprometido"))
    cCompNoLiq = FirstHdr(h, Array("Comp. no liq.", "Comp. no liq"))
    cSaldo = FirstHdr(h, Array("Saldo"))
    cPctEjec = FirstHdr(h, Array("% Ejecutado", "% Ejec"))
    cPctComp = FirstHdr(h, Array("% Comp", "% Comp."))
    cConcat = FirstHdr(h, Array("CONCATENAR"))

    monthNames = Array("Ene", "Feb", "Mar", "Abr", "May", "Jun", "Jul", "Ago", "Set", "Oct", "Nov", "Dic")
    For j = 0 To 11
        monthCols(j + 1) = FirstHdr(h, Array(monthNames(j)))
    Next j

    Dim arrAsignado As Variant, arrComp As Variant
    Dim arrMes() As Variant
    ReDim arrMes(1 To n, 1 To 12)

    If cAsignado > 0 Then
        arrAsignado = wsRep.Range(wsRep.Cells(firstRow, cAsignado), wsRep.Cells(lastRow, cAsignado)).Value2
    End If
    If cComprometido > 0 Then
        arrComp = wsRep.Range(wsRep.Cells(firstRow, cComprometido), wsRep.Cells(lastRow, cComprometido)).Value2
    End If

    Dim colVals As Variant
    Dim i As Long
    For j = 1 To 12
        If monthCols(j) > 0 Then
            colVals = wsRep.Range(wsRep.Cells(firstRow, monthCols(j)), wsRep.Cells(lastRow, monthCols(j))).Value2
            For i = 1 To n
                arrMes(i, j) = colVals(i, 1)
            Next i
        End If
    Next j

    Dim arrAcum() As Double, arrSaldo() As Double, arrPEjec() As Double
    Dim arrCompNoLiq() As Double
    ReDim arrAcum(1 To n, 1 To 1)
    ReDim arrSaldo(1 To n, 1 To 1)
    ReDim arrPEjec(1 To n, 1 To 1)
    ReDim arrCompNoLiq(1 To n, 1 To 1)

    Dim s As Double, a As Double, compVal As Double
    For i = 1 To n
        s = 0
        For j = 1 To 12
            If IsNumeric(arrMes(i, j)) Then s = s + CDbl(arrMes(i, j))
        Next j
        arrAcum(i, 1) = s

        a = 0
        If cAsignado > 0 Then
            If IsArray(arrAsignado) Then
                If IsNumeric(arrAsignado(i, 1)) Then a = CDbl(arrAsignado(i, 1))
            ElseIf IsNumeric(arrAsignado) Then
                a = CDbl(arrAsignado)
            End If
        End If

        arrSaldo(i, 1) = a - s
        If a <> 0 Then
            arrPEjec(i, 1) = s / a
        Else
            arrPEjec(i, 1) = 0
        End If

        compVal = 0
        If cComprometido > 0 Then
            If IsArray(arrComp) Then
                If IsNumeric(arrComp(i, 1)) Then compVal = CDbl(arrComp(i, 1))
            ElseIf IsNumeric(arrComp) Then
                compVal = CDbl(arrComp)
            End If
        End If
        arrCompNoLiq(i, 1) = compVal - s
    Next i

    If cComprometido > 0 Then
        wsRep.Columns(cComprometido).Delete
        If cAsignado > cComprometido Then cAsignado = cAsignado - 1
        If cAcumulado > cComprometido Then cAcumulado = cAcumulado - 1
        If cAfectado > cComprometido Then cAfectado = cAfectado - 1
        If cCompNoLiq > cComprometido Then cCompNoLiq = cCompNoLiq - 1
        If cSaldo > cComprometido Then cSaldo = cSaldo - 1
        If cPctEjec > cComprometido Then cPctEjec = cPctEjec - 1
        If cPctComp > cComprometido Then cPctComp = cPctComp - 1
        For j = 1 To 12
            If monthCols(j) > cComprometido Then monthCols(j) = monthCols(j) - 1
        Next j
    End If

    If cConcat > 0 Then
        wsRep.Columns(cConcat).Delete
        If cAsignado > cConcat Then cAsignado = cAsignado - 1
        If cAcumulado > cConcat Then cAcumulado = cAcumulado - 1
        If cAfectado > cConcat Then cAfectado = cAfectado - 1
        If cCompNoLiq > cConcat Then cCompNoLiq = cCompNoLiq - 1
        If cSaldo > cConcat Then cSaldo = cSaldo - 1
        If cPctEjec > cConcat Then cPctEjec = cPctEjec - 1
        If cPctComp > cConcat Then cPctComp = cPctComp - 1
        For j = 1 To 12
            If monthCols(j) > cConcat Then monthCols(j) = monthCols(j) - 1
        Next j
    End If

    If cPctComp > 0 Then
        wsRep.Columns(cPctComp).Delete
        If cAsignado > cPctComp Then cAsignado = cAsignado - 1
        If cAcumulado > cPctComp Then cAcumulado = cAcumulado - 1
        If cAfectado > cPctComp Then cAfectado = cAfectado - 1
        If cCompNoLiq > cPctComp Then cCompNoLiq = cCompNoLiq - 1
        If cSaldo > cPctComp Then cSaldo = cSaldo - 1
        If cPctEjec > cPctComp Then cPctEjec = cPctEjec - 1
        For j = 1 To 12
            If monthCols(j) > cPctComp Then monthCols(j) = monthCols(j) - 1
        Next j
        cPctComp = 0
    End If

    If cAcumulado > 0 Then
        wsRep.Range(wsRep.Cells(firstRow, cAcumulado), wsRep.Cells(lastRow, cAcumulado)).Value2 = arrAcum
    End If
    If cCompNoLiq > 0 Then
        wsRep.Range(wsRep.Cells(firstRow, cCompNoLiq), wsRep.Cells(lastRow, cCompNoLiq)).Value2 = arrCompNoLiq
    End If
    If cSaldo > 0 Then
        wsRep.Range(wsRep.Cells(firstRow, cSaldo), wsRep.Cells(lastRow, cSaldo)).Value2 = arrSaldo
    End If
    If cPctEjec > 0 Then
        wsRep.Range(wsRep.Cells(firstRow, cPctEjec), wsRep.Cells(lastRow, cPctEjec)).Value2 = arrPEjec
    End If

    Dim lastDataCol As Long
    lastDataCol = wsRep.Cells(headerRow, wsRep.Columns.count).End(xlToLeft).Column

    Dim col As Variant
    Dim ensureCols As Variant
    ensureCols = Array(cAsignado, cAcumulado, cAfectado, cCompNoLiq, cSaldo, cPctEjec)
    For Each col In ensureCols
        If col > lastDataCol Then lastDataCol = col
    Next col
    For j = 1 To 12
        If monthCols(j) > lastDataCol Then lastDataCol = monthCols(j)
    Next j

    If lastRow >= firstRow Then
        With wsRep.Sort
            .SortFields.Clear
            .SortFields.Add key:=wsRep.Range(wsRep.Cells(firstRow, 3), wsRep.Cells(lastRow, 3)), _
                SortOn:=xlSortOnValues, Order:=xlAscending, DataOption:=xlSortNormal
            .SortFields.Add key:=wsRep.Range(wsRep.Cells(firstRow, 5), wsRep.Cells(lastRow, 5)), _
                SortOn:=xlSortOnValues, Order:=xlAscending, DataOption:=xlSortNormal
            .SortFields.Add key:=wsRep.Range(wsRep.Cells(firstRow, 7), wsRep.Cells(lastRow, 7)), _
                SortOn:=xlSortOnValues, Order:=xlAscending, DataOption:=xlSortNormal
            .SetRange wsRep.Range(wsRep.Cells(firstRow, 1), wsRep.Cells(lastRow, lastDataCol))
            .header = xlNo
            .MatchCase = False
            .Orientation = xlTopToBottom
            .SortMethod = xlPinYin
            .Apply
        End With
    End If

    With wsRep
        For j = 1 To 12
            If monthCols(j) > 0 Then
                .Range(.Cells(firstRow, monthCols(j)), .Cells(lastRow, monthCols(j))).NumberFormat = "#,##0"
            End If
        Next j

        Dim numericCols As Variant
        numericCols = Array(cAsignado, cAcumulado, cAfectado, cCompNoLiq, cSaldo)
        For Each col In numericCols
            If col > 0 Then
                .Range(.Cells(firstRow, col), .Cells(lastRow, col)).NumberFormat = "#,##0"
            End If
        Next col

        If cPctEjec > 0 Then
            .Range(.Cells(firstRow, cPctEjec), .Cells(lastRow, cPctEjec)).NumberFormat = "0.00%"
        End If

        AplicarZebra wsRep, firstRow, lastRow, lastDataCol
    End With

    Dim filaTot As Long
    On Error Resume Next
    filaTot = wsRep.names("FilaTotales").RefersToRange.row
    On Error GoTo 0
    If filaTot > 0 Then
        For j = 1 To 12
            If monthCols(j) > 0 Then wsRep.Cells(filaTot, monthCols(j)).NumberFormat = "#,##0"
        Next j

        Dim totCols As Variant
        totCols = Array(cAsignado, cAcumulado, cAfectado, cCompNoLiq, cSaldo)
        For Each col In totCols
            If col > 0 Then wsRep.Cells(filaTot, col).NumberFormat = "#,##0"
        Next col

        If cPctEjec > 0 And cAsignado > 0 And cAcumulado > 0 Then
            wsRep.Cells(filaTot, cPctEjec).formulaR1C1 = "=IFERROR(RC[" & (cAcumulado - cPctEjec) & "]/RC[" & (cAsignado - cPctEjec) & "],0)"
            wsRep.Cells(filaTot, cPctEjec).NumberFormat = "0.00%"
        End If

        wsRep.Rows(filaTot).Font.Bold = True
    End If

    RecalcularFilaTotales wsRep

    AgregarCuadroResumen_VIA wsRep, firstRow, lastRow, fechaRep
    GenerarHojaCuposViaticos wsRep, firstRow, lastRow, fechaRep

    On Error Resume Next
    Application.DisplayAlerts = False
    wsRep.parent.Worksheets("Log").Delete
    Application.DisplayAlerts = True
    On Error GoTo 0

    MigrarLogAlReporte wsRep.parent
    On Error Resume Next
    FormatearHojaLog Nothing
    On Error GoTo 0

    With wsRep
        .Range(.Cells(1, 1), .Cells(1, lastDataCol)).EntireColumn.AutoFit
        On Error Resume Next
        .Activate
        With .parent.Windows(1)
            .FreezePanes = False
            .SplitRow = 0
            .SplitColumn = 0
        End With
        .Range("A3").Select
        With .parent.Windows(1)
            .FreezePanes = True
        End With
        On Error GoTo 0
    End With

    GuardarReporteViaticos wsRep, fechaRep

End Sub

Private Sub AgregarCuadroResumen_VIA( _
    ByVal wsRep As Worksheet, ByVal firstRow As Long, ByVal lastRow As Long, ByVal fechaRep As Date)

    Dim anio As Long, inicio As Date, sig As Date
    anio = Year(fechaRep)
    inicio = DateSerial(anio, 1, 1)
    sig = DateSerial(anio + 1, 1, 1)

    Dim pctLineal As Double
    If sig > inicio Then
        pctLineal = (DateDiff("d", inicio, fechaRep) + 1) / (sig - inicio)
    Else
        pctLineal = 0
    End If

    Dim filaTot As Long
    On Error Resume Next
    filaTot = wsRep.names("FilaTotales").RefersToRange.row
    On Error GoTo 0
    If filaTot = 0 Then Exit Sub

    Dim headerRow As Long: headerRow = firstRow - 1
    Dim h As Object: Set h = HeaderMapCached(wsRep, headerRow)
    Dim cPctEjec As Long
    If Not h Is Nothing Then
        cPctEjec = FirstHdr(h, Array("% Ejecutado", "% Ejec"))
    End If
    If cPctEjec = 0 Then Exit Sub

    Dim r0 As Long: r0 = filaTot + 2
    Dim c0 As Long: c0 = cPctEjec - 2
    If c0 < 2 Then c0 = 2

    With wsRep
        .Range(.Cells(r0 + 0, c0), .Cells(r0 + 0, c0 + 1)).Merge
        .Range(.Cells(r0 + 1, c0), .Cells(r0 + 1, c0 + 1)).Merge
        .Range(.Cells(r0 + 2, c0), .Cells(r0 + 2, c0 + 1)).Merge

        .Cells(r0 + 0, c0).Value2 = "Ejec. lineal"
        .Cells(r0 + 1, c0).Value2 = "Ejec. real"
        .Cells(r0 + 2, c0).Value2 = "Diferencia"

        .Cells(r0 + 0, c0 + 2).Value2 = pctLineal
        .Cells(r0 + 1, c0 + 2).formula = "=" & .Cells(filaTot, cPctEjec).Address(False, False)
        .Cells(r0 + 2, c0 + 2).formula = "=" & .Cells(r0 + 0, c0 + 2).Address(False, False) & _
            "-" & .Cells(r0 + 1, c0 + 2).Address(False, False)
        .Range(.Cells(r0, c0 + 2), .Cells(r0 + 2, c0 + 2)).NumberFormat = "0.00%"

        With .Range(.Cells(r0, c0), .Cells(r0 + 2, c0 + 2))
            .Font.name = "Calibri"
            .Font.Size = 10
            .Borders(xlEdgeLeft).Weight = xlThin
            .Borders(xlEdgeTop).Weight = xlThin
            .Borders(xlEdgeBottom).Weight = xlThin
            .Borders(xlEdgeRight).Weight = xlThin
            .Borders(xlInsideVertical).Weight = xlThin
            .Borders(xlInsideHorizontal).Weight = xlThin
        End With
        .Range(.Cells(r0, c0), .Cells(r0 + 2, c0 + 1)).Interior.Color = RGB(230, 230, 230)
    End With

    Dim rE As Range, celLinea As Range
    With wsRep
        Set celLinea = .Cells(r0, c0 + 2)
        Set rE = .Range(.Cells(firstRow, cPctEjec), .Cells(lastRow, cPctEjec))
    End With
    If Not rE Is Nothing Then
        On Error Resume Next
        rE.FormatConditions.Delete
        On Error GoTo 0
        With rE.FormatConditions.Add(Type:=xlExpression, _
            Formula1:="=" & rE.Cells(1, 1).Address(False, False) & ">" & celLinea.Address(True, True))
            .Interior.Color = RGB(255, 192, 0)
            .Font.Bold = True
            .Font.Color = vbBlack
        End With
    End If

End Sub
Private Sub GenerarHojaResumen( _
    ByVal wsRep As Worksheet, _
    ByVal firstRow As Long, _
    ByVal lastRow As Long, _
    ByVal fechaRep As Date)

    ' Compatibilidad: en algunas versiones del libro se llama GenerarHojaResumen.
    ' El código original renombr la rutina a GenerarHojaCuposViaticos sin
    ' actualizar todas las llamadas, lo que produce un error de compilacin.
    ' Reutilizamos la implementacin actual para evitar duplicar la lgica.
    GenerarHojaCuposViaticos wsRep, firstRow, lastRow, fechaRep

End Sub

Private Sub GenerarHojaPostulantes( _
    ByVal wsRep As Worksheet, _
    ByVal firstRow As Long, _
    ByVal lastRow As Long, _
    ByVal fechaRep As Date)

    ' Compatibilidad: algunos libros antiguos invocan GenerarHojaPostulantes.
    ' El nombre actual de la rutina es GenerarHojaCuposViaticos, por lo que
    ' encauzamos la llamada para evitar errores de compilacin en versiones
    ' legacy del archivo.
    GenerarHojaCuposViaticos wsRep, firstRow, lastRow, fechaRep

End Sub

Private Sub GenerarCuposViaticos( _
    ByVal wsVia As Worksheet, _
    ByVal firstRow As Long, _
    ByVal lastRow As Long, _
    ByVal fechaRep As Date)

    ' Compatibilidad: alias conservado para libros que llaman a GenerarCuposViaticos.
    GenerarHojaCuposViaticos wsVia, firstRow, lastRow, fechaRep

End Sub

Private Sub GenerarHojaCuposViaticos( _
    ByVal wsVia As Worksheet, _
    ByVal firstRow As Long, _
    ByVal lastRow As Long, _
    ByVal fechaRep As Date)

    On Error GoTo EH

    If wsVia Is Nothing Then Exit Sub
    If lastRow < firstRow Then Exit Sub

    Dim wb As Workbook: Set wb = wsVia.parent
    Dim dict As Object: Set dict = CreateObject("Scripting.Dictionary")
    dict.CompareMode = vbTextCompare
    Dim excluidos As Object: Set excluidos = CreateObject("Scripting.Dictionary")
    excluidos.CompareMode = vbTextCompare

    Dim headers As Variant
    headers = Array("PG", "Spg", "UE", "Cod UE", "Dep", "Cod Dep", "Cupo", "Asignado", _
                    "Ene", "Feb", "Mar", "Abr", "May", "Jun", "Jul", "Ago", "Set", "Oct", "Nov", "Dic", _
                    "Acumulado", "Afectado", "Saldo", "% Ejecutado")

    Dim headerRowVia As Long: headerRowVia = firstRow - 1
    Dim hVia As Object: Set hVia = HeaderMapCached(wsVia, headerRowVia)
    If hVia Is Nothing Then
        LogAdd "CUPOS_VIA", "Header faltante", "Via"
        Exit Sub
    End If

    Dim cPG As Long, cSpg As Long, cRAux As Long, cRAuxDesc As Long
    Dim cUE As Long, cUECod As Long, cDep As Long, cDepCod As Long
    Dim cAsignadoSrc As Long, cAfectadoSrc As Long
    Dim monthNames As Variant, monthColsVia(1 To 12) As Long
    Dim j As Long

    cPG = FirstHdr(hVia, Array("PG"))
    If cPG <= 0 Then LogAdd "CUPOS_VIA", "Header faltante", "PG"
    cSpg = FirstHdr(hVia, Array("Spg"))
    If cSpg <= 0 Then LogAdd "CUPOS_VIA", "Header faltante", "Spg"
    cRAux = FirstHdr(hVia, Array("R. Aux"))
    If cRAux <= 0 Then LogAdd "CUPOS_VIA", "Header faltante", "R. Aux"
    cRAuxDesc = FirstHdr(hVia, Array("Descripcin R.Aux.", "Descripcion R.Aux."))
    cUE = FirstHdr(hVia, Array("UE"))
    If cUE <= 0 Then LogAdd "CUPOS_VIA", "Header faltante", "UE"
    cUECod = FirstHdr(hVia, Array("Cod UE", "UE Código", "UE Codigo", "UE Código numérico", "UE Codigo numerico"))
    If cUECod <= 0 Then LogAdd "CUPOS_VIA", "Header faltante", "Cod UE"
    cDep = FirstHdr(hVia, Array("Dep", "Dependencia", "Serv"))
    If cDep <= 0 Then LogAdd "CUPOS_VIA", "Header faltante", "Dep"
    cDepCod = FirstHdr(hVia, Array("Cod Dep", "Dep Código", "Dep Codigo", "Dep Código numérico", "Dep Codigo numerico", _
                                   "Dependencia Código numérico", "Dependencia Codigo numerico", _
                                   "Serv Código numérico", "Serv Codigo numerico"))
    If cDepCod <= 0 Then LogAdd "CUPOS_VIA", "Header faltante", "Dep Código"
    cAsignadoSrc = FirstHdr(hVia, Array("Asignado"))
    If cAsignadoSrc <= 0 Then LogAdd "CUPOS_VIA", "Header faltante", "Asignado"
    cAfectadoSrc = FirstHdr(hVia, Array("Afectado"))
    If cAfectadoSrc <= 0 Then LogAdd "CUPOS_VIA", "Header faltante", "Afectado"

    monthNames = Array("Ene", "Feb", "Mar", "Abr", "May", "Jun", "Jul", "Ago", "Set", "Oct", "Nov", "Dic")
    For j = 0 To 11
        monthColsVia(j + 1) = FirstHdr(hVia, Array(monthNames(j)))
        If monthColsVia(j + 1) <= 0 Then LogAdd "CUPOS_VIA", "Header faltante", CStr(monthNames(j))
    Next j

    If cPG * cSpg * cRAux = 0 Then Exit Sub
    If cUE = 0 And cUECod = 0 Then Exit Sub
    If cDep = 0 Then Exit Sub
    If cAsignadoSrc = 0 Then Exit Sub

    Dim r As Long, mm As Long
    Dim key As String
    Dim pgRaw As String, spgRaw As String
    Dim ueKey As String, ueName As String
    Dim depKey As String, depName As String
    Dim arr As Variant, val As Variant
    Dim raKey As String, raDesc As String
    Dim keys As Variant
    Dim i As Long

    For r = firstRow To lastRow
        pgRaw = NzS(wsVia.Cells(r, cPG).Value2)
        spgRaw = NzS(wsVia.Cells(r, cSpg).Value2)
        If Len(pgRaw) = 0 Or Len(spgRaw) = 0 Then GoTo NextRow

        Dim pgVal As Long, spgVal As Long
        pgVal = CLngFast(pgRaw)
        spgVal = CLngFast(spgRaw)
        If pgVal <> VIA_PG Or spgVal <> VIA_SPG Then GoTo NextRow

        raKey = OnlyDigits(NzS(wsVia.Cells(r, cRAux).Value2))
        If Len(raKey) = 0 Then GoTo NextRow
        If raKey = "232000" Or raKey = "235000" Then
            If cRAuxDesc > 0 Then
                raDesc = Trim$(NzS(wsVia.Cells(r, cRAuxDesc).Value2))
            Else
                raDesc = ""
            End If
            If excluidos.Exists(raKey) Then
                If Len(raDesc) > 0 Then excluidos(raKey) = raDesc
            Else
                excluidos.Add raKey, raDesc
            End If
            GoTo NextRow
        End If

        ueKey = ""
        If cUECod > 0 Then ueKey = NormalizeUE(wsVia.Cells(r, cUECod).Value2)
        If Len(ueKey) = 0 And cUE > 0 Then ueKey = NormalizeUE(wsVia.Cells(r, cUE).Value2)
        ueName = ""
        If cUE > 0 Then ueName = NzS(wsVia.Cells(r, cUE).Value2)

        depName = NzS(wsVia.Cells(r, cDep).Value2)
        depKey = ""
        If cDepCod > 0 Then depKey = OnlyDigits(NzS(wsVia.Cells(r, cDepCod).Value2))
        If Len(depKey) = 0 Then depKey = OnlyDigits(depName)

        If Len(ueKey) = 0 Or Len(depKey) = 0 Then GoTo NextRow

        key = ueKey & "|" & depKey

        If dict.Exists(key) Then
            arr = dict(key)
        Else
            ReDim arr(0 To UBound(headers))
            arr(0) = pgVal
            arr(1) = spgVal
            arr(2) = ueName
            arr(3) = ueKey
            arr(4) = depName
            arr(5) = depKey
            arr(6) = 0#
            arr(7) = 0#
            For mm = 1 To 12
                arr(7 + mm) = 0#
            Next mm
            arr(20) = 0#
            arr(21) = 0#
            arr(22) = 0#
            arr(23) = 0#
        End If

        val = wsVia.Cells(r, cAsignadoSrc).Value2
        If IsNumeric(val) Then arr(7) = arr(7) + CDblFast(val)

        For mm = 1 To 12
            If monthColsVia(mm) > 0 Then
                val = wsVia.Cells(r, monthColsVia(mm)).Value2
                If IsNumeric(val) Then arr(7 + mm) = arr(7 + mm) + CDblFast(val)
            End If
        Next mm

        If cAfectadoSrc > 0 Then
            val = wsVia.Cells(r, cAfectadoSrc).Value2
            If IsNumeric(val) Then arr(21) = arr(21) + CDblFast(val)
        End If

        If Len(arr(2)) = 0 Then arr(2) = ueName
        If Len(arr(4)) = 0 Then arr(4) = depName
        If Len(arr(5)) = 0 Then arr(5) = depKey

        dict(key) = arr
NextRow:
    Next r

    LogAdd "CUPOS_VIA", "dict.Count", CStr(dict.count)

    Dim validCupKeys As Object: Set validCupKeys = CreateObject("Scripting.Dictionary")
    validCupKeys.CompareMode = vbTextCompare
    keys = dict.keys
    For i = 0 To dict.count - 1
        arr = dict(keys(i))
        validCupKeys(arr(3) & "|" & arr(5)) = True
    Next i

    Dim mapaCupos As Object: Set mapaCupos = CargarMapaCuposViaticos(validCupKeys)
    Dim cuposSumados As Long
    If Not mapaCupos Is Nothing Then
        keys = dict.keys
        For i = 0 To dict.count - 1
            key = keys(i)
            arr = dict(key)
            Dim cupKey As String
            cupKey = arr(3) & "|" & arr(5)
            If mapaCupos.Exists(cupKey) Then
                arr(6) = arr(6) + CDblFast(mapaCupos(cupKey))
                cuposSumados = cuposSumados + 1
            End If
            dict(key) = arr
        Next i
    End If

    LogAdd "CUPOS_VIA", "Cupos sumados", CStr(cuposSumados)

    Dim wsCupos As Worksheet
    On Error Resume Next
    Set wsCupos = wb.Worksheets("Cupos")
    Err.Clear
    On Error GoTo EH
    If Not wsCupos Is Nothing Then
        Application.DisplayAlerts = False
        wsCupos.Delete
        Application.DisplayAlerts = True
        Set wsCupos = Nothing
    End If

    Set wsCupos = wb.Worksheets.Add(After:=wsVia)
    wsCupos.name = "Cupos"

    Dim c As Long
    For c = LBound(headers) To UBound(headers)
        wsCupos.Cells(2, c + 1).Value2 = headers(c)
    Next c

    With wsCupos.Range(wsCupos.Cells(1, 1), wsCupos.Cells(1, 4))
        .Merge
        .Value2 = "Fecha de reporte: " & Format(fechaRep, "dd/mm/yyyy")
        .Font.Bold = True
        .Font.Size = 11
        .HorizontalAlignment = xlLeft
        .VerticalAlignment = xlCenter
    End With

    With wsCupos.Range(wsCupos.Cells(2, 1), wsCupos.Cells(2, UBound(headers) + 1))
        .Font.Bold = True
        .Interior.Color = RGB(184, 204, 228)
        .Borders.Weight = xlThin
    End With

    With wsCupos.Range(wsCupos.Cells(1, 9), wsCupos.Cells(1, 20))
        .Merge
        .Value2 = "EJECUCIONES"
        .Font.Bold = True
        .Font.Size = 11
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
        .Interior.Color = RGB(200, 200, 200)
        .Borders.Weight = xlThin
    End With

    wsCupos.Range(wsCupos.Cells(2, 9), wsCupos.Cells(2, 20)).HorizontalAlignment = xlCenter

    Dim firstCupoRow As Long: firstCupoRow = 3
    Dim lastCupoRow As Long: lastCupoRow = firstCupoRow - 1

    If dict.count > 0 Then
        Dim out() As Variant
        keys = dict.keys
        ReDim out(1 To dict.count, 1 To UBound(headers) + 1)
        Dim acum As Double, cupo As Double
        For i = 0 To dict.count - 1
            arr = dict(keys(i))
            cupo = arr(6)
            acum = 0#
            out(i + 1, 1) = arr(0)
            out(i + 1, 2) = arr(1)
            out(i + 1, 3) = arr(2)
            out(i + 1, 4) = arr(3)
            out(i + 1, 5) = arr(4)
            out(i + 1, 6) = arr(5)
            out(i + 1, 7) = arr(6)
            out(i + 1, 8) = arr(7)
            For mm = 1 To 12
                out(i + 1, 8 + mm) = arr(7 + mm)
                If IsNumeric(arr(7 + mm)) Then acum = acum + CDbl(arr(7 + mm))
            Next mm
            out(i + 1, 21) = acum
            out(i + 1, 22) = arr(21)
            out(i + 1, 23) = cupo - acum
            If cupo <> 0 Then
                out(i + 1, 24) = acum / cupo
            Else
                out(i + 1, 24) = 0
            End If
        Next i

        wsCupos.Cells(firstCupoRow, 1).Resize(dict.count, UBound(headers) + 1).Value2 = out
        lastCupoRow = firstCupoRow + dict.count - 1
    End If

    Dim desc232Note As String, desc235Note As String
    If excluidos.Exists("232000") Then desc232Note = Trim$(NzS(excluidos("232000")))
    If excluidos.Exists("235000") Then desc235Note = Trim$(NzS(excluidos("235000")))
    If Len(desc232Note) = 0 Then desc232Note = "(sin descripción)"
    If Len(desc235Note) = 0 Then desc235Note = "(sin descripción)"
    Dim notaTexto As String
    notaTexto = "Nota: el control de cupos no contempla los R.Aux 232000 – " & desc232Note & _
                " ni 235000 – " & desc235Note & "."

    Dim notaInsertada As Boolean

    Dim hCupos As Object
    Dim cUECupos As Long, cUECodCupos As Long, cDepCupos As Long
    Dim cCupo As Long, cAsignadoCupos As Long, cAcumuladoCupos As Long
    Dim cAfectadoCupos As Long, cSaldoCupos As Long, cPctEjecCupos As Long
    Dim monthColsCupos(1 To 12) As Long
    Dim lastDataColCupos As Long: lastDataColCupos = UBound(headers) + 1

    If lastCupoRow >= firstCupoRow Then
        LogAdd "CUPOS_SORT_IN", "Rows", CStr(lastCupoRow - firstCupoRow + 1)
        Set hCupos = HeaderMapCached(wsCupos, 2)
        If hCupos Is Nothing Then
            LogAdd "CUPOS_VIA", "Header faltante", "Mapa Cupos"
        Else
            cUECupos = FirstHdr(hCupos, Array("UE"))
            If cUECupos <= 0 Then LogAdd "CUPOS_VIA", "Header faltante", "UE"
            cUECodCupos = FirstHdr(hCupos, Array("Cod UE", "UE Código", "UE Codigo"))
            If cUECodCupos <= 0 Then LogAdd "CUPOS_VIA", "Header faltante", "Cod UE"
            cDepCupos = FirstHdr(hCupos, Array("Dep", "Dependencia"))
            If cDepCupos <= 0 Then LogAdd "CUPOS_VIA", "Header faltante", "Dep"
            cCupo = FirstHdr(hCupos, Array("Cupo"))
            If cCupo <= 0 Then LogAdd "CUPOS_VIA", "Header faltante", "Cupo"
            cAsignadoCupos = FirstHdr(hCupos, Array("Asignado"))
            If cAsignadoCupos <= 0 Then LogAdd "CUPOS_VIA", "Header faltante", "Asignado"
            For j = 0 To 11
                monthColsCupos(j + 1) = FirstHdr(hCupos, Array(monthNames(j)))
                If monthColsCupos(j + 1) <= 0 Then LogAdd "CUPOS_VIA", "Header faltante", CStr(monthNames(j))
            Next j
            cAcumuladoCupos = FirstHdr(hCupos, Array("Acumulado"))
            If cAcumuladoCupos <= 0 Then LogAdd "CUPOS_VIA", "Header faltante", "Acumulado"
            cAfectadoCupos = FirstHdr(hCupos, Array("Afectado"))
            If cAfectadoCupos <= 0 Then LogAdd "CUPOS_VIA", "Header faltante", "Afectado"
            cSaldoCupos = FirstHdr(hCupos, Array("Saldo"))
            If cSaldoCupos <= 0 Then LogAdd "CUPOS_VIA", "Header faltante", "Saldo"
            cPctEjecCupos = FirstHdr(hCupos, Array("% Ejecutado", "% Ejec"))
            If cPctEjecCupos <= 0 Then LogAdd "CUPOS_VIA", "Header faltante", "% Ejecutado"
        End If

        Dim canSort As Boolean
        canSort = (cUECodCupos > 0 Or cDepCupos > 0)
        Dim sortRange As Range
        If canSort Then
            Set sortRange = wsCupos.Range(wsCupos.Cells(firstCupoRow, 1), wsCupos.Cells(lastCupoRow, UBound(headers) + 1))
        End If
        If canSort And Not sortRange Is Nothing Then
            Dim key1 As Range, key2 As Range
            If cUECodCupos > 0 Then Set key1 = wsCupos.Range(wsCupos.Cells(firstCupoRow, cUECodCupos), wsCupos.Cells(lastCupoRow, cUECodCupos))
            If cDepCupos > 0 Then Set key2 = wsCupos.Range(wsCupos.Cells(firstCupoRow, cDepCupos), wsCupos.Cells(lastCupoRow, cDepCupos))
            LogAdd "CUPOS_VIA", "Sort rango", sortRange.Address(False, False)
            If Not key1 Is Nothing Then
                If Not key2 Is Nothing Then
                    sortRange.Sort key1:=key1, Order1:=xlAscending, key2:=key2, Order2:=xlAscending, header:=xlNo, _
                        OrderCustom:=1, MatchCase:=False, Orientation:=xlTopToBottom, SortMethod:=xlPinYin
                Else
                    sortRange.Sort key1:=key1, Order1:=xlAscending, header:=xlNo, OrderCustom:=1, MatchCase:=False, _
                        Orientation:=xlTopToBottom, SortMethod:=xlPinYin
                End If
            ElseIf Not key2 Is Nothing Then
                sortRange.Sort key1:=key2, Order1:=xlAscending, header:=xlNo, OrderCustom:=1, MatchCase:=False, _
                    Orientation:=xlTopToBottom, SortMethod:=xlPinYin
            Else
                LogAdd "CUPOS_VIA", "Sort omitido", "Sin claves"
            End If
        Else
            LogAdd "CUPOS_VIA", "Sort omitido", "Cabeceras insuficientes"
        End If

        lastDataColCupos = wsCupos.Cells(2, wsCupos.Columns.count).End(xlToLeft).Column
        Dim ensureColList As Collection
        Set ensureColList = New Collection
        If cCupo > 0 Then
            ensureColList.Add cCupo
        End If
        If cAsignadoCupos > 0 Then
            ensureColList.Add cAsignadoCupos
        End If
        If cAcumuladoCupos > 0 Then
            ensureColList.Add cAcumuladoCupos
        End If
        If cAfectadoCupos > 0 Then
            ensureColList.Add cAfectadoCupos
        End If
        If cSaldoCupos > 0 Then
            ensureColList.Add cSaldoCupos
        End If
        If cPctEjecCupos > 0 Then
            ensureColList.Add cPctEjecCupos
        End If
        For Each val In ensureColList
            If IsNumeric(val) Then
                If CLng(val) > lastDataColCupos Then lastDataColCupos = CLng(val)
            End If
        Next val
        For j = 1 To 12
            If monthColsCupos(j) > lastDataColCupos Then lastDataColCupos = monthColsCupos(j)
        Next j

        Dim numericCols As Object: Set numericCols = CreateObject("Scripting.Dictionary")
        numericCols.CompareMode = vbTextCompare
        If cCupo > 0 Then
            numericCols(CStr(cCupo)) = True
        Else
            LogAdd "CUPOS_VIA", "Columna omitida", "Cupo"
        End If
        If cAsignadoCupos > 0 Then
            numericCols(CStr(cAsignadoCupos)) = True
        Else
            LogAdd "CUPOS_VIA", "Columna omitida", "Asignado"
        End If
        If cAcumuladoCupos > 0 Then
            numericCols(CStr(cAcumuladoCupos)) = True
        Else
            LogAdd "CUPOS_VIA", "Columna omitida", "Acumulado"
        End If
        If cAfectadoCupos > 0 Then
            numericCols(CStr(cAfectadoCupos)) = True
        Else
            LogAdd "CUPOS_VIA", "Columna omitida", "Afectado"
        End If
        If cSaldoCupos > 0 Then
            numericCols(CStr(cSaldoCupos)) = True
        Else
            LogAdd "CUPOS_VIA", "Columna omitida", "Saldo"
        End If
        For j = 1 To 12
            If monthColsCupos(j) > 0 Then
                numericCols(CStr(monthColsCupos(j))) = True
            Else
                LogAdd "CUPOS_VIA", "Columna omitida", CStr(monthNames(j - 1))
            End If
        Next j

        With wsCupos
            Dim keyCol As Variant
            For Each keyCol In numericCols.keys
                .Range(.Cells(firstCupoRow, CLng(keyCol)), .Cells(lastCupoRow, CLng(keyCol))).NumberFormat = "#,##0"
            Next keyCol
            If cPctEjecCupos > 0 Then
                .Range(.Cells(firstCupoRow, cPctEjecCupos), .Cells(lastCupoRow, cPctEjecCupos)).NumberFormat = "0.00%"
            End If
            AplicarZebra wsCupos, firstCupoRow, lastCupoRow, lastDataColCupos
            With .Range(.Cells(2, 1), .Cells(lastCupoRow, lastDataColCupos)).Borders
                .item(xlEdgeLeft).Weight = xlThin
                .item(xlEdgeTop).Weight = xlThin
                .item(xlEdgeBottom).Weight = xlThin
                .item(xlEdgeRight).Weight = xlThin
                .item(xlInsideVertical).Weight = xlThin
                .item(xlInsideHorizontal).Weight = xlThin
            End With
        End With

        Dim filaTot As Long: filaTot = lastCupoRow + 1
        wsCupos.Cells(filaTot, 5).Value2 = "TOTAL"
        For Each val In numericCols.keys
            Dim sumFormula As String
            sumFormula = "=SUM(" & wsCupos.Cells(firstCupoRow, CLng(val)).Address(False, False) & ":" & wsCupos.Cells(lastCupoRow, CLng(val)).Address(False, False) & ")"
            wsCupos.Cells(filaTot, CLng(val)).formula = sumFormula
            wsCupos.Cells(filaTot, CLng(val)).NumberFormat = "#,##0"
        Next val

        If cPctEjecCupos > 0 And cCupo > 0 And cAcumuladoCupos > 0 Then
            Dim pctFormula As String
            pctFormula = "=IFERROR(RC[" & (cAcumuladoCupos - cPctEjecCupos) & "]/RC[" & (cCupo - cPctEjecCupos) & "],0)"
            wsCupos.Cells(filaTot, cPctEjecCupos).formulaR1C1 = pctFormula
            wsCupos.Cells(filaTot, cPctEjecCupos).NumberFormat = "0.00%"
        Else
            LogAdd "CUPOS_VIA", "Columna omitida", "% Ejecutado total"
        End If

        wsCupos.Rows(filaTot).Font.Bold = True
        On Error Resume Next: wsCupos.names("FilaTotalesCupos").Delete: On Error GoTo 0
        wsCupos.names.Add name:="FilaTotalesCupos", _
            RefersTo:="=" & wsCupos.Cells(filaTot, 1).Address(True, True, xlA1, True)
        On Error Resume Next: wsCupos.names("FilaTotales").Delete: On Error GoTo 0
        wsCupos.names.Add name:="FilaTotales", _
            RefersTo:="=" & wsCupos.Cells(filaTot, 1).Address(True, True, xlA1, True)
        lastCupoRow = filaTot

        Dim anio As Long, inicio As Date, sig As Date
        Dim pctLineal As Double
        anio = Year(fechaRep)
        inicio = DateSerial(anio, 1, 1)
        sig = DateSerial(anio + 1, 1, 1)
        If sig > inicio Then pctLineal = (DateDiff("d", inicio, fechaRep) + 1) / (sig - inicio)

        Dim filaResumen As Long: filaResumen = filaTot + 2
        Dim colResumen As Long: colResumen = cPctEjecCupos - 2
        If colResumen < 2 Then colResumen = 2
        Dim etiqueta As Long
        With wsCupos
            For etiqueta = 0 To 2
                .Range(.Cells(filaResumen + etiqueta, colResumen), .Cells(filaResumen + etiqueta, colResumen + 1)).Merge
            Next etiqueta
            .Cells(filaResumen + 0, colResumen).Value2 = "Ejec. lineal"
            .Cells(filaResumen + 1, colResumen).Value2 = "Ejec. real"
            .Cells(filaResumen + 2, colResumen).Value2 = "Diferencia"

            .Cells(filaResumen + 0, colResumen + 2).Value2 = pctLineal
            If cPctEjecCupos > 0 Then
                .Cells(filaResumen + 1, colResumen + 2).formula = "=" & .Cells(filaTot, cPctEjecCupos).Address(False, False)
            Else
                .Cells(filaResumen + 1, colResumen + 2).Value2 = 0
                LogAdd "CUPOS_VIA", "Columna omitida", "% Ejecutado resumen"
            End If
            .Cells(filaResumen + 2, colResumen + 2).formula = "=" & _
                .Cells(filaResumen + 0, colResumen + 2).Address(False, False) & "-" & _
                .Cells(filaResumen + 1, colResumen + 2).Address(False, False)

            .Range(.Cells(filaResumen, colResumen + 2), .Cells(filaResumen + 2, colResumen + 2)).NumberFormat = "0.00%"

            With .Range(.Cells(filaResumen, colResumen), .Cells(filaResumen + 2, colResumen + 2))
                .Font.name = "Calibri"
                .Font.Size = 10
                .Borders(xlEdgeLeft).Weight = xlThin
                .Borders(xlEdgeTop).Weight = xlThin
                .Borders(xlEdgeBottom).Weight = xlThin
                .Borders(xlEdgeRight).Weight = xlThin
                .Borders(xlInsideVertical).Weight = xlThin
                .Borders(xlInsideHorizontal).Weight = xlThin
            End With
            .Range(.Cells(filaResumen, colResumen), .Cells(filaResumen + 2, colResumen + 1)).Interior.Color = RGB(230, 230, 230)

            Dim filaNota As Long: filaNota = filaResumen - 1
            If filaNota <= filaTot Then filaNota = filaTot + 1
            Dim notaColIni As Long: notaColIni = 1
            Dim notaColFin As Long: notaColFin = 4
            With .Range(.Cells(filaNota, notaColIni), .Cells(filaNota, notaColFin))
                .Merge
                .Value2 = notaTexto
                .Font.Italic = True
            End With
            notaInsertada = True
            If cPctEjecCupos > 0 And lastCupoRow >= firstCupoRow Then
                Dim rPct As Range
                Dim celdaLinea As Range
                Set rPct = .Range(.Cells(firstCupoRow, cPctEjecCupos), .Cells(lastCupoRow, cPctEjecCupos))
                Set celdaLinea = .Cells(filaResumen, colResumen + 2)
                On Error Resume Next
                rPct.FormatConditions.Delete
                On Error GoTo 0
                With rPct.FormatConditions.Add(Type:=xlCellValue, Operator:=xlGreater, _
                        Formula1:="=" & celdaLinea.Address(True, True))
                    .Interior.Color = RGB(255, 192, 0)
                    .Font.Bold = True
                    .Font.Color = vbBlack
                End With
            End If
        End With
        LogAdd "CUPOS_SORT_OK", "Cols", CStr(lastDataColCupos)
    End If

    If Not notaInsertada Then
        With wsCupos.Range(wsCupos.Cells(4, 1), wsCupos.Cells(4, 4))
            .Merge
            .Value2 = notaTexto
            .Font.Italic = True
        End With
    End If

    wsCupos.Range(wsCupos.Cells(1, 1), wsCupos.Cells(1, wsCupos.Cells(2, wsCupos.Columns.count).End(xlToLeft).Column)).EntireColumn.AutoFit

    On Error Resume Next
    wsCupos.Activate
    With wsCupos.parent.Windows(1)
        .FreezePanes = False
        .SplitRow = 0
        .SplitColumn = 0
    End With
    wsCupos.Range("A3").Select
    With wsCupos.parent.Windows(1)
        .FreezePanes = True
    End With
    On Error GoTo 0

    Exit Sub
EH:
    LogAdd "ERROR", "GenerarHojaCuposViaticos", Err.Number & " - " & Err.Description
End Sub

Private Function CargarMapaCuposViaticos(ByVal validKeys As Object) As Object
    On Error GoTo EH

    Dim dict As Object: Set dict = CreateObject("Scripting.Dictionary")
    dict.CompareMode = vbTextCompare

    Dim ruta As String: ruta = PathCupoViaticos()
    If Len(ruta) = 0 Then GoTo VOLVER
    If Len(Dir$(ruta)) = 0 Then
        LogAdd "CUPOS_VIA", "No encontrado", ruta
        GoTo VOLVER
    End If

    LogAdd "CUPOS_VIA", "Fuente", ruta

    Dim wb As Workbook: Set wb = AbrirLigero(ruta, True)
    If wb Is Nothing Then GoTo VOLVER

    Dim ws As Worksheet
    Set ws = wb.Sheets(1)

    Dim rng As Range: Set rng = RangoDatosTight(ws, 1, 1)
    If rng Is Nothing Then wb.Close False: GoTo VOLVER

    Dim h As Object: Set h = HeaderMapCached(ws, 1)
    Dim cPG As Long, cSpg As Long, cRA As Long, cUE As Long, cDep As Long, cCupo As Long

    cPG = FirstHdr(h, Array("PG", "PG Código numérico", "PG Codigo numerico", "PG Código numérico", "PG CODIGO NUMERICO"))
    cSpg = FirstHdr(h, Array("Spg", "Spg Código numérico", "Spg Codigo numerico", "Spg Código numérico", "SPG CODIGO NUMERICO"))
    cRA = FirstHdr(h, Array("R. Aux", "R. Aux Código numérico", "R. Aux Codigo numerico", "R. AUX CODIGO NUMERICO", "R. Aux"))
    cUE = PreferCodigoHeader(rng, h, _
            Array("UE Código numérico", "UE Codigo numerico", "UE Código", "UE Codigo", "UE CODIGO NUMERICO"), _
            Array("UE"), 2)
    cDep = PreferCodigoHeader(rng, h, _
            Array("Dep Código numérico", "Dep Codigo numerico", "Dep Código", "DEP CODIGO NUMERICO", _
                  "Dependencia Código numérico", "Dependencia Codigo numerico", _
                  "Serv Código numérico", "Serv Codigo numerico", "SERV CODIGO NUMERICO"), _
            Array("Dep", "Dependencia", "Serv"), 2)
    cCupo = FirstHdr(h, Array("Cupo", "Cupos", "Monto Cupo", "Monto", "Importe", "Importe Cupo"))

    If cPG * cSpg * cUE * cDep * cCupo = 0 Then wb.Close False: GoTo VOLVER
    Integridad_MarcarFuente "Cupos"

    Dim A_PG As Variant, A_SPG As Variant, A_RA As Variant, A_UE As Variant, A_Dep As Variant, A_Cupo As Variant
    A_PG = rng.Columns(cPG - rng.Column + 1).Value2
    A_SPG = rng.Columns(cSpg - rng.Column + 1).Value2
    If cRA > 0 Then A_RA = rng.Columns(cRA - rng.Column + 1).Value2
    A_UE = rng.Columns(cUE - rng.Column + 1).Value2
    A_Dep = rng.Columns(cDep - rng.Column + 1).Value2
    A_Cupo = rng.Columns(cCupo - rng.Column + 1).Value2

    Dim r As Long, key As String
    Dim ueCup As String, depCup As String, raCup As String
    Dim pgCup As Long, spgCup As Long
    Dim cupVal As Double
    For r = 2 To rng.Rows.count
        pgCup = CLngFast(A_PG(r, 1))
        spgCup = CLngFast(A_SPG(r, 1))
        If pgCup <> VIA_PG Or spgCup <> VIA_SPG Then GoTo NextCupRow

        ueCup = NormalizeUE(A_UE(r, 1))
        depCup = OnlyDigits(NzS(A_Dep(r, 1)))
        If Len(ueCup) = 0 Or Len(depCup) = 0 Then
            Integridad_RegistrarFuenteSegura "Cupos", "Cupos", "Cupo", _
                A_Cupo(r, 1), False, "CLAVE_VACIA", _
                "Viaticos/Cupos fila " & CStr(rng.row + r - 1)
            GoTo NextCupRow
        End If

        If cRA > 0 Then
            raCup = OnlyDigits(NzS(A_RA(r, 1)))
            If raCup = "232000" Or raCup = "235000" Then GoTo NextCupRow
        End If

        cupVal = CDblFast(A_Cupo(r, 1))
        key = ueCup & "|" & depCup
        Dim mapped As Boolean
        mapped = False
        If Not validKeys Is Nothing Then mapped = validKeys.Exists(key)
        Integridad_RegistrarFuenteSegura "Cupos", "Cupos", "Cupo", _
            A_Cupo(r, 1), mapped, key, _
            "Viaticos/Cupos fila " & CStr(rng.row + r - 1)
        If dict.Exists(key) Then
            dict(key) = dict(key) + cupVal
        Else
            dict.Add key, cupVal
        End If
NextCupRow:
    Next r

    wb.Close False

VOLVER:
    Set CargarMapaCuposViaticos = dict
    Exit Function
EH:
    LogAdd "ERROR", "CargarMapaCuposViaticos", Err.Number & " - " & Err.Description
    On Error Resume Next
    If Not dict Is Nothing Then
        Set CargarMapaCuposViaticos = dict
    Else
        Set CargarMapaCuposViaticos = Nothing
    End If
End Function

Private Function PreferCodigoHeader( _
    ByVal rng As Range, _
    ByVal hdrMap As Object, _
    ByVal preferNames As Variant, _
    ByVal fallbackNames As Variant, _
    Optional ByVal fallbackOccurrence As Long = 1) As Long

    Dim col As Long
    col = FirstHdr(hdrMap, preferNames)
    If col > 0 Then
        PreferCodigoHeader = col
        Exit Function
    End If

    If fallbackOccurrence > 1 Then
        Dim candidate As Variant
        Dim tmpCol As Long
        For Each candidate In fallbackNames
            tmpCol = FindNthHeaderInRange(rng, CStr(candidate), fallbackOccurrence)
            If tmpCol > 0 Then
                PreferCodigoHeader = tmpCol
                Exit Function
            End If
        Next candidate
    End If

    PreferCodigoHeader = FirstHdr(hdrMap, fallbackNames)
End Function

Private Function FindNthHeaderInRange( _
    ByVal rng As Range, _
    ByVal headerName As String, _
    ByVal occurrence As Long) As Long

    If rng Is Nothing Then Exit Function
    If occurrence < 1 Then Exit Function

    Dim headers As Variant
    headers = rng.Rows(1).Value2
    If Not IsArray(headers) Then Exit Function

    Dim ubCol As Long
    On Error Resume Next
    ubCol = UBound(headers, 2)
    If Err.Number <> 0 Then
        Err.Clear
        ubCol = 1
    End If
    On Error GoTo 0
    If ubCol < 1 Then ubCol = 1

    Dim idx As Long, count As Long
    For idx = 1 To ubCol
        If StrComp(NzS(headers(1, idx)), headerName, vbTextCompare) = 0 Then
            count = count + 1
            If count = occurrence Then
                FindNthHeaderInRange = rng.Column + idx - 1
                Exit Function
            End If
        End If
    Next idx
End Function

Private Sub GuardarReporteViaticos(ByVal wsRep As Worksheet, ByVal fechaRep As Date)
    If wsRep Is Nothing Then Exit Sub
    Dim wb As Workbook: Set wb = wsRep.parent
    Dim base As String: base = PathReportesGenerados()
    Dim rutaMes As String: rutaMes = base & Format(fechaRep, "mm-yyyy") & "\"
    EnsureFolder base: EnsureFolder rutaMes
    EscribirFechaReporteVisible wsRep, fechaRep, "A1:F1"
    RecalcularFilaTotales wsRep
    AplicarFormatoComunReporte wsRep, 3, wsRep.Cells(wsRep.Rows.count, 1).End(xlUp).row

    Dim nombre As String, fullPath As String
    nombre = NombreArchivoReporteSeguimiento("Reporte_Viaticos", fechaRep, ".xlsx")
    fullPath = rutaMes & nombre

    LogAdd "GUARDAR", "Viaticos", fullPath

    Application.DisplayAlerts = False
    SaveReportWorkbook wb, fullPath, "Viaticos", "Viaticos"
    Application.DisplayAlerts = True

    wb.Close saveChanges:=False
End Sub

' ======================================
'  REPORTE: INVERSIONES (SIN CUPOS)
'  - Filtro: PG = 3 (no se filtra por SPG)
'  - Clave: PG-Spg-Rubro-R.Aux-UE2-Proy-SNIIP
'  - Columnas extra: "Descripcin R.Aux."
' ======================================
' ============
' PUNTO DE ENTRADA
' ============
Public Sub GenerarReporteInversiones()
    Dim prevCalc As XlCalculation, prevScr As Boolean, prevEv As Boolean
    Dim prevStatusBar As Variant, t0 As Double: t0 = Timer
    Dim wsValores As Worksheet, wsRep As Worksheet
    Dim firstRow As Long, lastRow As Long
    Dim fechaEjec As Date, fechaComp As Date

    InitReportContext True
    Integridad_IniciarReporte "Inversiones"
    Dim wbAsig As Workbook, wbEjec As Workbook
    Set wbAsig = OpenAsignadosWB()
    Set wbEjec = OpenEjecucionesWB()

    prevCalc = Application.Calculation
    prevScr = Application.ScreenUpdating
    prevEv = Application.EnableEvents
    prevStatusBar = Application.StatusBar
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual

    ' --- LOG a buffer temporal, luego se migra al reporte ---
    LogInitLegacy GetLogWorkbookLite()
    LogAdd "INICIO", "GenerarReporteInversiones"

    On Error GoTo EH
    ClearHeaderMapCache
    If Not gSilent Then gTieneDecisionInactivas = False
    If gSilent Then gProcesarInactivas = gDefaultInactivas: gTieneDecisionInactivas = True

    ' PASO 1
    LogPasoStart "PASO 1", "Valores base (Asignado/Afectado)"
    Paso1_INV_PrepararDatosBase wsValores
    If wsValores Is Nothing Then GoTo FIN
    LogPasoEnd "PASO 1", "OK"

    ' Crear libro de reporte
    Dim wbRep As Workbook
    Set wbRep = Application.Workbooks.Add(xlWBATWorksheet)

    ' PASO 2
    LogPasoStart "PASO 2", "Crear reporte y volcar base"
    Paso2_INV_CrearReporte wsValores, wsRep, firstRow, lastRow, wbRep
    If wsRep Is Nothing Then GoTo FIN
    LogPasoEnd "PASO 2", "Filas=" & (lastRow - firstRow + 1)

    ' PASO 3
    LogPasoStart "PASO 3", "Ejecuciones por mes"
    Dim map As Object
    Set map = BuildRowByKey(wsRep, firstRow, lastRow, 11)  ' col 11 = CONCATENAR en INV
    ProcesarEjecucionesPorMes_SinPivot_INV wsRep, firstRow, lastRow, fechaEjec, map
    LogPasoEnd "PASO 3", "Fecha=" & Format(fechaEjec, "dd/mm/yyyy")

    ' PASO 4
    LogPasoStart "PASO 4", "Compromisos acumulados"
    ProcesarCompromisosAcumulado_SinPivot_INV wsRep, firstRow, lastRow, fechaComp, map
    LogPasoEnd "PASO 4", "Fecha=" & Format(fechaComp, "dd/mm/yyyy")

    ' PASO 5
    LogPasoStart "PASO 5", "Derivados + Resumen + Guardar"
    Paso5_INV_FinYGuardar wsRep, firstRow, lastRow, fechaEjec
    LogPasoEnd "PASO 5", "OK"

FIN:
    Application.Calculation = prevCalc
    Application.EnableEvents = prevEv
    Application.ScreenUpdating = prevScr
    On Error Resume Next
    Application.StatusBar = "Reporte INV listo en " & Format(Timer - t0, "0.0") & " s."
    DoEvents
    Application.StatusBar = prevStatusBar
    If Not wbAsig Is Nothing Then wbAsig.Close saveChanges:=False
    If Not wbEjec Is Nothing Then wbEjec.Close saveChanges:=False
    On Error GoTo 0
    LogAdd "FIN", "OK", "Duracin=" & DuracionTexto(Timer - t0)
    Exit Sub

EH:
    MsgBox "Error en GenerarReporteInversiones (" & Err.Number & "): " & Err.Description, vbExclamation
    LogAdd "ERROR", "GenerarReporteInversiones", "N=" & Err.Number & " - " & Err.Description
    Resume FIN
End Sub

' ==========================
' PASO 1: preparar base SIN pivot
' ==========================
Private Sub Paso1_INV_PrepararDatosBase(ByRef wsValores As Worksheet)
    Dim wsSrc As Worksheet
    Set wsValores = Nothing

    Set wsSrc = AbrirUltimoAsignado()  ' ya existente en tu proyecto
    If wsSrc Is Nothing Then Exit Sub

    ' construir hoja "ValoresINV"
    Set wsValores = CrearValoresINV_SinPivot(wsSrc)
End Sub

' Construye hoja compacta:
' PG, Spg, Rubro, R. Aux, Desc R.Aux., UE, UE2, Proy, SNIIP, Asignado, Afectado, CONCATENAR
Private Function CrearValoresINV_SinPivot(ByVal wsSrc As Worksheet) As Worksheet
    Dim rng As Range, h As Object, wb As Workbook, wsOut As Worksheet
    Dim cPG As Long, cSpg As Long, cRub As Long, cRAux As Long, cDRA As Long
    Dim cUE As Long, cProy As Long, cSNI As Long, cAsig As Long, cAfec As Long

    Set rng = RangoDatosTight(wsSrc, 1, 1): If rng Is Nothing Then Exit Function
    Set h = HeaderMapCached(wsSrc, 1)

    cPG = FirstHdr(h, Array("PG"))
    cSpg = FirstHdr(h, Array("Spg"))
    cRub = FirstHdr(h, Array("Rubro", "Rubro Código numérico", "RUBRO"))
    cRAux = FirstHdr(h, Array("R. Aux", "R. Aux Código numérico", "R. AUX"))
    cDRA = FirstHdr(h, Array("Descripcin R.Aux.", "Descripcion R.Aux.", "DESCRIPCIN R.AUX."))
    cUE = FirstHdr(h, Array("UE"))
    cProy = FirstHdr(h, Array("Proy", "Proyecto"))
    cSNI = FirstHdr(h, Array( _
    "SNIP Código numérico", "SNIP CODIGO NUMERICO", _
    "SNIIP", "SNIP", _
    "Código SNIIP", "Codigo SNIIP", _
    "Código SNIP", "COD SNIIP", "COD SNIP"))
    cAsig = FirstHdr(h, Array("Asignado", "Suma de Asignado"))
    cAfec = FirstHdr(h, Array("Afectado", "Suma de Afectado"))

    If cPG * cSpg * cRub * cRAux * cUE * cProy * cAsig = 0 Then Exit Function

    Dim A_PG As Variant, A_SPG As Variant, A_R As Variant, A_RA As Variant, A_DRA As Variant
    Dim A_UE As Variant, A_P As Variant, A_SNI As Variant, A_As As Variant, A_Af As Variant

    A_PG = rng.Columns(cPG - rng.Column + 1).Value2
    A_SPG = rng.Columns(cSpg - rng.Column + 1).Value2
    A_R = rng.Columns(cRub - rng.Column + 1).Value2
    A_RA = rng.Columns(cRAux - rng.Column + 1).Value2
    If cDRA > 0 Then A_DRA = rng.Columns(cDRA - rng.Column + 1).Value2
    A_UE = rng.Columns(cUE - rng.Column + 1).Value2
    A_P = rng.Columns(cProy - rng.Column + 1).Value2
    If cSNI > 0 Then A_SNI = rng.Columns(cSNI - rng.Column + 1).Value2
    A_As = rng.Columns(cAsig - rng.Column + 1).Value2
    If cAfec > 0 Then A_Af = rng.Columns(cAfec - rng.Column + 1).Value2

    Dim dict As Object: Set dict = CreateObject("Scripting.Dictionary"): dict.CompareMode = vbTextCompare
    Dim r As Long, n As Long: n = rng.Rows.count
    Dim k As String, v As Variant, ue2 As String, dRA As String, sni As String
    Integridad_MarcarFuente "AsignadosGastos"

    For r = 2 To n
        If CLngFast(A_PG(r, 1)) = INV_PG Then              ' solo PG=3, no se filtra por SPG
            ue2 = NormalizeUE(A_UE(r, 1))
            If Len(ue2) = 0 Then
                Integridad_RegistrarFuenteSegura INTEGRITY_PRIMARY_SHEET, "AsignadosGastos", _
                    "Asignado", A_As(r, 1), False, "UE_VACIA", _
                    "Inversiones/Asignados fila " & CStr(rng.row + r - 1)
                If cAfec > 0 Then Integridad_RegistrarFuenteSegura INTEGRITY_PRIMARY_SHEET, _
                    "AsignadosGastos", "Afectado", A_Af(r, 1), False, "UE_VACIA", _
                    "Inversiones/Afectado fila " & CStr(rng.row + r - 1)
                GoTo NextR
            End If
            If cDRA > 0 Then dRA = CStr(A_DRA(r, 1)) Else dRA = ""
            If cSNI > 0 Then sni = CStr(A_SNI(r, 1)) Else sni = ""

            k = CStr(CLngFast(A_PG(r, 1))) & "-" & _
                CStr(CLngFast(A_SPG(r, 1))) & "-" & _
                CStr(A_R(r, 1)) & "-" & _
                CStr(A_RA(r, 1)) & "-" & _
                ue2 & "-" & _
                CStr(A_P(r, 1)) & "-" & _
                sni

            Integridad_RegistrarFuenteSegura INTEGRITY_PRIMARY_SHEET, "AsignadosGastos", _
                "Asignado", A_As(r, 1), True, k, _
                "Inversiones/Asignados fila " & CStr(rng.row + r - 1)
            If cAfec > 0 Then Integridad_RegistrarFuenteSegura INTEGRITY_PRIMARY_SHEET, _
                "AsignadosGastos", "Afectado", A_Af(r, 1), True, k, _
                "Inversiones/Afectado fila " & CStr(rng.row + r - 1)

            If Not dict.Exists(k) Then
                dict.Add k, Array(A_PG(r, 1), A_SPG(r, 1), A_R(r, 1), A_RA(r, 1), _
                                  dRA, A_UE(r, 1), ue2, A_P(r, 1), sni, 0#, 0#)
            End If
            v = dict(k)
            v(9) = v(9) + CDblFast(A_As(r, 1))                 ' Asignado
            If cAfec > 0 Then v(10) = v(10) + CDblFast(A_Af(r, 1)) ' Afectado
            dict(k) = v
        End If
NextR:
    Next r

    Set wb = wsSrc.parent
    On Error Resume Next: Application.DisplayAlerts = False: wb.Sheets("ValoresINV").Delete: Application.DisplayAlerts = True: On Error GoTo 0
    Set wsOut = wb.Sheets.Add: wsOut.name = "ValoresINV"

    wsOut.Range("A1:L1").Value2 = Array( _
        "PG", "Spg", "Rubro", "R. Aux", "Descripcin R.Aux.", _
        "UE", "UE2", "Proy", "SNIIP", _
        "Asignado", "Afectado", "CONCATENAR")

    If dict.count > 0 Then
        Dim out As Variant, keys As Variant, i As Long
        keys = dict.keys
        ReDim out(1 To dict.count, 1 To 12)
        For i = 0 To dict.count - 1
            v = dict(keys(i))
            out(i + 1, 1) = v(0)  ' PG
            out(i + 1, 2) = v(1)  ' Spg
            out(i + 1, 3) = v(2)  ' Rubro
            out(i + 1, 4) = v(3)  ' R.Aux
            out(i + 1, 5) = v(4)  ' Desc R.Aux
            out(i + 1, 6) = v(5)  ' UE
            out(i + 1, 7) = v(6)  ' UE2
            out(i + 1, 8) = v(7)  ' Proy
            out(i + 1, 9) = v(8)  ' SNIIP
            out(i + 1, 10) = v(9) ' Asignado
            out(i + 1, 11) = v(10) ' Afectado
            out(i + 1, 12) = keys(i) ' CONCATENAR
        Next i
        wsOut.Range("A2").Resize(dict.count, 12).Value2 = out
    End If

    Set CrearValoresINV_SinPivot = wsOut
End Function

' ==========================
' PASO 2: crear reporte y volcar base
' ==========================
Private Sub Paso2_INV_CrearReporte( _
    ByVal wsValores As Worksheet, _
    ByRef wsRep As Worksheet, _
    ByRef firstRow As Long, _
    ByRef lastRow As Long, _
    ByVal wb As Workbook)

    If wsValores Is Nothing Then Exit Sub
    Set wsRep = wb.Sheets(1)
    wsRep.name = "Inversiones"

    Dim headers As Variant
    headers = Array( _
        "PG", "Spg", "Rubro", "R. Aux", "Descripcin R.Aux.", _
        "UE", "UE2", "Proy", "SNIIP", _
        "Asignado", "CONCATENAR", _
        "Ene", "Feb", "Mar", "Abr", "May", "Jun", "Jul", "Ago", "Set", "Oct", "Nov", "Dic", _
        "Acumulado", "Afectado", "Comprometido", "Comp. no liq.", "Saldo", "% Ejecutado", "% Comp" _
    )

    Dim i As Long
    For i = LBound(headers) To UBound(headers)
        wsRep.Cells(2, i + 1).Value2 = headers(i)
    Next i

    With wsRep.Range("A1:D1")
        .Merge: .Value2 = "Fecha de reporte: (se definir luego)": .Font.Size = 11
    End With
    On Error Resume Next: wsRep.Range("A1").Characters(1, 18).Font.Bold = True: On Error GoTo 0

    With wsRep.Range(wsRep.Cells(1, 12), wsRep.Cells(1, 23))   ' meses en 12..23
        .Merge: .Value2 = "EJECUTADO": .Font.Bold = True: .Font.Size = 11
        .HorizontalAlignment = xlCenter: .VerticalAlignment = xlCenter
        .Interior.Color = RGB(200, 200, 200): .Borders.Weight = xlThin
    End With
    wsRep.Range(wsRep.Cells(2, 12), wsRep.Cells(2, 23)).HorizontalAlignment = xlCenter

    firstRow = 3

    ' Mapear y escribir desde ValoresINV
    Dim h As Object: Set h = HeaderMapCached(wsValores, 1)
    Dim cPG As Long, cSpg As Long, cR As Long, cRA As Long, cDRA As Long
    Dim cUE As Long, cUE2 As Long, cP As Long, cSNI As Long
    Dim cAs As Long, cAf As Long, cK As Long

    cPG = FirstHdr(h, Array("PG"))
    cSpg = FirstHdr(h, Array("Spg"))
    cR = FirstHdr(h, Array("Rubro"))
    cRA = FirstHdr(h, Array("R. Aux"))
    cDRA = FirstHdr(h, Array("Descripcin R.Aux.", "Descripcion R.Aux."))
    cUE = FirstHdr(h, Array("UE"))
    cUE2 = FirstHdr(h, Array("UE2"))
    cP = FirstHdr(h, Array("Proy", "Proyecto"))
    cSNI = FirstHdr(h, Array("SNIIP", "SNIP"))
    cAs = FirstHdr(h, Array("Asignado"))
    cAf = FirstHdr(h, Array("Afectado"))
    cK = FirstHdr(h, Array("CONCATENAR"))

    If cPG * cSpg * cR * cRA * cUE * cUE2 * cP * cAs * cK = 0 Then Exit Sub

    Dim lastV As Long: lastV = wsValores.Cells(wsValores.Rows.count, cK).End(xlUp).row
    Dim n As Long: n = lastV - 1: If n <= 0 Then lastRow = firstRow - 1: Exit Sub

    Dim aPG As Variant, aSPG As Variant, aR As Variant, aRA As Variant, aDRA As Variant
    Dim aUE As Variant, aUE2 As Variant, aP As Variant, aSNI As Variant
    Dim aAs As Variant, aAf As Variant, aK As Variant, out As Variant

    aPG = wsValores.Range(wsValores.Cells(2, cPG), wsValores.Cells(lastV, cPG)).Value2
    aSPG = wsValores.Range(wsValores.Cells(2, cSpg), wsValores.Cells(lastV, cSpg)).Value2
    aR = wsValores.Range(wsValores.Cells(2, cR), wsValores.Cells(lastV, cR)).Value2
    aRA = wsValores.Range(wsValores.Cells(2, cRA), wsValores.Cells(lastV, cRA)).Value2
    If cDRA > 0 Then aDRA = wsValores.Range(wsValores.Cells(2, cDRA), wsValores.Cells(lastV, cDRA)).Value2
    aUE = wsValores.Range(wsValores.Cells(2, cUE), wsValores.Cells(lastV, cUE)).Value2
    aUE2 = wsValores.Range(wsValores.Cells(2, cUE2), wsValores.Cells(lastV, cUE2)).Value2
    aP = wsValores.Range(wsValores.Cells(2, cP), wsValores.Cells(lastV, cP)).Value2
    If cSNI > 0 Then aSNI = wsValores.Range(wsValores.Cells(2, cSNI), wsValores.Cells(lastV, cSNI)).Value2
    aAs = wsValores.Range(wsValores.Cells(2, cAs), wsValores.Cells(lastV, cAs)).Value2
    If cAf > 0 Then aAf = wsValores.Range(wsValores.Cells(2, cAf), wsValores.Cells(lastV, cAf)).Value2
    aK = wsValores.Range(wsValores.Cells(2, cK), wsValores.Cells(lastV, cK)).Value2

    ReDim out(1 To n, 1 To UBound(headers) + 1)
    Dim r As Long
    For r = 1 To n
        out(r, 1) = aPG(r, 1)
        out(r, 2) = aSPG(r, 1)
        out(r, 3) = aR(r, 1)
        out(r, 4) = aRA(r, 1)
        If cDRA > 0 Then out(r, 5) = aDRA(r, 1) Else out(r, 5) = ""
        out(r, 6) = aUE(r, 1)
        out(r, 7) = aUE2(r, 1)
        out(r, 8) = aP(r, 1)
        If cSNI > 0 Then out(r, 9) = aSNI(r, 1) Else out(r, 9) = ""
        out(r, 10) = CDblFast(aAs(r, 1))
        out(r, 11) = aK(r, 1)                               ' CONCATENAR
        out(r, 25) = IIf(cAf > 0, CDblFast(aAf(r, 1)), 0) ' Afectado (col 25)
    Next r

    wsRep.Cells(firstRow, 1).Resize(n, UBound(headers) + 1).Value2 = out
    lastRow = firstRow + n - 1

    ' Formatos (usar los ndices especficos de INV)
    With wsRep
        .Range(.Cells(firstRow, 10), .Cells(lastRow, 10)).NumberFormat = "#,##0"       ' Asignado
        .Range(.Cells(firstRow, 12), .Cells(lastRow, 23)).NumberFormat = "#,##0"       ' Meses + Acum
        .Range(.Cells(firstRow, 24), .Cells(lastRow, 28)).NumberFormat = "#,##0"       ' Acum/Afect/Comp/AcVsC/Saldo
        .Range(.Cells(firstRow, 29), .Cells(lastRow, 30)).NumberFormat = "0.00%"       ' %
        AplicarZebra wsRep, firstRow, lastRow, 30
        With .Range(.Cells(2, 1), .Cells(lastRow, 30)).Borders
            .item(xlEdgeLeft).Weight = xlThin
            .item(xlEdgeTop).Weight = xlThin
            .item(xlEdgeBottom).Weight = xlThin
            .item(xlEdgeRight).Weight = xlThin
            .item(xlInsideVertical).Weight = xlThin
            .item(xlInsideHorizontal).Weight = xlThin
        End With
        On Error Resume Next
        .Activate: .Range("A3").Select
        With .parent.Windows(1)
            .FreezePanes = False: .SplitRow = 0: .SplitColumn = 0: .FreezePanes = True
        End With
        On Error GoTo 0
    End With

    ' Totales
    Dim filaTot As Long: filaTot = lastRow + 1
    wsRep.Cells(filaTot, 5).Value2 = "TOTAL"
    Dim c As Long
    For c = 10 To 28
        If c <> 11 Then ' saltar CONCAT
            wsRep.Cells(filaTot, c).formula = "=SUM(" & wsRep.Cells(firstRow, c).Address(False, False) & ":" & wsRep.Cells(lastRow, c).Address(False, False) & ")"
        End If
    Next c
    On Error Resume Next: wsRep.names("FilaTotales").Delete: On Error GoTo 0
    wsRep.names.Add name:="FilaTotales", RefersTo:=wsRep.Cells(filaTot, 1)

    ' % (totales)
    wsRep.Cells(filaTot, 29).formulaR1C1 = "=IFERROR(RC[-5]/RC[-19],0)" ' Acumulado / Asignado
    wsRep.Cells(filaTot, 30).formulaR1C1 = "=IFERROR(RC[-4]/RC[-20],0)" ' Comprometido / Asignado
    wsRep.Range(wsRep.Cells(filaTot, 29), wsRep.Cells(filaTot, 30)).NumberFormat = "0.00%"
    wsRep.Range(wsRep.Cells(filaTot, 10), wsRep.Cells(filaTot, 30)).Calculate

    ' Cerrar Asignados (la hoja ValoresINV vive all)
    On Error Resume Next
    Dim wbOrigenINV As Workbook
    Set wbOrigenINV = wsValores.parent
    If Not wbOrigenINV Is Nothing Then wbOrigenINV.Close saveChanges:=False
    Set wsValores = Nothing
    On Error GoTo 0
End Sub

' ==========================
' PASO 3: Ejecuciones mensuales (Ene..Dic)
' ==========================
Private Sub ProcesarEjecucionesPorMes_SinPivot_INV( _
    ByVal wsRep As Worksheet, ByVal firstRow As Long, ByVal lastRow As Long, _
    ByRef fechaRep As Date, Optional ByVal rowByKey As Object = Nothing)

    If wsRep Is Nothing Or lastRow < firstRow Then Exit Sub

    Dim ult As String: ult = UltimoExcelPorCreacion(PathEjecuciones())
    If Len(ult) = 0 Then Exit Sub
    fechaRep = FileDateTime(ult)
    LogAdd "EJEC_INV", "Fuente", ult

    Dim wb As Workbook, ws As Worksheet, rng As Range, h As Object
    Dim cPG As Long, cSpg As Long, cRub As Long, cRAux As Long, cUE As Long, cProy As Long, cSNI As Long
    Dim cF As Long, cI As Long, cE As Long
    Dim A_PG As Variant, A_SPG As Variant, A_R As Variant, A_RA As Variant, A_UE As Variant, A_P As Variant, A_SNI As Variant
    Dim A_F As Variant, A_I As Variant, A_E As Variant
    Dim r As Long, inact As VbMsgBoxResult

    Set wb = AbrirLigero(ult, True): If wb Is Nothing Then Exit Sub
    Set ws = wb.Sheets(1)

    If Not gTieneDecisionInactivas Then gProcesarInactivas = PreguntarInactivas(): gTieneDecisionInactivas = True
    inact = gProcesarInactivas

    Set rng = RangoDatosTight(ws, 1, 1): If rng Is Nothing Then wb.Close False: Exit Sub
    Set h = HeaderMapCached(ws, 1)

    cPG = FirstHdr(h, Array("PG Código numérico", "PG CODIGO NUMERICO", "PG"))
    cSpg = FirstHdr(h, Array("Spg Código numérico", "SPG CODIGO NUMERICO", "SPG"))
    cRub = FirstHdr(h, Array("Rubro Código numérico", "RUBRO CODIGO NUMERICO", "Rubro"))
    cRAux = FirstHdr(h, Array("R. Aux Código numérico", "R. AUX CODIGO NUMERICO", "R. Aux"))
    cUE = FirstHdr(h, Array("UE Código numérico", "UE CODIGO NUMERICO", "UE"))
    cProy = FirstHdr(h, Array("Proyecto", "Proy"))
    cSNI = FirstHdr(h, Array("SNIP Código numérico", "SNIP CODIGO NUMERICO", "SNIIP", "SNIP"))
    cF = FirstHdr(h, Array("Fecha valor", "FECHA VALOR", "FECHA"))
    cI = FirstHdr(h, Array("Importe moneda nacional", "IMPORTE MONEDA NACIONAL", "IMPORTE", "MONTO"))
    cE = FirstHdr(h, Array("Estado", "ESTADO"))

    If cPG * cRub * cRAux * cUE * cProy * cF * cI = 0 Then wb.Close False: Exit Sub
    Integridad_MarcarFuente "Ejecuciones"

    A_PG = rng.Columns(cPG - rng.Column + 1).Value2
    A_SPG = IIf(cSpg > 0, rng.Columns(cSpg - rng.Column + 1).Value2, Empty)
    A_R = rng.Columns(cRub - rng.Column + 1).Value2
    A_RA = rng.Columns(cRAux - rng.Column + 1).Value2
    A_UE = rng.Columns(cUE - rng.Column + 1).Value2
    A_P = rng.Columns(cProy - rng.Column + 1).Value2
    If cSNI > 0 Then A_SNI = rng.Columns(cSNI - rng.Column + 1).Value2
    A_F = rng.Columns(cF - rng.Column + 1).Value2
    A_I = rng.Columns(cI - rng.Column + 1).Value2
    If cE > 0 Then A_E = rng.Columns(cE - rng.Column + 1).Value2

    Dim n As Long: n = lastRow - firstRow + 1
    Dim out() As Double: ReDim out(1 To n, 1 To 12)
    Dim k As String, rr As Long, mm As Long, sni As String

    For r = 2 To rng.Rows.count
        If CLngFast(A_PG(r, 1)) = INV_PG Then       ' solo PG=3
            If (cE = 0) Or (inact = vbYes) Or (CStr(A_E(r, 1)) = ITEM_ACTIVA) Then
                ' mes
                If IsDate(A_F(r, 1)) Then
                    mm = Month(CDate(A_F(r, 1)))
                ElseIf IsNumeric(A_F(r, 1)) Then
                    mm = Month(CDate(CDbl(A_F(r, 1))))
                Else
                    mm = TryGetMonth(A_F(r, 1))
                End If
                If mm >= 1 And mm <= 12 Then
                    If cSNI > 0 Then sni = CStr(A_SNI(r, 1)) Else sni = ""
                    k = CStr(INV_PG) & "-" & CStr(IIf(cSpg > 0, CLngFast(A_SPG(r, 1)), 0)) & "-" & _
                        CStr(A_R(r, 1)) & "-" & CStr(A_RA(r, 1)) & "-" & _
                        NormalizeUE(A_UE(r, 1)) & "-" & CStr(A_P(r, 1)) & "-" & sni
                    If rowByKey.Exists(k) Then
                        rr = rowByKey(k)
                        If Integridad_RegistrarFuenteSegura(wsRep.name, "Ejecuciones", _
                            Integridad_MesHeader(mm), A_I(r, 1), True, k, _
                            "Inversiones/Ejecuciones fila " & CStr(rng.row + r - 1)) Then _
                            out(rr, mm) = out(rr, mm) + CDblFast(A_I(r, 1))
                    Else
                        Integridad_RegistrarFuenteSegura wsRep.name, "Ejecuciones", _
                            Integridad_MesHeader(mm), A_I(r, 1), False, k, _
                            "Inversiones/Ejecuciones fila " & CStr(rng.row + r - 1)
                    End If
                Else
                    Integridad_RegistrarProblema "Inversiones/Ejecuciones fila " & _
                        CStr(rng.row + r - 1) & ": fecha invalida."
                End If
            End If
        End If
    Next r

    wsRep.Range(wsRep.Cells(firstRow, 12), wsRep.Cells(lastRow, 23)).Value2 = out
    wb.Close False
End Sub

' ==========================
' PASO 4: Compromisos acumulados (col 26)
' ==========================
Private Sub ProcesarCompromisosAcumulado_SinPivot_INV( _
    ByVal wsRep As Worksheet, ByVal firstRow As Long, ByVal lastRow As Long, _
    ByRef fechaComp As Date, Optional ByVal rowByKey As Object = Nothing)

    If wsRep Is Nothing Or lastRow < firstRow Then Exit Sub

    Dim ult As String: ult = UltimoExcelPorCreacion(PathCompromisos(), 15#)
    If Len(ult) = 0 Then Exit Sub
    fechaComp = FileDateTime(ult)
    LogAdd "COMP_INV", "Fuente", ult

    Dim wb As Workbook, ws As Worksheet, rng As Range, h As Object
    Dim cPG As Long, cSpg As Long, cRub As Long, cRAux As Long, cUE As Long, cProy As Long, cSNI As Long
    Dim cI As Long, cE As Long
    Dim A_PG As Variant, A_SPG As Variant, A_R As Variant, A_RA As Variant, A_UE As Variant, A_P As Variant, A_SNI As Variant
    Dim A_I As Variant, A_E As Variant
    Dim r As Long, inact As VbMsgBoxResult

    Set wb = AbrirLigero(ult, True): If wb Is Nothing Then Exit Sub
    Set ws = wb.Sheets(1)

    If Not gTieneDecisionInactivas Then gProcesarInactivas = PreguntarInactivas(): gTieneDecisionInactivas = True
    inact = gProcesarInactivas

    Set rng = RangoDatosTight(ws, 1, 1): If rng Is Nothing Then wb.Close False: Exit Sub
    Set h = HeaderMapCached(ws, 1)

    cPG = FirstHdr(h, Array("PG Código numérico", "PG CODIGO NUMERICO", "PG"))
    cSpg = FirstHdr(h, Array("Spg Código numérico", "SPG CODIGO NUMERICO", "SPG"))
    cRub = FirstHdr(h, Array("Rubro Código numérico", "RUBRO CODIGO NUMERICO", "Rubro"))
    cRAux = FirstHdr(h, Array("R. Aux Código numérico", "R. AUX CODIGO NUMERICO", "R. Aux"))
    cUE = FirstHdr(h, Array("UE Código numérico", "UE CODIGO NUMERICO", "UE"))
    cProy = FirstHdr(h, Array("Proyecto", "Proy"))
    cSNI = FirstHdr(h, Array("SNIP Código numérico", "SNIP CODIGO NUMERICO", "SNIIP", "SNIP"))
    cI = FirstHdr(h, Array("Importe moneda nacional", "IMPORTE MONEDA NACIONAL", "IMPORTE", "MONTO"))
    cE = FirstHdr(h, Array("Estado", "ESTADO"))

    If cPG * cRub * cRAux * cUE * cProy * cI = 0 Then wb.Close False: Exit Sub
    Integridad_MarcarFuente "Compromisos"

    A_PG = rng.Columns(cPG - rng.Column + 1).Value2
    A_SPG = IIf(cSpg > 0, rng.Columns(cSpg - rng.Column + 1).Value2, Empty)
    A_R = rng.Columns(cRub - rng.Column + 1).Value2
    A_RA = rng.Columns(cRAux - rng.Column + 1).Value2
    A_UE = rng.Columns(cUE - rng.Column + 1).Value2
    A_P = rng.Columns(cProy - rng.Column + 1).Value2
    If cSNI > 0 Then A_SNI = rng.Columns(cSNI - rng.Column + 1).Value2
    A_I = rng.Columns(cI - rng.Column + 1).Value2
    If cE > 0 Then A_E = rng.Columns(cE - rng.Column + 1).Value2

    Dim n As Long: n = lastRow - firstRow + 1
    Dim out() As Double: ReDim out(1 To n, 1 To 1)
    Dim k As String, rr As Long, sni As String

    For r = 2 To rng.Rows.count
        If CLngFast(A_PG(r, 1)) = INV_PG Then
            If (cE = 0) Or (inact = vbYes) Or (CStr(A_E(r, 1)) = ITEM_ACTIVA) Then
                If cSNI > 0 Then sni = CStr(A_SNI(r, 1)) Else sni = ""
                k = CStr(INV_PG) & "-" & CStr(IIf(cSpg > 0, CLngFast(A_SPG(r, 1)), 0)) & "-" & _
                    CStr(A_R(r, 1)) & "-" & CStr(A_RA(r, 1)) & "-" & _
                    NormalizeUE(A_UE(r, 1)) & "-" & CStr(A_P(r, 1)) & "-" & sni
                If rowByKey.Exists(k) Then
                    rr = rowByKey(k)
                    If Integridad_RegistrarFuenteSegura(wsRep.name, "Compromisos", _
                        "Comprometido", A_I(r, 1), True, k, _
                        "Inversiones/Compromisos fila " & CStr(rng.row + r - 1)) Then _
                        out(rr, 1) = out(rr, 1) + CDblFast(A_I(r, 1))
                Else
                    Integridad_RegistrarFuenteSegura wsRep.name, "Compromisos", _
                        "Comprometido", A_I(r, 1), False, k, _
                        "Inversiones/Compromisos fila " & CStr(rng.row + r - 1)
                End If
            End If
        End If
    Next r

    wsRep.Range(wsRep.Cells(firstRow, 26), wsRep.Cells(lastRow, 26)).Value2 = out
    wb.Close False
End Sub

' ==========================
' PASO 5: derivados + resumen + guardar
' ==========================
Private Sub Paso5_INV_FinYGuardar( _
    ByVal wsRep As Worksheet, ByVal firstRow As Long, ByVal lastRow As Long, ByVal fechaRep As Date)

    If wsRep Is Nothing Or lastRow < firstRow Then Exit Sub

    Dim n As Long: n = lastRow - firstRow + 1
    Dim arrMes As Variant, arrAsig As Variant, arrComp As Variant, arrAfec As Variant
    Dim i As Long, j As Long
    Dim arrAcum() As Double, arrAcVsComp() As Double, arrSaldo() As Double
    Dim arrPEjec() As Double, arrPComp() As Double

    arrMes = wsRep.Range(wsRep.Cells(firstRow, 12), wsRep.Cells(lastRow, 23)).Value2 ' Ene..Dic
    arrAsig = wsRep.Range(wsRep.Cells(firstRow, 10), wsRep.Cells(lastRow, 10)).Value2  ' Asignado
    arrAfec = wsRep.Range(wsRep.Cells(firstRow, 25), wsRep.Cells(lastRow, 25)).Value2  ' Afectado
    arrComp = wsRep.Range(wsRep.Cells(firstRow, 26), wsRep.Cells(lastRow, 26)).Value2  ' Comprometido

    ReDim arrAcum(1 To n, 1 To 1)
    ReDim arrAcVsComp(1 To n, 1 To 1)
    ReDim arrSaldo(1 To n, 1 To 1)
    ReDim arrPEjec(1 To n, 1 To 1)
    ReDim arrPComp(1 To n, 1 To 1)

    Dim s As Double, a As Double, c As Double
    For i = 1 To n
        s = 0
        For j = 1 To 12
            If IsNumeric(arrMes(i, j)) Then s = s + CDbl(arrMes(i, j))
        Next j
        arrAcum(i, 1) = s
        a = 0: If IsNumeric(arrAsig(i, 1)) Then a = CDbl(arrAsig(i, 1))
        c = 0: If IsNumeric(arrComp(i, 1)) Then c = CDbl(arrComp(i, 1))
        arrAcVsComp(i, 1) = c - s
        arrSaldo(i, 1) = a - s
        If a <> 0 Then
            arrPEjec(i, 1) = s / a              ' % Ejecutado = Acum/Asignado
            arrPComp(i, 1) = c / a              ' % Comp = Comp/Asignado
        Else
            arrPEjec(i, 1) = 0
            arrPComp(i, 1) = 0
        End If
    Next i

    wsRep.Range(wsRep.Cells(firstRow, 24), wsRep.Cells(lastRow, 24)).Value2 = arrAcum           ' Acumulado
    wsRep.Range(wsRep.Cells(firstRow, 27), wsRep.Cells(lastRow, 27)).Value2 = arrAcVsComp       ' Comp. no liq.
    wsRep.Range(wsRep.Cells(firstRow, 28), wsRep.Cells(lastRow, 28)).Value2 = arrSaldo          ' Saldo
    wsRep.Range(wsRep.Cells(firstRow, 29), wsRep.Cells(lastRow, 29)).Value2 = arrPEjec          ' % Ejecutado
    wsRep.Range(wsRep.Cells(firstRow, 30), wsRep.Cells(lastRow, 30)).Value2 = arrPComp          ' % Comp
    OcultarColumnasComprometido wsRep, 2

    With wsRep
        .Range(.Cells(firstRow, 24), .Cells(lastRow, 28)).NumberFormat = "#,##0"
        .Range(.Cells(firstRow, 29), .Cells(lastRow, 30)).NumberFormat = "0.00%"
    End With

    RecalcularFilaTotales wsRep

    ' Resumen lineal vs real (usa % Ejecutado total col 29)
    AgregarCuadroResumen_INV wsRep, firstRow, lastRow, fechaRep

    ' --- Migrar LOG una vez, antes de guardar ---
    On Error Resume Next
    Application.DisplayAlerts = False
    wsRep.parent.Worksheets("Log").Delete
    Application.DisplayAlerts = True
    On Error GoTo 0

    MigrarLogAlReporte wsRep.parent
    On Error Resume Next: FormatearHojaLog Nothing: On Error GoTo 0

    ' Ajustes y guardado
    With wsRep
        .Columns("A:AD").EntireColumn.AutoFit
        On Error Resume Next
        .Activate
        With .parent.Windows(1)
            .FreezePanes = False: .SplitRow = 0: .SplitColumn = 0
        End With
        .Range("A3").Select
        With .parent.Windows(1): .FreezePanes = True: End With
        On Error GoTo 0
    End With

    GuardarReporteINV wsRep, fechaRep
End Sub

Private Sub AgregarCuadroResumen_INV( _
    ByVal wsRep As Worksheet, ByVal firstRow As Long, ByVal lastRow As Long, ByVal fechaRep As Date)

    Dim anio As Long, inicio As Date, sig As Date
    anio = Year(fechaRep)
    inicio = DateSerial(anio, 1, 1): sig = DateSerial(anio + 1, 1, 1)
    Dim pctLineal As Double
    If sig > inicio Then pctLineal = (DateDiff("d", inicio, fechaRep) + 1) / (sig - inicio) Else pctLineal = 0

    Dim filaTot As Long: filaTot = wsRep.names("FilaTotales").RefersToRange.row
    Dim r0 As Long: r0 = filaTot + 2
    Dim c0 As Long: c0 = 27   ' cerca de "Comp. no liq." en INV

    With wsRep
        .Range(.Cells(r0 + 0, c0), .Cells(r0 + 0, c0 + 1)).Merge
        .Range(.Cells(r0 + 1, c0), .Cells(r0 + 1, c0 + 1)).Merge
        .Range(.Cells(r0 + 2, c0), .Cells(r0 + 2, c0 + 1)).Merge

        .Cells(r0 + 0, c0).Value2 = "Ejec. lineal"
        .Cells(r0 + 1, c0).Value2 = "Ejec. real"
        .Cells(r0 + 2, c0).Value2 = "Diferencia"

        .Cells(r0 + 0, c0 + 2).Value2 = pctLineal
        .Cells(r0 + 1, c0 + 2).formula = "=" & .Cells(filaTot, 29).Address(False, False) ' % Ejecutado total
        .Cells(r0 + 2, c0 + 2).formula = "=" & .Cells(r0 + 0, c0 + 2).Address(False, False) & "-" & .Cells(r0 + 1, c0 + 2).Address(False, False)
        .Range(.Cells(r0, c0 + 2), .Cells(r0 + 2, c0 + 2)).NumberFormat = "0.00%"

        With .Range(.Cells(r0, c0), .Cells(r0 + 2, c0 + 2))
            .Font.name = "Calibri": .Font.Size = 10
            .Borders(xlEdgeLeft).Weight = xlThin
            .Borders(xlEdgeTop).Weight = xlThin
            .Borders(xlEdgeBottom).Weight = xlThin
            .Borders(xlEdgeRight).Weight = xlThin
            .Borders(xlInsideVertical).Weight = xlThin
            .Borders(xlInsideHorizontal).Weight = xlThin
        End With
        .Range(.Cells(r0, c0), .Cells(r0 + 2, c0 + 1)).Interior.Color = RGB(230, 230, 230)
    End With
    
    ' --- Formato condicional: pinta % que superen la ejecucin lineal ---
    Dim rE As Range, celLinea As Range
    With wsRep
        Set celLinea = .Cells(r0, c0 + 2)
        Set rE = .Range(.Cells(firstRow, 29), .Cells(lastRow, 29)) ' % Ejecutado
    End With
    If Not rE Is Nothing Then
        On Error Resume Next
        rE.FormatConditions.Delete
        On Error GoTo 0
        With rE.FormatConditions.Add(Type:=xlExpression, _
            Formula1:="=" & rE.Cells(1, 1).Address(False, False) & ">" & celLinea.Address(True, True))
            .Interior.Color = RGB(255, 192, 0): .Font.Bold = True: .Font.Color = vbBlack
        End With
    End If

End Sub

Private Sub GuardarReporteINV(ByVal wsRep As Worksheet, ByVal fechaRep As Date)
    If wsRep Is Nothing Then Exit Sub
    Dim wb As Workbook: Set wb = wsRep.parent

    Dim base As String: base = PathReportesGenerados()
    Dim rutaMes As String: rutaMes = base & Format(fechaRep, "mm-yyyy") & "\"
    EnsureFolder base: EnsureFolder rutaMes

    EscribirFechaReporteVisible wsRep, fechaRep, "A1:F1"
    RecalcularFilaTotales wsRep
    EliminarColumnaPorEncabezado wsRep, "CONCATENAR", 2
    AplicarFormatoComunReporte wsRep, 3, wsRep.Cells(wsRep.Rows.count, 1).End(xlUp).row

    Dim nombre As String, fullPath As String
    nombre = NombreArchivoReporteSeguimiento("Reporte_Inversiones", fechaRep, ".xlsx")
    fullPath = rutaMes & nombre

    LogAdd "GUARDAR", "Inversiones", fullPath

    Application.DisplayAlerts = False
    SaveReportWorkbook wb, fullPath, "Inversiones", "Inversiones"
    Application.DisplayAlerts = True

    wb.Close saveChanges:=False
End Sub

'========================================================
' REPORTE DE TRANSFERENCIAS (PG=2; SPG {51,55,57,58,59,71,79})
' - Agrupa por Rubro Auxiliar (muestra código + descripcin)
' - Sin cupos
' - Saldos = Asignado - Acumulado
' - %Ejec y %Comp sobre Asignado
' - Ejecutado por mes si hay fechas en Ejecuciones
'========================================================

' --- Conjunto de SPG para Transferencias ---
Private Function IsSPG_Transfer(ByVal v As Variant) As Boolean
    Dim x As Long
    x = CLngFast(v)
    Select Case x
        Case 51, 55, 57, 58, 59, 71, 79
            IsSPG_Transfer = True
        Case Else
            IsSPG_Transfer = False
    End Select
End Function

Private Function EstadoEsActivaNorm(ByVal v As Variant) As Boolean
    Dim estadoNorm As String
    estadoNorm = LCase$(Trim$(CStr(v)))
    estadoNorm = Replace(estadoNorm, ChrW$(&HED), "i")
    estadoNorm = Replace(estadoNorm, ChrW$(&HCD), "i")
    EstadoEsActivaNorm = (estadoNorm = ITEM_ACTIVA)
End Function

' --- Helper: buscar primera coincidencia entre posibles encabezados ---
Public Function FirstHdr(ByVal h As Object, ByVal candidates As Variant) As Long
    Dim i As Long, c As String
    FirstHdr = 0
    For i = LBound(candidates) To UBound(candidates)
        c = candidates(i)
        FirstHdr = hdr(h, c)
        If FirstHdr > 0 Then Exit Function
    Next i
End Function

Private Sub OcultarColumnaPorEncabezados(ByVal ws As Worksheet, _
                                         ByVal headerRow As Long, _
                                         ByVal headers As Variant)
    If ws Is Nothing Then Exit Sub
    If IsEmpty(headers) Then Exit Sub

    Dim h As Object
    Set h = HeaderMapCached(ws, headerRow)
    If h Is Nothing Then Exit Sub

    Dim header As Variant, col As Long
    For Each header In headers
        col = hdr(h, CStr(header))
        If col > 0 Then ws.Columns(col).EntireColumn.Hidden = True
    Next header
End Sub

Private Sub OcultarColumnasComprometido(ByVal ws As Worksheet, ByVal headerRow As Long)
    If ws Is Nothing Then Exit Sub
    OcultarColumnaPorEncabezados ws, headerRow, Array("Comprometido")
    OcultarColumnaPorEncabezados ws, headerRow, Array("% Comp", "% Comp.", "% Comprometido", "% Comprom.", "% COMP", "% COMP.", "% COMPROMETIDO")
End Sub

'-----------------------------------------
' Sub principal (punto de entrada)
'-----------------------------------------
Public Sub GenerarReporteTransferencias()
    Dim prevCalc As XlCalculation, prevScr As Boolean, prevEv As Boolean
    Dim prevStatusBar As Variant
    Dim wsValores As Worksheet
    Dim wsReporte As Worksheet
    Dim filaInicio As Long, filaUlt As Long
    Dim fechaEjec As Date, fechaComp As Date
    Dim compromisosArr As Variant
    Dim t0 As Double: t0 = Timer

    If Not gTieneDecisionInactivas Then
        UI_PropagarProcesarInactivas   ' segunda lnea de defensa: leer el panel si nadie lo hizo
    End If

    InitReportContext True
    Integridad_IniciarReporte "Transferencias"
    Dim wbAsig As Workbook, wbEjec As Workbook
    Set wbAsig = OpenAsignadosWB()     ' ASIGNADOS comn
    Set wbEjec = OpenEjecucionesWB()   ' EJECUCIONES comn

    prevCalc = Application.Calculation
    prevScr = Application.ScreenUpdating
    prevEv = Application.EnableEvents
    prevStatusBar = Application.StatusBar

    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual

    Set gLogBook = Nothing
    LogInitLegacy
    LogAdd "INICIO", "GenerarReporteTransferencias"

    On Error GoTo EH

    ClearHeaderMapCache

    ' siempre respetar la decisin propagada (salvo modo silencioso sin panel)
    If gSilent Then
        gProcesarInactivas = gDefaultInactivas
        gTieneDecisionInactivas = True
        gProcesarInactivasFromPanel = False
    ElseIf Not gProcesarInactivasFromPanel Then
        gTieneDecisionInactivas = False
    End If

    ' PASO 0 (opcional)
    LogPasoStart "PASO 0", "Inicio | Usuario=" & Environ$("Username")
    LogPasoEnd "PASO 0", "OK"

    ' PASO 1: valores base por Rubro Auxiliar
    LogPasoStart "PASO 1", "Valores base | Usuario=" & Environ$("Username")
    Paso1_PrepararDatosBase_Transf wsValores
    If wsValores Is Nothing Then GoTo FIN
    LogPasoEnd "PASO 1", "OK"
    
    ' === Crear libro de reporte vaco y MIGRAR el Log aqu ===
    Dim wbRep As Workbook
    Set wbRep = Application.Workbooks.Add(xlWBATWorksheet)   ' 1 hoja
    MigrarLogAlReporte wbRep                                  ' copia el Log y redirige gLogBook al reporte
    On Error Resume Next
    FormatearHojaLog Nothing                                  ' asegura formato/congelado en hoja Log del reporte
    On Error GoTo 0

    ' PASO 2: crear reporte y volcar asignados
    LogPasoStart "PASO 2", "Crear reporte"
    Paso2_CrearReporte_Transf wsValores, wsReporte, filaInicio, filaUlt, wbRep
    If wsReporte Is Nothing Then GoTo FIN
    LogPasoEnd "PASO 2", "Filas=" & (filaUlt - filaInicio + 1)

   ' PASO 3: ejecuciones por mes (si hay)
    LogPasoStart "PASO 3", "Ejecuciones"
    Dim rowByKey As Object
    Set rowByKey = BuildRowByKey(wsReporte, filaInicio, filaUlt, 1)
    ProcesarEjecucionesPorMes_SinPivot_Transf wsReporte, filaInicio, filaUlt, fechaEjec, rowByKey
    LogPasoEnd "PASO 3", "Fecha=" & Format(fechaEjec, "dd/mm/yyyy")

    ' PASO 4: compromisos (acumulado por Rubro Aux)
    LogPasoStart "PASO 4", "Compromisos"
    ProcesarCompromisosAcumulado_SinPivot_Transf wsReporte, filaInicio, filaUlt, fechaComp, rowByKey, compromisosArr
    LogPasoEnd "PASO 4", "Fecha=" & Format(fechaComp, "dd/mm/yyyy")

    ' PASO 5: calcular derivados, totales, guardar
    LogPasoStart "PASO 5", "Derivados + Guardar"
    Paso5_FinYGuardar_Transf wsReporte, filaInicio, filaUlt, fechaEjec, compromisosArr
    LogPasoEnd "PASO 5", "OK"

FIN:
    Application.Calculation = prevCalc
    Application.EnableEvents = prevEv
    Application.ScreenUpdating = prevScr

    On Error Resume Next
    Application.StatusBar = "Reporte Transferencias listo en " & Format(Timer - t0, "0.0") & " s."
    DoEvents
    Application.StatusBar = prevStatusBar
    If Not wbAsig Is Nothing Then wbAsig.Close saveChanges:=False
    If Not wbEjec Is Nothing Then wbEjec.Close saveChanges:=False

    On Error GoTo 0

    LogAdd "FIN", "OK", "Duracin=" & Format(Timer - t0, "0.00") & "s"
    Exit Sub

EH:
    MsgBox "Error en GenerarReporteTransferencias (" & Err.Number & "): " & Err.Description, vbExclamation
    LogAdd "ERROR", "GenerarReporteTransferencias", "N=" & Err.Number & " - " & Err.Description
    Resume FIN
End Sub

'-----------------------------------------
' PASO 1  Asignados por Rubro Auxiliar (SIN PIVOT)
'-----------------------------------------
Private Sub Paso1_PrepararDatosBase_Transf(ByRef wsValores As Worksheet)
    Dim wsSrc As Worksheet
    Set wsValores = Nothing

    ' Abre el ltimo archivo de Asignados\Gastos
    Set wsSrc = AbrirUltimoAsignado()
    If wsSrc Is Nothing Then Exit Sub

    ' Construye hoja de valores por Rubro Aux (Asignado)
    Set wsValores = CrearValoresTransf_SinPivot(wsSrc)
End Sub

' Crea hoja con columnas: Rubro Auxiliar | Descripción | Asignado
Private Function CrearValoresTransf_SinPivot(ByVal wsSrc As Worksheet) As Worksheet
    Dim rng As Range, h As Object, wb As Workbook, wsOut As Worksheet
    Dim cPG As Long, cSpg As Long
    Dim cAux As Long, cDesc As Long, cAsig As Long, cAfec As Long
    Dim r As Long, nRows As Long
    Dim ArrPG, ArrSPG, ArrAux, ArrDesc, arrAsig, arrAfec
    Dim dict As Object, key As String, vals As Variant

    If wsSrc Is Nothing Then Exit Function
    Set rng = RangoDatosTight(wsSrc, 1, 1)
    If rng Is Nothing Then Exit Function

    Set h = HeaderMapCached(wsSrc, 1)

    ' === Encabezados tal como vienen en tu archivo de ASIGNADOS ===
    cPG = hdr(h, "PG")                    ' texto
    cSpg = hdr(h, "Spg")                  ' texto
    cAux = hdr(h, "R. Aux")               ' código de Rubro Aux
    cDesc = hdr(h, "Descripcin R.Aux.")  ' descripcin de Rubro Aux
    cAsig = hdr(h, "Asignado")            ' importe Asignado
    cAfec = FirstHdr(h, Array("Afectado", "Suma de Afectado", "Afectado Moneda Nacional"))

    ' Fallbacks mnimos por si alguna variante trae sin punto o acento
    If cDesc = 0 Then cDesc = hdr(h, "Descripcin R.Aux")
    If cDesc = 0 Then cDesc = hdr(h, "Descripcion R.Aux.")
    If cDesc = 0 Then cDesc = hdr(h, "Descripcion R.Aux")

    If cPG * cSpg * cAux * cAsig = 0 Then
        MsgBox "Transferencias: faltan columnas clave (PG/Spg/R. Aux/Asignado).", vbCritical
        Exit Function
    End If

    ' Arrays
    ArrPG = rng.Columns(cPG - rng.Column + 1).Value2
    ArrSPG = rng.Columns(cSpg - rng.Column + 1).Value2
    ArrAux = rng.Columns(cAux - rng.Column + 1).Value2
    If cDesc > 0 Then ArrDesc = rng.Columns(cDesc - rng.Column + 1).Value2
    arrAsig = rng.Columns(cAsig - rng.Column + 1).Value2
    If cAfec > 0 Then arrAfec = rng.Columns(cAfec - rng.Column + 1).Value2

    nRows = rng.Rows.count
    If nRows < 2 Then Exit Function

    Set dict = CreateObject("Scripting.Dictionary")
    dict.CompareMode = vbTextCompare
    Integridad_MarcarFuente "AsignadosGastos"

    Dim sAux As String, sDesc As String, asigV As Double
    For r = 2 To nRows
        ' Filtro PG=2 y SPG en {51,55,57,58,59,71,79}
        If CLngFast(ArrPG(r, 1)) = K_PG Then
            Select Case CLngFast(ArrSPG(r, 1))
                Case 51, 55, 57, 58, 59, 71, 79
                    sAux = Digitos6(ArrAux(r, 1))
                    If Len(sAux) = 0 Then
                        Integridad_RegistrarFuenteSegura INTEGRITY_PRIMARY_SHEET, "AsignadosGastos", _
                            "Asignado", arrAsig(r, 1), False, "CLAVE_VACIA", _
                            "Transferencias/Asignados fila " & CStr(rng.row + r - 1)
                        If cAfec > 0 Then Integridad_RegistrarFuenteSegura INTEGRITY_PRIMARY_SHEET, _
                            "AsignadosGastos", "Afectado", arrAfec(r, 1), False, "CLAVE_VACIA", _
                            "Transferencias/Afectado fila " & CStr(rng.row + r - 1)
                        GoTo NextR
                    End If
                    Integridad_RegistrarFuenteSegura INTEGRITY_PRIMARY_SHEET, "AsignadosGastos", _
                        "Asignado", arrAsig(r, 1), True, sAux, _
                        "Transferencias/Asignados fila " & CStr(rng.row + r - 1)
                    If cAfec > 0 Then Integridad_RegistrarFuenteSegura INTEGRITY_PRIMARY_SHEET, _
                        "AsignadosGastos", "Afectado", arrAfec(r, 1), True, sAux, _
                        "Transferencias/Afectado fila " & CStr(rng.row + r - 1)
                    sDesc = "": If cDesc > 0 Then sDesc = CStr(ArrDesc(r, 1))
                    If Not dict.Exists(sAux) Then dict.Add sAux, Array(sAux, sDesc, 0#, 0#)
                    vals = dict(sAux)
                    asigV = CDblFast(arrAsig(r, 1))
                    vals(2) = vals(2) + asigV
                    If cAfec > 0 Then
                        If IsNumeric(arrAfec(r, 1)) Then vals(3) = vals(3) + CDblFast(arrAfec(r, 1))
                    End If
                    ' conservar ltima descripcin no vaca
                    If Len(Trim$(sDesc)) > 0 Then vals(1) = sDesc
                    dict(sAux) = vals
            End Select
        End If
NextR:
    Next r

    ' Hoja destino en el MISMO libro origen (igual que Cajas Chicas)
    Set wb = wsSrc.parent
    On Error Resume Next
    Application.DisplayAlerts = False
    wb.Sheets("ValoresTransf").Delete
    Application.DisplayAlerts = True
    On Error GoTo 0

    Set wsOut = wb.Sheets.Add
    wsOut.name = "ValoresTransf"
    wsOut.Range("A1:D1").Value2 = Array("Rubro Auxiliar", "Descripci" & ChrW$(243) & "n", "Asignado", "Afectado")

    If dict.count > 0 Then
        Dim i As Long, keys As Variant, out
        keys = dict.keys
        ReDim out(1 To dict.count, 1 To 4)
        For i = 0 To dict.count - 1
            vals = dict(keys(i))
            out(i + 1, 1) = vals(0)
            out(i + 1, 2) = vals(1)
            out(i + 1, 3) = vals(2)
            out(i + 1, 4) = vals(3)
        Next i
        wsOut.Range("A2").Resize(dict.count, 4).Value2 = out
    End If

    Set CrearValoresTransf_SinPivot = wsOut
End Function

'-----------------------------------------
' PASO 2  Crear libro de reporte Transferencias
'-----------------------------------------
Private Sub Paso2_CrearReporte_Transf(wsValores As Worksheet, _
                                      ByRef wsRep As Worksheet, _
                                      ByRef firstRow As Long, _
                                      ByRef lastRow As Long, _
                                      ByVal wb As Workbook)

    If wsValores Is Nothing Then Exit Sub

    Dim filaTot As Long

    ' Usar el workbook ya creado en PASO 1
    Set wsRep = wb.Sheets(1)
    wsRep.name = "Transferencias"

    On Error Resume Next
    FormatearHojaLog Nothing
    On Error GoTo 0

    ' Encabezados
    Dim headers
    headers = Array( _
        "Rubro Auxiliar", _
        "Descripci" & ChrW$(243) & "n", _
        "Asignado", _
        "Ene", "Feb", "Mar", "Abr", "May", "Jun", "Jul", "Ago", "Set", "Oct", "Nov", "Dic", _
        "Acumulado", _
        "Afectado", _
        "Comprometido", _
        "Comp. no liq.", _
        "Cred Disp", _
        "Saldo", _
        "% Ejec" _
    )
    Dim i As Long
    For i = LBound(headers) To UBound(headers)
        wsRep.Cells(2, i + 1).Value2 = headers(i)
    Next i

    ' --- Ttulo de fecha SOLO en A1:B1 combinadas ---
    With wsRep.Range("A1:C1")
    .Merge
    .Value2 = "Fecha de reporte: (se definir en PASO 3/5)"
    .HorizontalAlignment = xlLeft
    .VerticalAlignment = xlCenter
    .Font.Size = 11           ' pedido: tamao 11
    End With

    ' nfasis solo en la etiqueta "Fecha de reporte: "
    On Error Resume Next
    wsRep.Range("A1").Characters(1, 18).Font.Bold = True
    On Error GoTo 0

    ' === Ttulo de fecha: SOLO A y B combinadas ===
       With wsRep.Range(wsRep.Cells(2, 1), wsRep.Cells(2, UBound(headers) + 1))
        .Font.Bold = True
        .Font.Size = 11
        .Interior.Color = RGB(184, 204, 228)
        .Borders.Weight = xlThin
    End With
    wsRep.Range(wsRep.Cells(2, 4), wsRep.Cells(2, 15)).HorizontalAlignment = xlCenter

    ' === EJECUCIONES arriba de meses + Acumulado (C4..P16) ===
    With wsRep.Range(wsRep.Cells(1, 4), wsRep.Cells(1, 16))  ' D..P (4..16)
        .Merge
        .Value2 = "EJECUCIONES"
        .Font.Bold = True
        .Font.Size = 11
        .Interior.Color = RGB(200, 200, 200)
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
        .Borders.Weight = xlThin
    End With

    ' --- Centrar encabezados de los meses (fila 2, D..O) ---
    wsRep.Range(wsRep.Cells(2, 4), wsRep.Cells(2, 15)).HorizontalAlignment = xlCenter

    firstRow = 3

    ' Mapear columnas en wsValores
    Dim h As Object: Set h = HeaderMapCached(wsValores, 1)
    Dim cAux As Long, cDesc As Long, cAsig As Long, cAfec As Long

    cAux = FirstHdr(h, Array("RUBRO AUXILIAR", "Rubro Auxiliar", "R. Aux", "R. Auxiliar"))
    cDesc = FirstHdr(h, Array("DESCRIPCIN", "Descripcin", "DESCRIPCION", "Descripcion"))
    cAsig = FirstHdr(h, Array("ASIGNADO", "Asignado"))
    cAfec = hdr(h, "Afectado")

    ' Como la hoja ValoresTransf la creamos nosotros (A:Rubro Auxiliar, B:Descripcin, C:Asignado),
    ' si por alguna razn no encontr descripcin por encabezado, forzamos a columna 2.
    If cDesc = 0 Then cDesc = 2

    If cAux * cAsig = 0 Then
        MsgBox "Transferencias: 'ValoresTransf' sin columnas clave (Rubro Auxiliar/Asignado).", vbCritical
        Exit Sub
    End If

    Dim lastV As Long: lastV = wsValores.Cells(wsValores.Rows.count, cAux).End(xlUp).row
    Dim n As Long: n = lastV - 1
    If n <= 0 Then
        lastRow = firstRow - 1
        Exit Sub
    End If

    Dim aAux, aDesc, aAsig, aAfec, out
    aAux = wsValores.Range(wsValores.Cells(2, cAux), wsValores.Cells(lastV, cAux)).Value2
    If cDesc > 0 Then aDesc = wsValores.Range(wsValores.Cells(2, cDesc), wsValores.Cells(lastV, cDesc)).Value2
    aAsig = wsValores.Range(wsValores.Cells(2, cAsig), wsValores.Cells(lastV, cAsig)).Value2
    If cAfec > 0 Then aAfec = wsValores.Range(wsValores.Cells(2, cAfec), wsValores.Cells(lastV, cAfec)).Value2

    ReDim out(1 To n, 1 To UBound(headers) + 1)
    Dim r As Long, vAfec As Double
    For r = 1 To n
        out(r, 1) = Digitos6(aAux(r, 1))         ' Rubro Aux (6 dgitos)
        If cDesc > 0 Then out(r, 2) = aDesc(r, 1)
        out(r, 3) = CDblFast(aAsig(r, 1))
        vAfec = 0
        If cAfec > 0 Then
            If IsNumeric(aAfec(r, 1)) Then vAfec = CDblFast(aAfec(r, 1))
        End If
        out(r, 17) = vAfec
    Next r

    wsRep.Cells(firstRow, 1).Resize(n, UBound(headers) + 1).Value2 = out
    lastRow = firstRow + n - 1
    
    ' --- Datos: filas 3..lastRow en tamao 10 ---
    If lastRow >= firstRow Then
        With wsRep.Range(wsRep.Cells(firstRow, 1), wsRep.Cells(lastRow, 22))
            .Font.name = "Calibri"
            .Font.Size = 10
        End With
    End If

    ' === Fila de totales ===
    filaTot = lastRow + 1
    wsRep.Cells(filaTot, 2).Value2 = "TOTAL"

    With wsRep
        .Range(.Cells(firstRow, 3), .Cells(lastRow, 3)).NumberFormat = "#,##0"
        .Range(.Cells(firstRow, 4), .Cells(lastRow, 21)).NumberFormat = "#,##0"
        .Range(.Cells(firstRow, 22), .Cells(lastRow, 22)).NumberFormat = "0.00%"

        ' Zebra: HASTA %Ejec (col 22)  no una ms
        AplicarZebra wsRep, firstRow, lastRow, 22

        .Range(.Cells(2, 1), .Cells(lastRow, 22)).Columns.AutoFit
    End With

    Dim c As Long
    ' Sumar numéricos excepto % (Cols 3..21)
    For c = 3 To 21
        wsRep.Cells(filaTot, c).formula = "=SUM(" & wsRep.Cells(firstRow, c).Address(False, False) & ":" & wsRep.Cells(lastRow, c).Address(False, False) & ")"
    Next c
    ' %Ejec = Total Acum / Total Asignado
    wsRep.Cells(filaTot, 22).formulaR1C1 = "=IFERROR(RC[-6]/RC[-19],0)"
    wsRep.Cells(filaTot, 22).NumberFormat = "0.00%"
    
    ' --- Tamao de fuente de la fila de totales ---
    With wsRep.Rows(filaTot)
        .Font.Bold = True
        .Font.Size = 10
    End With

    On Error Resume Next
    wsRep.names("FilaTotales").Delete
    On Error GoTo 0
    wsRep.names.Add name:="FilaTotales", RefersTo:=wsRep.Cells(filaTot, 1)

    With wsRep
    Dim hayDatos As Boolean: hayDatos = (lastRow >= firstRow)
    If hayDatos Then
        ' Bordes completos (encabezado + bloque de datos)
        With .Range(.Cells(2, 1), .Cells(lastRow, 22)).Borders
            .item(xlEdgeLeft).Weight = xlThin
            .item(xlEdgeTop).Weight = xlThin
            .item(xlEdgeBottom).Weight = xlThin
            .item(xlEdgeRight).Weight = xlThin
            .item(xlInsideVertical).Weight = xlThin
            .item(xlInsideHorizontal).Weight = xlThin
        End With

        ' Fila de totales en negrita
       .Rows(filaTot).Font.Bold = True

        ' Inmovilizar encabezado en Fila 2 (NO la fila 1)
        On Error Resume Next
        wsRep.Activate
        wsRep.Range("A3").Select   ' Congela arriba de la fila 3 => queda inmovilizada la Fila 2
        With wsRep.parent.Windows(1)
            .FreezePanes = False
            .SplitRow = 0: .SplitColumn = 0
            .FreezePanes = True
        End With
        On Error GoTo 0
    End If
    End With

    wsValores.parent.Close saveChanges:=False
End Sub

'-----------------------------------------
' PASO 3  Ejecuciones por mes (Rubro Auxiliar)
'-----------------------------------------
Private Sub ProcesarEjecucionesPorMes_SinPivot_Transf( _
    ByVal wsRep As Worksheet, _
    ByVal firstRow As Long, _
    ByVal lastRow As Long, _
    ByRef fechaReporte As Date, _
    Optional ByVal rowByKey As Object = Nothing)

    If wsRep Is Nothing Or lastRow < firstRow Then Exit Sub

    Dim carpeta As String, ultPath As String
    carpeta = PathEjecuciones()
    ultPath = UltimoExcelPorCreacion(carpeta, 15#)  ' timeout 15 segundos

    If Len(ultPath) = 0 Then Exit Sub

    fechaReporte = FileCreationDate(ultPath)

    Dim wb As Workbook, ws As Worksheet, rng As Range, h As Object
    Set wb = AbrirLigero(ultPath, True)
    Set ws = wb.Sheets(1)

    If Not gTieneDecisionInactivas Then
        gProcesarInactivas = PreguntarInactivas()
        gTieneDecisionInactivas = True
    End If
    Dim inact As VbMsgBoxResult: inact = gProcesarInactivas

    Set rng = RangoDatosTight(ws, 1, 1)
    If rng Is Nothing Then wb.Close False: Exit Sub

    Set h = HeaderMapCached(ws, 1)

    Dim cPG As Long, cSpg As Long, cAux As Long, cFecha As Long, cImp As Long, cEstado As Long
    ' COINCIDENCIAS EXACTAS SEGN TUS ARCHIVOS + fallbacks
    cPG = FirstHdr(h, Array("PG Código numérico", "PG CODIGO NUMERICO", "PG CÓDIGO NUMÉRICO", PF_PG_NUM, PF_PG))
    cSpg = FirstHdr(h, Array("Spg Código numérico", "SPG CODIGO NUMERICO", "SPG CÓDIGO NUMÉRICO", PF_SPG_NUM, PF_SPG))
    cAux = FirstHdr(h, Array("R. Aux Código numérico", "R. AUX CODIGO NUMERICO", "R. AUX CÓDIGO NUMÉRICO", "RUBRO AUX", "RUBRO AUXILIAR", "R. AUX"))
    cFecha = FirstHdr(h, Array("Fecha valor", "FECHA VALOR", "FECHA DE VALOR", "FECHA"))
    cImp = FirstHdr(h, Array("Importe moneda nacional", "IMPORTE MONEDA NACIONAL", "IMPORTE", "MONTO"))
    cEstado = FirstHdr(h, Array("Estado", "ESTADO"))

    If cPG * cSpg * cAux * cFecha * cImp = 0 Then
        wb.Close False
        Exit Sub
    End If
    Integridad_MarcarFuente "Ejecuciones"

    ' ndices relativos (usa los nombres que ya referencia tu loop)
    Dim rPG As Long, rSPG As Long, raux As Long, rF As Long, rI As Long
    Dim rEst As Long, rRub As Long
    rPG = cPG - rng.Column + 1
    rSPG = cSpg - rng.Column + 1
    raux = cAux - rng.Column + 1
    rF = cFecha - rng.Column + 1
    rI = cImp - rng.Column + 1
    If cEstado > 0 Then rEst = cEstado - rng.Column + 1

    Dim n As Long: n = rng.Rows.count
    If n < 2 Then wb.Close False: Exit Sub

    ' Cargar columnas necesarias en arrays (usa A_* que ya usa tu loop)
    Dim A_PG As Variant, A_SPG As Variant, A_Aux As Variant, A_F As Variant, A_I As Variant, A_E As Variant
    A_PG = rng.Columns(rPG).Value2
    A_SPG = rng.Columns(rSPG).Value2
    A_Aux = rng.Columns(raux).Value2
    A_F = rng.Columns(rF).Value2
    A_I = rng.Columns(rI).Value2
    If rEst > 0 Then A_E = rng.Columns(rEst).Value2

    Dim map As Object
    If rowByKey Is Nothing Then
        Set map = BuildRowByKey(wsRep, firstRow, lastRow, 1)
    Else
        Set map = rowByKey
    End If

    Dim out() As Double
    ReDim out(1 To (lastRow - firstRow + 1), 1 To 12)

    Dim r As Long, k As String, mm As Long, rr As Long, ok As Boolean
    Dim importe As Double, impError As Boolean
    For r = 2 To n
        If CLngFast(A_PG(r, 1)) = K_PG And IsSPG_Transfer(A_SPG(r, 1)) Then
            ok = True
            If rEst > 0 Then ok = (inact = vbYes) Or EstadoEsActivaNorm(A_E(r, 1))
            If ok Then
                k = Digitos6(A_Aux(r, 1))
                mm = TryGetMonth(A_F(r, 1))
                If mm >= 1 And mm <= 12 Then
                    If Len(k) > 0 And map.Exists(k) Then
                        rr = map(k)
                        If Integridad_RegistrarFuenteSegura(wsRep.name, "Ejecuciones", _
                            Integridad_MesHeader(mm), A_I(r, 1), True, k, _
                            "Transferencias/Ejecuciones fila " & CStr(rng.row + r - 1)) Then _
                            out(rr, mm) = out(rr, mm) + CDblFast(A_I(r, 1))
                    Else
                        Integridad_RegistrarFuenteSegura wsRep.name, "Ejecuciones", _
                            Integridad_MesHeader(mm), A_I(r, 1), False, _
                            IIf(Len(k) = 0, "CLAVE_VACIA", k), _
                            "Transferencias/Ejecuciones fila " & CStr(rng.row + r - 1)
                    End If
                Else
                    Integridad_RegistrarProblema "Transferencias/Ejecuciones fila " & _
                        CStr(rng.row + r - 1) & ": fecha invalida."
                End If
            End If
        End If
    Next r

    wsRep.Range(wsRep.Cells(firstRow, 4), wsRep.Cells(lastRow, 15)).Value2 = out
    With wsRep.Range("A1:B1")
    .Merge
    .Value2 = "Fecha de reporte: " & Format(fechaReporte, "dd/mm/yyyy")
    .HorizontalAlignment = xlLeft
    .VerticalAlignment = xlCenter
    .Font.Size = 11              ' << asegurar 11
    .Font.Bold = True            ' negrita slo en la etiqueta si prefers: Characters(1,18).Font.Bold=True
    End With

    On Error Resume Next
    wsRep.Range("A1").Characters(1, 18).Font.Bold = True
    On Error GoTo 0

    With wsRep.Cells(1, 1)
    On Error Resume Next
    .Characters(1, 18).Font.Bold = True     ' "Fecha de reporte: " son 18 caracteres
    On Error GoTo 0
    End With

    wb.Close False
End Sub

'-----------------------------------------
' PASO 4  Compromisos (acumulado por Rubro Aux)
'-----------------------------------------
Private Sub ProcesarCompromisosAcumulado_SinPivot_Transf( _
    ByVal wsRep As Worksheet, _
    ByVal firstRow As Long, _
    ByVal lastRow As Long, _
    ByRef fechaComp As Date, _
    Optional ByVal rowByKey As Object = Nothing, _
    Optional ByRef compromisosOut As Variant)

    If wsRep Is Nothing Or lastRow < firstRow Then Exit Sub

    Dim carpeta As String, ultPath As String
    carpeta = PathCompromisos()
    ultPath = UltimoExcelPorCreacion(carpeta, 15#)  ' timeout 15 segundos

    If Len(ultPath) = 0 Then Exit Sub

    fechaComp = FileDateTime(ultPath)

    Dim wb As Workbook, ws As Worksheet, rng As Range, h As Object
    Set wb = AbrirLigero(ultPath, True)
    Set ws = wb.Sheets(1)

    If Not gTieneDecisionInactivas Then
        gProcesarInactivas = PreguntarInactivas()
        gTieneDecisionInactivas = True
    End If
    Dim inact As VbMsgBoxResult: inact = gProcesarInactivas

    Set rng = RangoDatosTight(ws, 1, 1)
    If rng Is Nothing Then wb.Close False: Exit Sub
    Set h = HeaderMapCached(ws, 1)

    Dim cPG As Long, cSpg As Long, cAux As Long, cImp As Long, cEstado As Long

    ' COINCIDENCIAS EXACTAS SEGN TU ARCHIVO + variantes previas como fallback
    cPG = FirstHdr(h, Array("PG Código numérico", "PG CODIGO NUMERICO", "PG CÓDIGO NUMÉRICO", PF_PG_NUM, PF_PG))
    cSpg = FirstHdr(h, Array("Spg Código numérico", "SPG CODIGO NUMERICO", "SPG CÓDIGO NUMÉRICO", PF_SPG_NUM, PF_SPG))
    cAux = FirstHdr(h, Array("R. Aux Código numérico", "R. AUX CODIGO NUMERICO", "R. AUX CÓDIGO NUMÉRICO", "RUBRO AUX", "RUBRO AUXILIAR", "R. AUX"))
    cImp = FirstHdr(h, Array("Importe moneda nacional", "IMPORTE MONEDA NACIONAL", "IMPORTE", "MONTO"))
    cEstado = FirstHdr(h, Array("Estado", "ESTADO"))

    If cPG * cSpg * cAux * cImp = 0 Then wb.Close False: Exit Sub
    Integridad_MarcarFuente "Compromisos"

    Dim rPG As Long, rSPG As Long, raux As Long, rI As Long, rE As Long
    rPG = cPG - rng.Column + 1
    rSPG = cSpg - rng.Column + 1
    raux = cAux - rng.Column + 1
    rI = cImp - rng.Column + 1
    If cEstado > 0 Then rE = cEstado - rng.Column + 1

    Dim n As Long: n = rng.Rows.count
    If n < 2 Then wb.Close False: Exit Sub

    Dim A_PG, A_SPG, A_Aux, A_I, A_E
    A_PG = rng.Columns(rPG).Value2
    A_SPG = rng.Columns(rSPG).Value2
    A_Aux = rng.Columns(raux).Value2
    A_I = rng.Columns(rI).Value2
    If rE > 0 Then A_E = rng.Columns(rE).Value2

    Dim map As Object
    If rowByKey Is Nothing Then
        Set map = BuildRowByKey(wsRep, firstRow, lastRow, 1)
    Else
        Set map = rowByKey
    End If

    Dim out() As Double
    ReDim out(1 To (lastRow - firstRow + 1), 1 To 1)

    Dim r As Long, k As String, rr As Long, ok As Boolean
    For r = 2 To n
        If CLngFast(A_PG(r, 1)) = K_PG And IsSPG_Transfer(A_SPG(r, 1)) Then
            ok = True
            If rE > 0 Then ok = (inact = vbYes) Or EstadoEsActivaNorm(A_E(r, 1))
            If ok Then
                k = Digitos6(A_Aux(r, 1))
                If Len(k) > 0 And map.Exists(k) Then
                    rr = map(k)
                    If Integridad_RegistrarFuenteSegura(wsRep.name, "Compromisos", _
                        "Comprometido", A_I(r, 1), True, k, _
                        "Transferencias/Compromisos fila " & CStr(rng.row + r - 1)) Then _
                        out(rr, 1) = out(rr, 1) + CDblFast(A_I(r, 1))
                Else
                    Integridad_RegistrarFuenteSegura wsRep.name, "Compromisos", _
                        "Comprometido", A_I(r, 1), False, _
                        IIf(Len(k) = 0, "CLAVE_VACIA", k), _
                        "Transferencias/Compromisos fila " & CStr(rng.row + r - 1)
                End If
            End If
        End If
    Next r

    ' Volcar Comprometido (col 18)
    compromisosOut = out

    wb.Close False
End Sub

'-----------------------------------------
' PASO 5  Derivados, totales y guardado
'-----------------------------------------
Private Sub Paso5_FinYGuardar_Transf( _
    ByVal wsRep As Worksheet, _
    ByVal firstRow As Long, _
    ByVal lastRow As Long, _
    ByVal fechaReporte As Date, _
    Optional ByVal compromisos As Variant)

    If wsRep Is Nothing Or lastRow < firstRow Then Exit Sub

    ' Derivados por fila
    Dim n As Long: n = lastRow - firstRow + 1
    Dim arrMes, arrAsig, arrAfec, arrComp
    Dim i As Long, j As Long
    Dim arrAcum(), arrCompOut(), arrCompNoLiq(), arrCredDisp(), arrSaldo(), arrPEjec()

    arrMes = wsRep.Range(wsRep.Cells(firstRow, 4), wsRep.Cells(lastRow, 15)).Value2
    arrAsig = wsRep.Range(wsRep.Cells(firstRow, 3), wsRep.Cells(lastRow, 3)).Value2
    arrAfec = wsRep.Range(wsRep.Cells(firstRow, 17), wsRep.Cells(lastRow, 17)).Value2
    If IsArray(compromisos) Then
        arrComp = compromisos
    Else
        ReDim arrComp(1 To n, 1 To 1)
    End If

    ReDim arrAcum(1 To n, 1 To 1)
    ReDim arrCompOut(1 To n, 1 To 1)
    ReDim arrCompNoLiq(1 To n, 1 To 1)
    ReDim arrCredDisp(1 To n, 1 To 1)
    ReDim arrSaldo(1 To n, 1 To 1)
    ReDim arrPEjec(1 To n, 1 To 1)

    Dim s As Double, a As Double, f As Double, c As Double
    For i = 1 To n
        s = 0
        For j = 1 To 12
            If IsNumeric(arrMes(i, j)) Then s = s + CDbl(arrMes(i, j))
        Next j
        arrAcum(i, 1) = s
        a = 0: If IsNumeric(arrAsig(i, 1)) Then a = CDbl(arrAsig(i, 1))
        f = 0: If IsNumeric(arrAfec(i, 1)) Then f = CDbl(arrAfec(i, 1))
        c = 0
        If IsArray(arrComp) Then
            If i >= LBound(arrComp, 1) And i <= UBound(arrComp, 1) Then
                If IsNumeric(arrComp(i, 1)) Then c = CDbl(arrComp(i, 1))
            End If
        End If

        arrCompOut(i, 1) = c
        arrCompNoLiq(i, 1) = c - s
        arrCredDisp(i, 1) = a - f - c
        arrSaldo(i, 1) = a - s
        If a <> 0 Then
            arrPEjec(i, 1) = s / a
        Else
            arrPEjec(i, 1) = 0
        End If
    Next i

    wsRep.Range(wsRep.Cells(firstRow, 16), wsRep.Cells(lastRow, 16)).Value2 = arrAcum
    wsRep.Range(wsRep.Cells(firstRow, 18), wsRep.Cells(lastRow, 18)).Value2 = arrCompOut
    wsRep.Range(wsRep.Cells(firstRow, 19), wsRep.Cells(lastRow, 19)).Value2 = arrCompNoLiq
    wsRep.Range(wsRep.Cells(firstRow, 20), wsRep.Cells(lastRow, 20)).Value2 = arrCredDisp
    wsRep.Range(wsRep.Cells(firstRow, 21), wsRep.Cells(lastRow, 21)).Value2 = arrSaldo
    wsRep.Range(wsRep.Cells(firstRow, 22), wsRep.Cells(lastRow, 22)).Value2 = arrPEjec

    ' Formatos
    With wsRep
        .Range(.Cells(firstRow, 16), .Cells(lastRow, 21)).NumberFormat = "#,##0"
        .Range(.Cells(firstRow, 22), .Cells(lastRow, 22)).NumberFormat = "0.00%"
    End With

    ' Ordenar por Rubro Auxiliar
    With wsRep
        .Range(.Cells(firstRow, 1), .Cells(lastRow, 22)).Sort _
            key1:=.Cells(firstRow, 1), Order1:=xlAscending, header:=xlNo
    End With

    ' Recalcular la fila TOTAL (deja % como razn sobre Asignado total)
    RecalcularFilaTotales wsRep

    ' Fecha en ttulo
    wsRep.Cells(1, 1).Value2 = "Fecha de reporte: " & Format(fechaReporte, "dd/mm/yyyy")
    wsRep.Range("A1:C1").Font.Size = 11

    ' === Cuadro % Lineal / Real y coloreo (igual a Cajas Chicas, alineado al %Ejec) ===
    Call AgregarCuadroResumenEjecucion_Transf(wsRep, firstRow, lastRow, fechaReporte)

    With wsRep.Range("A1:B1")
    .Merge
    .Value2 = "Fecha de reporte: " & Format(fechaReporte, "dd/mm/yyyy")
    End With
    On Error Resume Next
    wsRep.Range("A1").Characters(1, 18).Font.Bold = True
    On Error GoTo 0

    ' Antes de guardar Transferencias, dejar activa la hoja del reporte
    On Error Resume Next
    wsRep.Activate
    wsRep.parent.Windows(1).ScrollRow = 1
    wsRep.parent.Windows(1).ScrollColumn = 1
    On Error GoTo 0

    ' Guardado
    GuardarReporteTransferencias wsRep, fechaReporte
End Sub

Private Sub AgregarCuadroResumenEjecucion_Transf( _
    wsRep As Worksheet, _
    ByVal firstRow As Long, _
    ByVal lastRow As Long, _
    ByVal fechaReporte As Date)

    If wsRep Is Nothing Then Exit Sub
    If lastRow < firstRow Then Exit Sub

    Dim anio As Long, inicioAnio As Date, inicioSig As Date
    Dim diasTot As Long, diasTrans As Long, pctLineal As Double
    anio = Year(fechaReporte)
    inicioAnio = DateSerial(anio, 1, 1)
    inicioSig = DateSerial(anio + 1, 1, 1)
    diasTot = inicioSig - inicioAnio
    diasTrans = DateDiff("d", inicioAnio, fechaReporte) + 1
    If diasTot <= 0 Then Exit Sub
    pctLineal = diasTrans / diasTot

    Dim filaTot As Long: filaTot = wsRep.names("FilaTotales").RefersToRange.row
    Dim hRep As Object: Set hRep = HeaderMapCached(wsRep, 2)
    Dim colPct As Long
    colPct = BuscarColumnaPorcentaje(hRep, "% Ejec", "% Ejecutado", "%Ejec", " % Ejec", "%EJEC%")
    If colPct < 1 Then
        MsgBox "No se encontró la columna de '% Ejec' en el reporte de Transferencias. " & _
               "No se pudo generar el cuadro de ejecución ni aplicar el resaltado.", vbExclamation
        Exit Sub
    End If
    Dim r0 As Long: r0 = filaTot + 2
    Dim c0 As Long: c0 = Application.Max(1, colPct - 2) ' alinear el cuadro con la col de %Ejec
    Dim colValores As Long: colValores = colPct

    With wsRep
        .Range(.Cells(r0 + 0, c0), .Cells(r0 + 0, c0 + 1)).Merge
        .Range(.Cells(r0 + 1, c0), .Cells(r0 + 1, c0 + 1)).Merge
        .Range(.Cells(r0 + 2, c0), .Cells(r0 + 2, c0 + 1)).Merge

        .Cells(r0 + 0, c0).Value2 = "Ejec. lineal"
        .Cells(r0 + 1, c0).Value2 = "Ejec. real"
        .Cells(r0 + 2, c0).Value2 = "Diferencia"

        .Cells(r0 + 0, colValores).Value2 = pctLineal
        .Cells(r0 + 1, colValores).formula = "=" & .Cells(filaTot, colPct).Address(False, False) ' %Ejec total
        .Cells(r0 + 2, colValores).formula = "=" & .Cells(r0 + 0, colValores).Address(False, False) & "-" & .Cells(r0 + 1, colValores).Address(False, False)

        .Range(.Cells(r0, colValores), .Cells(r0 + 2, colValores)).NumberFormat = "0.00%"

        With .Range(.Cells(r0, c0), .Cells(r0 + 2, c0 + 2))
            .Font.name = "Calibri": .Font.Size = 10
            .Borders(xlEdgeLeft).Weight = xlThin
            .Borders(xlEdgeTop).Weight = xlThin
            .Borders(xlEdgeBottom).Weight = xlThin
            .Borders(xlEdgeRight).Weight = xlThin
            .Borders(xlInsideVertical).Weight = xlThin
            .Borders(xlInsideHorizontal).Weight = xlThin
        End With
        .Range(.Cells(r0, c0), .Cells(r0 + 2, c0 + 1)).Interior.Color = RGB(230, 230, 230)

        ' Pintar % que superan la lnea: columna %Ejec
        Dim rngE As Range, celLinea As Range
        Set celLinea = .Cells(r0, colValores)
        Set rngE = .Range(.Cells(firstRow, colPct), .Cells(lastRow, colPct))
        AplicarResaltadoSobreLinea rngE, celLinea
    End With
End Sub

Private Sub GuardarReporteTransferencias(wsRep As Worksheet, ByVal fechaReporte As Date)
    If wsRep Is Nothing Then Exit Sub
    Dim t0 As Double: t0 = Timer

    Dim wb As Workbook: Set wb = wsRep.parent
    Dim base As String: base = PathReportesGenerados()
    Dim rutaMes As String: rutaMes = base & Format(fechaReporte, "mm-yyyy") & "\"
    EnsureFolder base
    EnsureFolder rutaMes

    ' Ajustes finales
    AutoFitTransferencias wsRep
    With wsRep
        .Range(.Cells(3, 22), .Cells(.Cells(.Rows.count, 1).End(xlUp).row, 22)).NumberFormat = "0.00%"
    End With
    Dim wsLog As Worksheet
    On Error Resume Next
    Set wsLog = wb.Sheets("Log")
    On Error GoTo 0
    If Not wsLog Is Nothing Then FormatearHojaLog wsLog

    ' 1) Poner "Transferencias" primero y activa
    On Error Resume Next
    If wsRep.Index <> 1 Then wsRep.Move Before:=wb.Sheets(1)
    On Error GoTo 0
    wsRep.Activate

    ' 2) Congelar arriba de la fila 3 (deja inmovilizada la fila 2)
    On Error Resume Next
    With wsRep.parent.Windows(1)
        .FreezePanes = False
        .SplitRow = 0: .SplitColumn = 0
    End With
    wsRep.Range("A3").Select
    With wsRep.parent.Windows(1)
        .FreezePanes = True
    End With
    On Error GoTo 0

    Dim nombre As String
    nombre = NombreArchivoReporteSeguimiento("Reporte_Transferencias", fechaReporte, ".xlsx")

    Application.DisplayAlerts = False
    SaveReportWorkbook wb, rutaMes & nombre, "Transferencias", "Transferencias"
    Application.DisplayAlerts = True

    LogAdd "GUARDAR", "Transferencias", rutaMes & nombre & " | Tiempo=" & DuracionTexto(Timer - t0)

        On Error Resume Next
    wsRep.Activate
    On Error GoTo 0

    wb.Close saveChanges:=False
    Set gLogBook = Nothing
End Sub

'========================================================
' REPORTE DE RECURSOS (PG=2)
' - Agrupa por Rubro Auxiliar (muestra código + descripcin)
' - Usa recaudaciones en lugar de ejecuciones
' - No incorpora compromisos ni cuadro resumen
' - Saldos = Asignado - Recaudado
' - %Recaudado sobre Asignado
'========================================================
Public Sub GenerarReporteRecursos()
    Dim prevCalc As XlCalculation, prevScr As Boolean, prevEv As Boolean
    Dim prevStatusBar As Variant
    Dim wsValores As Worksheet
    Dim wsReporte As Worksheet
    Dim filaInicio As Long, filaUlt As Long
    Dim fechaRecaud As Date
    Dim t0 As Double: t0 = Timer

    InitReportContext True
    Integridad_IniciarReporte "Recursos"

    mRecursosUltCarpeta = ""
    mRecursosUltArchivo = ""
    mRecursosUltMotivo = ""

    prevCalc = Application.Calculation
    prevScr = Application.ScreenUpdating
    prevEv = Application.EnableEvents
    prevStatusBar = Application.StatusBar

    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual

    Set gLogBook = Nothing
    LogInitLegacy
    LogAdd "INICIO", "GenerarReporteRecursos"

    On Error GoTo EH

    ClearHeaderMapCache

    If Not gSilent Then gTieneDecisionInactivas = False
    If gSilent Then
        gProcesarInactivas = gDefaultInactivas
        gTieneDecisionInactivas = True
    End If

    LogPasoStart "PASO 0", "Inicio | Usuario=" & Environ$("Username")
    LogPasoEnd "PASO 0", "OK"

    LogPasoStart "PASO 1", "Valores base | Usuario=" & Environ$("Username")
    Paso1_PrepararDatosBase_Recursos wsValores
    If wsValores Is Nothing Then
        LogPasoEnd "PASO 1", "SIN DATOS"
        Dim wbDiag As Workbook
        Dim wsDiag As Worksheet
        Dim diagFirst As Long
        Set wbDiag = Application.Workbooks.Add(xlWBATWorksheet)
        MigrarLogAlReporte wbDiag
        Set wsDiag = wbDiag.Sheets(1)
        wsDiag.name = "Recursos"
        diagFirst = 3
        LogPasoStart "PASO 4", "Derivados + Guardar (Diagnstico)"
        PasoFinal_FinYGuardar_Recursos wsDiag, diagFirst, diagFirst - 1, Date
        LogPasoEnd "PASO 4", "DIAG"
        GoTo FIN
    End If
    LogPasoEnd "PASO 1", "OK"

    Dim wbRep As Workbook
    Set wbRep = Application.Workbooks.Add(xlWBATWorksheet)
    MigrarLogAlReporte wbRep
    On Error Resume Next
    FormatearHojaLog Nothing
    On Error GoTo 0

    LogPasoStart "PASO 2", "Crear reporte"
    Paso2_CrearReporte_Recursos wsValores, wsReporte, filaInicio, filaUlt, wbRep
    If wsReporte Is Nothing Then GoTo FIN
    LogPasoEnd "PASO 2", "Filas=" & (filaUlt - filaInicio + 1)

    LogPasoStart "PASO 3", "Recaudaciones"
    Dim rowByKey As Object
    If filaUlt >= filaInicio Then Set rowByKey = BuildRowByKeyRecursos(wsReporte, filaInicio, filaUlt, 1, 3)
    ProcesarRecaudacionesPorMes_Recursos wsReporte, filaInicio, filaUlt, fechaRecaud, rowByKey
    LogPasoEnd "PASO 3", "Fecha=" & Format(fechaRecaud, "dd/mm/yyyy")
    LogPasoStart "PASO 4", "Derivados + Guardar"
    PasoFinal_FinYGuardar_Recursos wsReporte, filaInicio, filaUlt, fechaRecaud
    LogPasoEnd "PASO 4", "OK"

FIN:
    Application.Calculation = prevCalc
    Application.EnableEvents = prevEv
    Application.ScreenUpdating = prevScr
    On Error Resume Next
    Application.StatusBar = "Reporte Recursos listo en " & Format(Timer - t0, "0.0") & " s."
    DoEvents
    Application.StatusBar = prevStatusBar
    On Error GoTo 0

    LogAdd "FIN", "OK", "Duracin=" & Format(Timer - t0, "0.00") & "s"
    Exit Sub

EH:
    MsgBox "Error en GenerarReporteRecursos (" & Err.Number & "): " & Err.Description, vbExclamation
    LogAdd "ERROR", "GenerarReporteRecursos", "N=" & Err.Number & " - " & Err.Description
    Resume FIN
End Sub

Private Sub Paso1_PrepararDatosBase_Recursos(ByRef wsValores As Worksheet)
    Dim wsSrc As Worksheet
    Dim wbSrc As Workbook
    Set wsValores = Nothing

    Set wsSrc = AbrirUltimoAsignadoRecursos()
    If wsSrc Is Nothing Then Exit Sub
    Set wbSrc = wsSrc.parent
    Set wsValores = CrearValoresRecursos_SinPivot(wsSrc, False)
    If wsValores Is Nothing Then
        On Error Resume Next
        wbSrc.Close False
        On Error GoTo 0
    End If
End Sub

Private Function CrearValoresRecursos_SinPivot(ByVal wsSrc As Worksheet, _
                                              Optional ByVal soloSPGPrestaciones As Boolean = True) As Worksheet
    ' soloSPGPrestaciones = True filtra los registros a los SPG propios de Prestaciones.
    ' Para Recursos se pasa False y se importan todos los rubros auxiliares.
    Dim rng As Range, h As Object, wb As Workbook, wsOut As Worksheet
    Dim cPG As Long, cSpg As Long
    Dim cRubro As Long, cAux As Long
    Dim cDescRubro As Long, cDescAux As Long, cAsig As Long
    Dim r As Long, nRows As Long
    Dim ArrPG As Variant
    Dim ArrSPG As Variant
    Dim ArrRubro As Variant
    Dim ArrAux As Variant
    Dim ArrDescRubro As Variant
    Dim ArrDescAux As Variant
    Dim arrAsig As Variant
    Dim dict As Object, key As String, vals As Variant
    Dim faltan As String

    If wsSrc Is Nothing Then Exit Function
    Set rng = RangoDatosTight(wsSrc, 1, 1)
    If rng Is Nothing Then
        If Not soloSPGPrestaciones Then
            mRecursosUltMotivo = "Asignados sin rango de datos utilizable."
            LogAdd "ERROR", "Asignados Recursos", mRecursosUltMotivo
        End If
        Exit Function
    End If
    Set h = HeaderMapCached(wsSrc, 1)

    cRubro = FirstHdr(h, Array("RUBRO", "RUBRO CDIGO", "RUBRO CODIGO", "RUBRO CDIGO NUMRICO", "RUBRO CODIGO NUMERICO"))
    cAux = FirstHdr(h, Array("R. AUX", "R.AUX", "R.AUX.", "RUBRO AUX", "RUBRO AUXILIAR", "R. AUX CDIGO NUMRICO", "R. AUX CODIGO NUMERICO", "RUBRO AUX CODIGO", "RUBRO AUX CDIGO NUMRICO", "RUBRO AUX CODIGO NUMERICO"))
    cDescRubro = FirstHdr(h, Array("DESCRIPCIN RUBRO", "DESCRIPCION RUBRO"))
    cDescAux = FirstHdr(h, Array( _
        "DESCRIPCIN R.AUX.", "DESCRIPCIN R.AUX", _
        "DESCRIPCION R.AUX.", "DESCRIPCION R.AUX", _
        "DESCRIPCIN RUBRO AUXILIAR", "DESCRIPCION RUBRO AUXILIAR", _
        "DESCRIPCIN R.AUXILIAR", "DESCRIPCION R.AUXILIAR" _
    ))
    cAsig = FirstHdr(h, Array("ASIGNADO", "SUMA DE ASIGNADO", "IMPORTE ASIGNADO", "ASIGNADO MN"))

    If soloSPGPrestaciones Then
        cPG = FirstHdr(h, Array("PG", "PG CDIGO NUMRICO", "PG CODIGO NUMERICO"))
        cSpg = FirstHdr(h, Array("SPG", "Spg", "SPG CDIGO NUMRICO", "SPG CODIGO NUMERICO"))
        If cPG * cSpg = 0 Then
            MsgBox "Prestaciones: faltan columnas PG/SPG en Asignados.", vbCritical
            Exit Function
        End If
    End If

    faltan = ""
    If cRubro * cAux * cAsig = 0 Then
        If cRubro = 0 Then faltan = faltan & "Rubro, "
        If cAux = 0 Then faltan = faltan & "R.Aux, "
        If cAsig = 0 Then faltan = faltan & "Asignado, "
        If Len(faltan) > 0 Then faltan = Left$(faltan, Len(faltan) - 2)
        If Len(faltan) = 0 Then faltan = "Rubro/R.Aux/Asignado"
        If Not soloSPGPrestaciones Then
            mRecursosUltMotivo = "Faltan encabezados clave: " & faltan
            LogAdd "ERROR", "Asignados Recursos", mRecursosUltMotivo
        End If
        MsgBox "Recursos: faltan columnas clave (" & faltan & ").", vbCritical
        Exit Function
    End If

    If cDescRubro = 0 Then LogAdd "WARN", "Asignados Recursos", "Columna 'Descripcin Rubro' no encontrada"
    If cDescAux = 0 Then LogAdd "WARN", "Asignados Recursos", "Columna 'Descripcin R.Aux' no encontrada"
    If Not soloSPGPrestaciones Then Integridad_MarcarFuente "AsignadosRecursos"

    ArrRubro = rng.Columns(cRubro - rng.Column + 1).Value2
    ArrAux = rng.Columns(cAux - rng.Column + 1).Value2
    If cDescRubro > 0 Then ArrDescRubro = rng.Columns(cDescRubro - rng.Column + 1).Value2
    If cDescAux > 0 Then ArrDescAux = rng.Columns(cDescAux - rng.Column + 1).Value2
    arrAsig = rng.Columns(cAsig - rng.Column + 1).Value2
    If soloSPGPrestaciones Then
        ArrPG = rng.Columns(cPG - rng.Column + 1).Value2
        ArrSPG = rng.Columns(cSpg - rng.Column + 1).Value2
    End If

    nRows = rng.Rows.count
    If nRows < 2 Then
        If Not soloSPGPrestaciones Then
            mRecursosUltMotivo = "Asignados sin registros de datos."
            LogAdd "WARN", "Asignados Recursos", mRecursosUltMotivo
        End If
        Exit Function
    End If

    Set dict = CreateObject("Scripting.Dictionary")
    dict.CompareMode = vbTextCompare

    Dim sRubro As String, sAux As String
    Dim sDescRubro As String, sDescAux As String
    Dim asigV As Double, sourceMapped As Boolean

    For r = 2 To nRows
        If soloSPGPrestaciones Then
            If CLngFast(ArrPG(r, 1)) <> K_PG Then GoTo NextRow
            If Not EsSPGPrestaciones(ArrSPG(r, 1)) Then GoTo NextRow
        End If

        key = RecursosKey6(ArrRubro(r, 1), ArrAux(r, 1))
        sourceMapped = (Len(key) > 0)
        If Not soloSPGPrestaciones Then
            If Not Integridad_RegistrarFuenteSegura( _
                INTEGRITY_PRIMARY_SHEET, "AsignadosRecursos", "Asignado", _
                arrAsig(r, 1), sourceMapped, _
                IIf(sourceMapped, key, "CLAVE_VACIA"), _
                "Recursos/Asignados fila " & CStr(rng.row + r - 1)) Then
                GoTo NextRow
            End If
        End If
        If Not sourceMapped Then GoTo NextRow

        sRubro = NormalizarCodigo6(ArrRubro(r, 1))
        sAux = NormalizarCodigo6(ArrAux(r, 1), True)
        sDescRubro = "": If cDescRubro > 0 Then sDescRubro = CStr(ArrDescRubro(r, 1))
        sDescAux = "": If cDescAux > 0 Then sDescAux = CStr(ArrDescAux(r, 1))

        If Not dict.Exists(key) Then dict.Add key, Array(sRubro, sAux, sDescRubro, sDescAux, 0#)
        vals = dict(key)
        asigV = CDblFast(arrAsig(r, 1))
        vals(4) = vals(4) + asigV
        If Len(Trim$(sDescRubro)) > 0 Then vals(2) = sDescRubro
        If Len(Trim$(sDescAux)) > 0 Then vals(3) = sDescAux
        dict(key) = vals
NextRow:
    Next r

    Set wb = wsSrc.parent
    On Error Resume Next
    Application.DisplayAlerts = False
    wb.Sheets("ValoresRecursos").Delete
    Application.DisplayAlerts = True
    On Error GoTo 0

    Set wsOut = wb.Sheets.Add
    wsOut.name = "ValoresRecursos"
    wsOut.Range("A1:E1").Value2 = Array("Rubro", "R.Aux", "Descripcin Rubro", "Descripcin R.Aux.", "Asignado")

    If dict.count > 0 Then
        Dim i As Long, keys As Variant, out
        keys = dict.keys
        ReDim out(1 To dict.count, 1 To 5)
        For i = 0 To dict.count - 1
            vals = dict(keys(i))
            out(i + 1, 1) = vals(0)
            out(i + 1, 2) = vals(1)
            out(i + 1, 3) = vals(2)
            out(i + 1, 4) = vals(3)
            out(i + 1, 5) = CDblFast(vals(4))
        Next i
        wsOut.Range("A2").Resize(dict.count, 5).Value2 = out
    End If

    Set CrearValoresRecursos_SinPivot = wsOut
End Function

Private Sub Paso2_CrearReporte_Recursos(wsValores As Worksheet, _
                                        ByRef wsRep As Worksheet, _
                                        ByRef firstRow As Long, _
                                        ByRef lastRow As Long, _
                                        ByVal wb As Workbook)

    If wsValores Is Nothing Then Exit Sub

    Dim filaTot As Long

    Set wsRep = wb.Sheets(1)
    wsRep.name = "Recursos"

    On Error Resume Next
    FormatearHojaLog Nothing
    On Error GoTo 0

    Dim headers
    headers = Array( _
        "Rubro", _
        "Descripcin Rubro", _
        "R.Aux", _
        "Descripcin R.Aux", _
        "Asignado", _
        "Ene", "Feb", "Mar", "Abr", "May", "Jun", "Jul", "Ago", "Set", "Oct", "Nov", "Dic", _
        "Rec Acumulada", _
        "Saldo", _
        "%Recaudado" _
    )

    Dim i As Long
    For i = LBound(headers) To UBound(headers)
        wsRep.Cells(2, i + 1).Value2 = headers(i)
    Next i

    With wsRep.Range("A1:B1")
        .Merge
        .Value2 = "Fecha de reporte: (se definir en PASO 3/4)"
        .HorizontalAlignment = xlLeft
        .VerticalAlignment = xlCenter
        .Font.Size = 11
    End With

    On Error Resume Next
    wsRep.Range("A1").Characters(1, 18).Font.Bold = True
    On Error GoTo 0

    With wsRep.Range(wsRep.Cells(2, 1), wsRep.Cells(2, UBound(headers) + 1))
        .Font.Bold = True
        .Font.Size = 11
        .Interior.Color = RGB(184, 204, 228)
        .Borders.Weight = xlThin
    End With
    wsRep.Range(wsRep.Cells(2, 6), wsRep.Cells(2, 17)).HorizontalAlignment = xlCenter

    With wsRep.Range(wsRep.Cells(1, 6), wsRep.Cells(1, 17))
        .Merge
        .Value2 = "RECAUDACIONES"
        .Font.Bold = True
        .Font.Size = 11
        .Interior.Color = RGB(200, 200, 200)
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
        .Borders.Weight = xlThin
    End With

    firstRow = 3

    Dim h As Object: Set h = HeaderMapCached(wsValores, 1)
    Dim cRubro As Long, cAux As Long
    Dim cDescRubro As Long, cDescAux As Long, cAsig As Long
    cRubro = FirstHdr(h, Array("RUBRO"))
    cAux = FirstHdr(h, Array("RUBRO AUXILIAR", "R. AUX", "R.AUX", "R.AUX."))
    cDescRubro = FirstHdr(h, Array("DESCRIPCIN RUBRO", "DESCRIPCION RUBRO"))
    cDescAux = FirstHdr(h, Array( _
        "DESCRIPCIN R.AUX", "DESCRIPCIN R.AUX.", _
        "DESCRIPCION R.AUX", "DESCRIPCION R.AUX.", _
        "DESCRIPCIN R.AUXILIAR", "DESCRIPCION R.AUXILIAR", _
        "DESCRIPCIN RUBRO AUXILIAR", "DESCRIPCION RUBRO AUXILIAR" _
    ))
    cAsig = FirstHdr(h, Array("ASIGNADO", "SUMA DE ASIGNADO", "IMPORTE ASIGNADO", "ASIGNADO MN"))

    If cRubro * cAux * cAsig = 0 Then
        MsgBox "Recursos: 'ValoresRecursos' sin columnas clave (Rubro/R.Aux/Asignado).", vbCritical
        Exit Sub
    End If

    Dim lastV As Long: lastV = wsValores.Cells(wsValores.Rows.count, cRubro).End(xlUp).row
    Dim n As Long: n = lastV - 1
    If n <= 0 Then
        If Len(mRecursosUltMotivo) = 0 Then
            mRecursosUltMotivo = "Asignados sin registros consolidados en ValoresRecursos."
            LogAdd "WARN", "Asignados Recursos", mRecursosUltMotivo
        End If
        lastRow = firstRow - 1
        Exit Sub
    End If

    Dim aRubro, aAux, aDescRubroVals, aDescAuxVals, aAsig, out
    aRubro = wsValores.Range(wsValores.Cells(2, cRubro), wsValores.Cells(lastV, cRubro)).Value2
    aAux = wsValores.Range(wsValores.Cells(2, cAux), wsValores.Cells(lastV, cAux)).Value2
    If cDescRubro > 0 Then aDescRubroVals = wsValores.Range(wsValores.Cells(2, cDescRubro), wsValores.Cells(lastV, cDescRubro)).Value2
    If cDescAux > 0 Then aDescAuxVals = wsValores.Range(wsValores.Cells(2, cDescAux), wsValores.Cells(lastV, cDescAux)).Value2
    aAsig = wsValores.Range(wsValores.Cells(2, cAsig), wsValores.Cells(lastV, cAsig)).Value2

    ReDim out(1 To n, 1 To UBound(headers) + 1)
    Dim r As Long
    For r = 1 To n
        out(r, 1) = NormalizarCodigo6(aRubro(r, 1))
        If cDescRubro > 0 Then out(r, 2) = aDescRubroVals(r, 1)
        out(r, 3) = NormalizarCodigo6(aAux(r, 1), True)
        If cDescAux > 0 Then out(r, 4) = aDescAuxVals(r, 1)
        out(r, 5) = CDblFast(aAsig(r, 1))
    Next r

    wsRep.Cells(firstRow, 1).Resize(n, UBound(headers) + 1).Value2 = out
    lastRow = firstRow + n - 1

    If lastRow >= firstRow Then
        With wsRep.Sort
            .SortFields.Clear
            .SortFields.Add key:=wsRep.Range(wsRep.Cells(firstRow, 1), wsRep.Cells(lastRow, 1)), _
                SortOn:=xlSortOnValues, Order:=xlAscending, DataOption:=xlSortNormal
            .SortFields.Add key:=wsRep.Range(wsRep.Cells(firstRow, 3), wsRep.Cells(lastRow, 3)), _
                SortOn:=xlSortOnValues, Order:=xlAscending, DataOption:=xlSortNormal
            .SetRange wsRep.Range(wsRep.Cells(firstRow, 1), wsRep.Cells(lastRow, UBound(headers) + 1))
            .header = xlNo
            .MatchCase = False
            .Orientation = xlTopToBottom
            .SortMethod = xlPinYin
            .Apply
        End With

        With wsRep.Range(wsRep.Cells(firstRow, 1), wsRep.Cells(lastRow, UBound(headers) + 1))
            .Font.name = "Calibri"
            .Font.Size = 10
        End With
    End If

    filaTot = lastRow + 1
    wsRep.Cells(filaTot, 1).Value2 = "TOTAL"

    With wsRep
        .Range(.Cells(firstRow, 5), .Cells(lastRow, 5)).NumberFormat = "#,##0"
        .Range(.Cells(firstRow, 6), .Cells(lastRow, 18)).NumberFormat = "#,##0"
        .Range(.Cells(firstRow, 19), .Cells(lastRow, 19)).NumberFormat = "#,##0"
        .Range(.Cells(firstRow, 20), .Cells(lastRow, 20)).NumberFormat = "0.00%"

        AplicarZebra wsRep, firstRow, lastRow, UBound(headers) + 1

        .Range(.Cells(2, 1), .Cells(lastRow, UBound(headers) + 1)).Columns.AutoFit
    End With

    Dim c As Long
    For c = 5 To 19
        wsRep.Cells(filaTot, c).formula = "=SUM(" & wsRep.Cells(firstRow, c).Address(False, False) & ":" & wsRep.Cells(lastRow, c).Address(False, False) & ")"
    Next c
    wsRep.Cells(filaTot, 20).formulaR1C1 = "=IFERROR(RC[-2]/RC[-15],0)"
    wsRep.Cells(filaTot, 20).NumberFormat = "0.00%"

    With wsRep.Rows(filaTot)
        .Font.Bold = True
        .Font.Size = 10
    End With

    On Error Resume Next
    wsRep.names("FilaTotales").Delete
    On Error GoTo 0
    wsRep.names.Add name:="FilaTotales", RefersTo:=wsRep.Cells(filaTot, 1)

    If lastRow >= firstRow Then
        With wsRep.Range(wsRep.Cells(2, 1), wsRep.Cells(lastRow, UBound(headers) + 1)).Borders
            .item(xlEdgeLeft).Weight = xlThin
            .item(xlEdgeTop).Weight = xlThin
            .item(xlEdgeBottom).Weight = xlThin
            .item(xlEdgeRight).Weight = xlThin
            .item(xlInsideVertical).Weight = xlThin
            .item(xlInsideHorizontal).Weight = xlThin
        End With

        On Error Resume Next
        wsRep.Activate
        wsRep.Range("A3").Select
        With wsRep.parent.Windows(1)
            .FreezePanes = False
            .SplitRow = 0: .SplitColumn = 0
            .FreezePanes = True
        End With
        On Error GoTo 0
    End If

    wsValores.parent.Close saveChanges:=False
End Sub

Private Sub ProcesarRecaudacionesPorMes_Recursos( _
    ByVal wsRep As Worksheet, _
    ByVal firstRow As Long, _
    ByVal lastRow As Long, _
    ByRef fechaReporte As Date, _
    Optional ByVal rowByKey As Object = Nothing, _
    Optional ByVal soloPrestaciones As Boolean = False)

    If wsRep Is Nothing Or lastRow < firstRow Then Exit Sub

    Dim carpeta As String, ultPath As String
    carpeta = PathRecaudaciones()
    LogAdd "Fuentes", "Recaudaciones", carpeta
    ultPath = UltimoExcelPorCreacion(carpeta, 0#)

    If Len(ultPath) = 0 Then
        fechaReporte = Date
        With wsRep.Range("A1:B1")
            .Merge
            .Value2 = "Fecha de reporte: " & Format(fechaReporte, "dd/mm/yyyy")
            .HorizontalAlignment = xlLeft
            .VerticalAlignment = xlCenter
            .Font.Size = 11
        End With
        On Error Resume Next
        wsRep.Range("A1").Characters(1, 18).Font.Bold = True
        On Error GoTo 0
        Exit Sub
    End If

    fechaReporte = FileCreationDate(ultPath)
    LogAdd "RECAUD", "Fuente", ultPath
    LogAdd "RECAUD", "Fecha", Format(fechaReporte, "dd/mm/yyyy")

    Dim wb As Workbook, ws As Worksheet, rng As Range, h As Object
    Set wb = AbrirLigero(ultPath, True)
    Set ws = wb.Sheets(1)

    If Not gTieneDecisionInactivas Then
        gProcesarInactivas = PreguntarInactivas()
        gTieneDecisionInactivas = True
    End If
    Dim inact As VbMsgBoxResult: inact = gProcesarInactivas

    Set rng = RangoDatosTight(ws, 1, 1)
    If rng Is Nothing Then GoTo CERRAR
    Set h = HeaderMapCached(ws, 1)

    Dim cRubro As Long, cAux As Long, cFecha As Long, cImp As Long, cEstado As Long
    Dim cPG As Long, cSpg As Long
    cRubro = FirstHdr(h, Array("RUBRO CDIGO NUMRICO", "RUBRO CODIGO NUMERICO", "RUBRO"))
    cAux = FirstHdr(h, Array("R. AUX CDIGO NUMRICO", "R. AUX CODIGO NUMERICO", "RUBRO AUX", "RUBRO AUXILIAR", "R. AUX"))
    cFecha = FirstHdr(h, Array("FECHA VALOR", "FECHA DE VALOR", "FECHA"))
    cImp = FirstHdr(h, Array("IMPORTE MONEDA NACIONAL", "IMPORTE", "MONTO"))
    cEstado = FirstHdr(h, Array("ESTADO"))

    If soloPrestaciones Then
        cPG = FirstHdr(h, Array("PG CDIGO NUMRICO", "PG CODIGO NUMERICO", "PG"))
        cSpg = FirstHdr(h, Array("SPG CDIGO NUMRICO", "SPG CODIGO NUMERICO", "SPG"))
        If cPG * cSpg = 0 Then GoTo CERRAR
    End If

    If cRubro * cAux * cFecha * cImp = 0 Then GoTo CERRAR
    If Not soloPrestaciones Then Integridad_MarcarFuente "Recaudaciones"

    Dim rRubro As Long, raux As Long, rFecha As Long, rImp As Long, rEst As Long
    Dim rPG As Long, rSPG As Long
    rRubro = cRubro - rng.Column + 1
    raux = cAux - rng.Column + 1
    rFecha = cFecha - rng.Column + 1
    rImp = cImp - rng.Column + 1
    If cEstado > 0 Then rEst = cEstado - rng.Column + 1
    If soloPrestaciones Then
        rPG = cPG - rng.Column + 1
        rSPG = cSpg - rng.Column + 1
    End If

    Dim n As Long: n = rng.Rows.count
    If n < 2 Then GoTo CERRAR

    Dim A_R, A_Aux, A_F, A_I, A_E, A_PG, A_SPG
    A_R = rng.Columns(rRubro).Value2
    A_Aux = rng.Columns(raux).Value2
    A_F = rng.Columns(rFecha).Value2
    A_I = rng.Columns(rImp).Value2
    If rEst > 0 Then A_E = rng.Columns(rEst).Value2
    If soloPrestaciones Then
        A_PG = rng.Columns(rPG).Value2
        A_SPG = rng.Columns(rSPG).Value2
    End If

    Dim map As Object
    If rowByKey Is Nothing Then
        Set map = BuildRowByKeyRecursos(wsRep, firstRow, lastRow, 1, 3)
    Else
        Set map = rowByKey
    End If

    Dim out() As Double
    ReDim out(1 To (lastRow - firstRow + 1), 1 To 12)

    Dim r As Long, k As String, mm As Long, rr As Long, ok As Boolean
    Dim importe As Double, impError As Boolean
    For r = 2 To n
        ok = True
        If soloPrestaciones Then
            ok = (CLngFast(A_PG(r, 1)) = K_PG)
            If ok Then ok = EsSPGPrestaciones(A_SPG(r, 1))
        End If
        If ok And rEst > 0 Then ok = (inact = vbYes) Or (CStr(A_E(r, 1)) = ITEM_ACTIVA)
        If ok Then
            impError = False
            importe = CDblFast(A_I(r, 1), 0#, impError)
            If impError Then
                Integridad_RegistrarProblema "Recursos/Recaudaciones fila " & CStr(rng.row + r - 1) & _
                    ": importe no numerico [" & SafeShow(A_I(r, 1)) & "]"
                GoTo NextRecaudacion
            End If
            mm = TryGetMonth(A_F(r, 1))
            If mm < 1 Or mm > 12 Then
                Integridad_RegistrarProblema "Recursos/Recaudaciones fila " & CStr(rng.row + r - 1) & _
                    ": fecha o mes invalido [" & SafeShow(A_F(r, 1)) & "]"
                GoTo NextRecaudacion
            End If
            k = RecursosKey6(A_R(r, 1), A_Aux(r, 1))
            If Len(k) > 0 And map.Exists(k) Then
                rr = map(k)
                out(rr, mm) = out(rr, mm) + importe
                Integridad_RegistrarFuente wsRep.name, "Recaudaciones", _
                    Integridad_MesHeader(mm), importe, True, k
            Else
                Integridad_RegistrarFuente wsRep.name, "Recaudaciones", _
                    Integridad_MesHeader(mm), importe, False, IIf(Len(k) = 0, "CLAVE_VACIA", k)
            End If
        End If
NextRecaudacion:
    Next r

    wsRep.Range(wsRep.Cells(firstRow, 6), wsRep.Cells(lastRow, 17)).Value2 = out

    With wsRep.Range("A1:B1")
        .Merge
        .Value2 = "Fecha de reporte: " & Format(fechaReporte, "dd/mm/yyyy")
        .HorizontalAlignment = xlLeft
        .VerticalAlignment = xlCenter
        .Font.Size = 11
    End With

    On Error Resume Next
    wsRep.Range("A1").Characters(1, 18).Font.Bold = True
    On Error GoTo 0

CERRAR:
    If Not wb Is Nothing Then wb.Close False
End Sub

Private Sub PasoFinal_FinYGuardar_Recursos( _
    ByVal wsRep As Worksheet, _
    ByVal firstRow As Long, _
    ByVal lastRow As Long, _
    ByVal fechaReporte As Date)

    If wsRep Is Nothing Then Exit Sub

    Dim esDiagnostico As Boolean
    esDiagnostico = (lastRow < firstRow)

    If esDiagnostico Then
        If fechaReporte <= 0 Then fechaReporte = Date
        PrepararDiagnosticoRecursos wsRep, firstRow
        GuardarReporteRecursos wsRep, fechaReporte, True, mRecursosUltMotivo, mRecursosUltCarpeta, mRecursosUltArchivo
        Exit Sub
    End If

    Dim n As Long: n = lastRow - firstRow + 1
    Dim arrMes, arrAsig
    Dim i As Long, j As Long
    Dim arrRecaud(), arrSaldo(), arrPct()

    arrMes = wsRep.Range(wsRep.Cells(firstRow, 6), wsRep.Cells(lastRow, 17)).Value2
    arrAsig = wsRep.Range(wsRep.Cells(firstRow, 5), wsRep.Cells(lastRow, 5)).Value2

    ReDim arrRecaud(1 To n, 1 To 1)
    ReDim arrSaldo(1 To n, 1 To 1)
    ReDim arrPct(1 To n, 1 To 1)

    Dim s As Double, a As Double
    For i = 1 To n
        s = 0
        For j = 1 To 12
            If IsNumeric(arrMes(i, j)) Then s = s + CDbl(arrMes(i, j))
        Next j
        arrRecaud(i, 1) = s
        a = 0: If IsNumeric(arrAsig(i, 1)) Then a = CDbl(arrAsig(i, 1))
        arrSaldo(i, 1) = a - s
        If a <> 0 Then
            arrPct(i, 1) = s / a
        Else
            arrPct(i, 1) = 0
        End If
    Next i

    wsRep.Range(wsRep.Cells(firstRow, 18), wsRep.Cells(lastRow, 18)).Value2 = arrRecaud
    wsRep.Range(wsRep.Cells(firstRow, 19), wsRep.Cells(lastRow, 19)).Value2 = arrSaldo
    wsRep.Range(wsRep.Cells(firstRow, 20), wsRep.Cells(lastRow, 20)).Value2 = arrPct

    With wsRep
        .Range(.Cells(firstRow, 18), .Cells(lastRow, 19)).NumberFormat = "#,##0"
        .Range(.Cells(firstRow, 20), .Cells(lastRow, 20)).NumberFormat = "0.00%"
    End With

    RecalcularFilaTotales wsRep

    If fechaReporte <= 0 Then fechaReporte = Date
    AgregarCuadroResumenRecaudacion_Recursos wsRep, firstRow, lastRow, fechaReporte


    With wsRep.Range("A1:B1")
        .Merge
        .Value2 = "Fecha de reporte: " & Format(fechaReporte, "dd/mm/yyyy")
        .HorizontalAlignment = xlLeft
        .VerticalAlignment = xlCenter
        .Font.Size = 11
    End With
    On Error Resume Next
    wsRep.Range("A1").Characters(1, 18).Font.Bold = True
    On Error GoTo 0

    On Error Resume Next
    wsRep.Activate
    wsRep.parent.Windows(1).ScrollRow = 1
    wsRep.parent.Windows(1).ScrollColumn = 1
    On Error GoTo 0

    GuardarReporteRecursos wsRep, fechaReporte
End Sub

Private Sub PrepararDiagnosticoRecursos(ByVal wsRep As Worksheet, ByVal firstRow As Long)
    Dim fila As Long
    Dim carpeta As String
    Dim archivo As String
    Dim motivo As String

    carpeta = mRecursosUltCarpeta
    If Len(carpeta) = 0 Then carpeta = PathAsignadosRecursos()

    archivo = mRecursosUltArchivo
    motivo = mRecursosUltMotivo
    If Len(motivo) = 0 Then motivo = "No se encontraron datos para el reporte."

    mRecursosUltCarpeta = carpeta
    mRecursosUltArchivo = archivo
    mRecursosUltMotivo = motivo

    wsRep.Cells.Clear

    fila = firstRow
    With wsRep.Cells(fila, 1)
        .Value2 = "SIN DATOS"
        .Font.Bold = True
        .Font.Size = 14
        .Interior.Color = RGB(255, 199, 206)
    End With

    fila = fila + 2
    wsRep.Cells(fila - 1, 1).Value2 = "Carpeta buscada"
    wsRep.Cells(fila - 1, 2).Value2 = carpeta

    wsRep.Cells(fila, 1).Value2 = "Archivo elegido"
    wsRep.Cells(fila, 2).Value2 = IIf(Len(archivo) > 0, archivo, "(no encontrado)")

    fila = fila + 1
    wsRep.Cells(fila, 1).Value2 = "Motivo"
    wsRep.Cells(fila, 2).Value2 = motivo

    fila = fila + 2
    wsRep.Cells(fila, 1).Value2 = "Generado"
    wsRep.Cells(fila, 2).Value2 = Format$(Now, "dd/mm/yyyy hh:nn:ss")

    wsRep.Columns("A:B").AutoFit
End Sub

Private Sub AgregarCuadroResumenRecaudacion_Recursos( _
    ByVal wsRep As Worksheet, _
    ByVal firstRow As Long, _
    ByVal lastRow As Long, _
    ByVal fechaReporte As Date)

    If wsRep Is Nothing Then Exit Sub
    If lastRow < firstRow Then Exit Sub

    Dim anio As Long, inicioAnio As Date, inicioSig As Date
    Dim diasTot As Long, diasTrans As Long, pctLineal As Double
    anio = Year(fechaReporte)
    inicioAnio = DateSerial(anio, 1, 1)
    inicioSig = DateSerial(anio + 1, 1, 1)
    diasTot = inicioSig - inicioAnio
    diasTrans = DateDiff("d", inicioAnio, fechaReporte) + 1
    If diasTot <= 0 Then Exit Sub
    pctLineal = diasTrans / diasTot

    Dim hRep As Object: Set hRep = HeaderMapCached(wsRep, 2)
    Dim colPct As Long, colRec As Long, colAsig As Long
    colPct = BuscarColumnaPorcentaje(hRep, "%Recaudado", "% Recaudado", "% Recaud", "%RECAUDADO%")
    If colPct < 1 Then colPct = hdr(hRep, "%Recaudado")
    If colPct < 1 Then colPct = 20
    colRec = hdr(hRep, "Rec Acumulada")
    If colRec < 1 Then colRec = hdr(hRep, "Recaudado")
    If colRec < 1 Then colRec = 18
    colAsig = hdr(hRep, "Asignado")
    If colAsig < 1 Then colAsig = 5

    Dim filaTot As Long
    On Error Resume Next
    filaTot = wsRep.names("FilaTotales").RefersToRange.row
    On Error GoTo 0
    If filaTot < 1 Then filaTot = lastRow + 1

    Dim r0 As Long: r0 = filaTot + 2
    Dim c0 As Long: c0 = Application.Max(1, colPct - 2)
    Dim totRec As Double, totAsig As Double, realPct As Double
    On Error Resume Next
    totRec = Application.WorksheetFunction.Sum(wsRep.Range(wsRep.Cells(firstRow, colRec), wsRep.Cells(lastRow, colRec)))
    totAsig = Application.WorksheetFunction.Sum(wsRep.Range(wsRep.Cells(firstRow, colAsig), wsRep.Cells(lastRow, colAsig)))
    On Error GoTo 0
    If totAsig > 0 Then realPct = totRec / totAsig Else realPct = 0

    With wsRep
        .Range(.Cells(r0 + 0, c0), .Cells(r0 + 0, c0 + 1)).Merge
        .Range(.Cells(r0 + 1, c0), .Cells(r0 + 1, c0 + 1)).Merge
        .Range(.Cells(r0 + 2, c0), .Cells(r0 + 2, c0 + 1)).Merge

        .Cells(r0 + 0, c0).Value2 = "Recaud. lineal"
        .Cells(r0 + 1, c0).Value2 = "Recaud. real"
        .Cells(r0 + 2, c0).Value2 = "Diferencia"

        .Cells(r0 + 0, colPct).Value2 = pctLineal
        .Cells(r0 + 1, colPct).Value2 = realPct
        .Cells(r0 + 2, colPct).formula = "=" & .Cells(r0 + 0, colPct).Address(False, False) & "-" & .Cells(r0 + 1, colPct).Address(False, False)
        .Range(.Cells(r0, colPct), .Cells(r0 + 2, colPct)).NumberFormat = "0.00%"

        With .Range(.Cells(r0, c0), .Cells(r0 + 2, c0 + 2))
            .Font.name = "Calibri": .Font.Size = 10
            .Borders(xlEdgeLeft).Weight = xlThin
            .Borders(xlEdgeTop).Weight = xlThin
            .Borders(xlEdgeBottom).Weight = xlThin
            .Borders(xlEdgeRight).Weight = xlThin
            .Borders(xlInsideVertical).Weight = xlThin
            .Borders(xlInsideHorizontal).Weight = xlThin
        End With
        .Range(.Cells(r0, c0), .Cells(r0 + 2, c0 + 1)).Interior.Color = RGB(230, 230, 230)

        Dim celLinea As Range, rngR As Range
        Set celLinea = .Cells(r0, colPct)
        Set rngR = .Range(.Cells(firstRow, colPct), .Cells(lastRow, colPct))
        AplicarResaltadoSobreLinea rngR, celLinea
    End With
End Sub

Private Sub GuardarReporteRecursos(wsRep As Worksheet, ByVal fechaReporte As Date, _
                                   Optional ByVal esDiagnostico As Boolean = False, _
                                   Optional ByVal motivo As String = "", _
                                   Optional ByVal carpetaAsignados As String = "", _
                                   Optional ByVal archivoAsignados As String = "")
    If wsRep Is Nothing Then Exit Sub
    Dim t0 As Double: t0 = Timer

    Dim wb As Workbook: Set wb = wsRep.parent
    Dim base As String: base = PathReportesGenerados()
    Dim rutaMes As String: rutaMes = base & Format(fechaReporte, "mm-yyyy") & "\"
    EnsureFolder base
    EnsureFolder rutaMes

    If Not esDiagnostico Then
        AutoFitRecursos wsRep
        With wsRep
            Dim lastRow As Long
            lastRow = .Cells(.Rows.count, 1).End(xlUp).row
            If lastRow >= 3 Then
                .Range(.Cells(3, 5), .Cells(lastRow, 19)).NumberFormat = "#,##0"
                .Range(.Cells(3, 20), .Cells(lastRow, 20)).NumberFormat = "0.00%"
            End If
        End With
    End If

    Dim wsLog As Worksheet
    On Error Resume Next
    Set wsLog = wb.Sheets("Log")
    On Error GoTo 0
    If Not wsLog Is Nothing Then FormatearHojaLog wsLog

    On Error Resume Next
    If wsRep.Index <> 1 Then wsRep.Move Before:=wb.Sheets(1)
    On Error GoTo 0
    wsRep.Activate

    If Not esDiagnostico And wsRep.Cells(wsRep.Rows.count, 1).End(xlUp).row >= 3 Then
        On Error Resume Next
        wsRep.Range("A3").Select
        With wsRep.parent.Windows(1)
            .FreezePanes = False
            .SplitRow = 0: .SplitColumn = 0
            .FreezePanes = True
        End With
        On Error GoTo 0
    End If

    Dim nombre As String
    If esDiagnostico Then
        Dim sufijoDiag As String
        sufijoDiag = "Diagnostico"
        nombre = NombreArchivoReporteSeguimiento("Reporte_Recursos", fechaReporte, ".xlsx", sufijoDiag)
    Else
        nombre = NombreArchivoReporteSeguimiento("Reporte_Recursos", fechaReporte, ".xlsx")
    End If

    Application.DisplayAlerts = False
    SaveReportWorkbook wb, rutaMes & nombre, "Recursos", "Recursos"
    Application.DisplayAlerts = True

    wb.Close saveChanges:=False
    Dim logObs As String
    logObs = rutaMes & nombre & " | Tiempo=" & DuracionTexto(Timer - t0)
    If esDiagnostico Then
        Dim infoDiag As String
        infoDiag = "Motivo=" & motivo
        If Len(carpetaAsignados) > 0 Then infoDiag = infoDiag & " | Carpeta=" & carpetaAsignados
        If Len(archivoAsignados) > 0 Then infoDiag = infoDiag & " | Archivo=" & archivoAsignados
        logObs = logObs & " | " & infoDiag
    End If
    LogAdd "GUARDAR", "Recursos", logObs

    If Not gSilent Then
        On Error Resume Next
        Shell "explorer.exe """ & rutaMes & """", vbNormalFocus
        On Error GoTo 0
    End If
    Set gLogBook = Nothing
End Sub

'========================================================
' REPORTE DE SUELDOS (PG=2 y SPG 1..9, o Rubro 575001)
' - Agrupa por clave PG-SPG-Rubro Auxiliar
' - Sin cupos
' - %Ejec y %Comp sobre Asignado
'========================================================

Private Function IsRegistroSueldos(ByVal pg As Variant, ByVal spg As Variant, ByVal rubro As Variant) As Boolean
    Dim pgVal As Long
    pgVal = CLngFast(pg)

    If pgVal = 2 Then
        Dim spgNum As Long
        spgNum = CLngFast(spg)
        If spgNum >= 1 And spgNum <= 9 Then
            IsRegistroSueldos = True
            Exit Function
        End If
    End If

    Dim rubroTxt As String
    If IsNull(rubro) Then
        rubroTxt = ""
    Else
        rubroTxt = CStr(rubro)
    End If
    rubroTxt = Right$("000000" & OnlyDigits(rubroTxt), 6)
    If StrComp(rubroTxt, "575001", vbTextCompare) = 0 Then
        IsRegistroSueldos = True
    End If
End Function

Private Function TryGetYearFromFecha(ByVal v As Variant) As Long
    Dim y As Long, i As Long

    If IsNull(v) Then Exit Function

    On Error Resume Next
    If IsDate(v) Then
        y = Year(CDate(v))
    ElseIf IsNumeric(v) Then
        If CDbl(v) > 59 And CDbl(v) < 60000 Then
            y = Year(CDate(CDbl(v)))
        End If
    End If
    On Error GoTo 0

    If y >= 1900 And y <= 2100 Then
        TryGetYearFromFecha = y
        Exit Function
    End If

    Dim s As String
    s = Trim$(CStr(v))
    If Len(s) < 4 Then Exit Function

    For i = 1 To Len(s) - 3
        Dim chunk As String
        chunk = Mid$(s, i, 4)
        If chunk Like "####" Then
            y = val(chunk)
            If y >= 1900 And y <= 2100 Then
                TryGetYearFromFecha = y
                Exit Function
            End If
        End If
    Next i
End Function

Private Function SueldosKey(ByVal pg As Variant, ByVal spg As Variant, ByVal raux As Variant) As String
    Dim pgTxt As String, spgTxt As String, auxTxt As String
    Dim pgVal As Variant, spgVal As Variant

    pgVal = pg
    spgVal = spg
    If IsNull(pgVal) Then pgVal = 0
    If IsNull(spgVal) Then spgVal = 0

    pgTxt = Right$("00" & OnlyDigits(pgVal), 2)
    spgTxt = Right$("000" & OnlyDigits(spgVal), 3)
    auxTxt = RauxKey(raux)
    SueldosKey = pgTxt & "-" & spgTxt & "-" & auxTxt
End Function

Private Function DebeExcluirRegistroSueldos(ByVal estado As Variant, ByVal fechaValor As Variant) As Boolean
    Dim estadoTxt As String
    If IsNull(estado) Then Exit Function
    estadoTxt = LCase$(Trim$(CStr(estado)))
    If Len(estadoTxt) = 0 Then Exit Function
    If InStr(estadoTxt, ESTADO_EXCLUIR_SUELDOS) = 0 Then Exit Function

    Dim mm As Long
    mm = TryGetMonth(fechaValor)
    If mm <> MES_EXCLUIR_SUELDOS Then Exit Function

    Dim yy As Long
    yy = TryGetYearFromFecha(fechaValor)
    If yy <> ANIO_EXCLUIR_SUELDOS Then Exit Function

    DebeExcluirRegistroSueldos = True
End Function

Public Sub GenerarReporteSueldos()
    Dim prevCalc As XlCalculation, prevScr As Boolean, prevEv As Boolean
    Dim prevStatusBar As Variant
    Dim wsValores As Worksheet
    Dim wsReporte As Worksheet
    Dim filaInicio As Long, filaUlt As Long
    Dim fechaEjec As Date, fechaComp As Date
    Dim rowByKey As Object
    Dim arrAsignado As Variant
    Dim t0 As Double: t0 = Timer

    Dim wbAsig As Workbook, wbEjec As Workbook, wbComp As Workbook
    Dim mesCerrado As Long, anioProyeccion As Long
    Dim errorNumero As Long, errorDescripcion As String, errorOrigen As String
    Dim prevAlerts As Boolean

    prevCalc = Application.Calculation
    prevScr = Application.ScreenUpdating
    prevEv = Application.EnableEvents
    prevStatusBar = Application.StatusBar
    prevAlerts = Application.DisplayAlerts
    On Error GoTo EH
    mesCerrado = Proy_MesCerrado()
    anioProyeccion = reportYear()
    InitReportContext True
    Integridad_IniciarReporte "Sueldos"

    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual

    Set gLogBook = Nothing
    LogInitLegacy
    LogAdd "INICIO", "GenerarReporteSueldos"

    On Error GoTo EH

    ClearHeaderMapCache

    If Not gSilent Then gTieneDecisionInactivas = False
    If gSilent Then
        gProcesarInactivas = gDefaultInactivas
        gTieneDecisionInactivas = True
    End If

    LogPasoStart "PASO 0", "Inicio | Usuario=" & Environ$("Username")
    LogPasoEnd "PASO 0", "OK"

    LogPasoStart "PASO 1", "Valores base | Usuario=" & Environ$("Username")
    Paso1_PrepararDatosBase_Sueldos wsValores, wbAsig
    If wsValores Is Nothing Then Err.Raise vbObjectError + 7470, "GenerarReporteSueldos", "No se pudieron preparar los asignados de Sueldos."
    LogPasoEnd "PASO 1", "OK"

    Dim wbRep As Workbook
    Set wbRep = Application.Workbooks.Add(xlWBATWorksheet)
    MigrarLogAlReporte wbRep
    On Error Resume Next
    FormatearHojaLog Nothing
    On Error GoTo EH

    LogPasoStart "PASO 2", "Crear reporte"
    Paso2_CrearReporte_Sueldos wsValores, wsReporte, filaInicio, filaUlt, wbRep, rowByKey, arrAsignado
    If wsReporte Is Nothing Then Err.Raise vbObjectError + 7471, "GenerarReporteSueldos", "No se pudo crear la hoja Sueldos."
    If filaUlt < filaInicio Then Err.Raise vbObjectError + 7472, "GenerarReporteSueldos", "No hay rubros de Sueldos para proyectar. Revise las fuentes y los filtros."
    LogPasoEnd "PASO 2", "Filas=" & (filaUlt - filaInicio + 1)

    LogPasoStart "PASO 3", "Ejecuciones"
    ProcesarEjecucionesPorMes_SinPivot_Sueldos wsReporte, filaInicio, filaUlt, fechaEjec, rowByKey, wbEjec
    LogPasoEnd "PASO 3", "Fecha=" & Format(fechaEjec, "dd/mm/yyyy")

    LogPasoStart "PASO 4", "Compromisos"
    ProcesarCompromisosAcumulado_SinPivot_Sueldos wsReporte, filaInicio, filaUlt, fechaComp, rowByKey, wbComp
    LogPasoEnd "PASO 4", "Fecha=" & Format(fechaComp, "dd/mm/yyyy")

    LogPasoStart "PASO 5", "Finalizar"
    Paso5_FinYGuardar_Sueldos wsReporte, filaInicio, filaUlt, fechaEjec, arrAsignado, mesCerrado, anioProyeccion
    LogPasoEnd "PASO 5", "OK"

FIN:
    On Error Resume Next
    If errorNumero <> 0 Then LogAdd "ERROR", "GenerarReporteSueldos", "N=" & errorNumero & " - " & errorDescripcion
    If Not wbAsig Is Nothing Then wbAsig.Close saveChanges:=False
    If Not wbEjec Is Nothing Then wbEjec.Close saveChanges:=False
    If Not wbComp Is Nothing Then wbComp.Close saveChanges:=False
    If errorNumero <> 0 Then
        Application.DisplayAlerts = False
        If Not wbRep Is Nothing Then wbRep.Close saveChanges:=False
        Set gLogBook = Nothing
    End If
    Application.Calculation = prevCalc
    Application.ScreenUpdating = prevScr
    Application.EnableEvents = prevEv
    Application.StatusBar = prevStatusBar
    Application.DisplayAlerts = prevAlerts
    On Error GoTo 0
    If errorNumero <> 0 Then Err.Raise errorNumero, errorOrigen, errorDescripcion
    Exit Sub

EH:
    errorNumero = Err.Number
    errorDescripcion = Err.Description
    errorOrigen = Err.source
    Resume FIN
End Sub

Private Sub Paso1_PrepararDatosBase_Sueldos(ByRef wsValores As Worksheet, ByRef wbOrigen As Workbook)
    Dim wsSrc As Worksheet
    Set wsValores = Nothing

    Set wsSrc = AbrirUltimoAsignado()
    If wsSrc Is Nothing Then Exit Sub
    Set wbOrigen = wsSrc.parent

    Set wsValores = CrearValoresSueldos_SinPivot(wsSrc)
End Sub

Private Function CrearValoresSueldos_SinPivot(ByVal wsSrc As Worksheet) As Worksheet
    Dim rng As Range, h As Object, wb As Workbook, wsOut As Worksheet
    Dim cPG As Long, cSpg As Long, cRubro As Long
    Dim cAux As Long, cDesc As Long, cAsig As Long, cAfec As Long, cCred As Long
    Dim ArrPG, ArrSPG, ArrRubro, ArrAux, ArrDesc, arrAsig, arrAfec, arrCred
    Dim dict As Object, key As String, vals As Variant
    Dim nRows As Long, r As Long

    If wsSrc Is Nothing Then Exit Function
    Set rng = RangoDatosTight(wsSrc, 1, 1)
    If rng Is Nothing Then Exit Function

    Set h = HeaderMapCached(wsSrc, 1)

    cPG = hdr(h, "PG")
    cSpg = hdr(h, "Spg")
    cRubro = hdr(h, "Rubro")
    cAux = hdr(h, "R. Aux")
    cDesc = hdr(h, "Descripcin R.Aux.")
    If cDesc = 0 Then cDesc = hdr(h, "Descripcion R.Aux.")
    If cDesc = 0 Then cDesc = hdr(h, "Descripcion R.Aux")
    cAsig = hdr(h, "Asignado")
    cAfec = hdr(h, "Afectado")
    cCred = hdr(h, "Crdito disponible")
    If cCred = 0 Then cCred = hdr(h, "Credito disponible")

    If cPG * cSpg * cAux * cAsig = 0 Then
        MsgBox "Sueldos: faltan columnas clave (PG/Spg/R. Aux/Asignado).", vbCritical
        Exit Function
    End If
    Integridad_MarcarFuente "AsignadosGastos"

    ArrPG = rng.Columns(cPG - rng.Column + 1).Value2
    ArrSPG = rng.Columns(cSpg - rng.Column + 1).Value2
    If cRubro > 0 Then ArrRubro = rng.Columns(cRubro - rng.Column + 1).Value2
    ArrAux = rng.Columns(cAux - rng.Column + 1).Value2
    If cDesc > 0 Then ArrDesc = rng.Columns(cDesc - rng.Column + 1).Value2
    arrAsig = rng.Columns(cAsig - rng.Column + 1).Value2
    If cAfec > 0 Then arrAfec = rng.Columns(cAfec - rng.Column + 1).Value2
    If cCred > 0 Then arrCred = rng.Columns(cCred - rng.Column + 1).Value2

    nRows = rng.Rows.count
    If nRows < 2 Then Exit Function

    Set dict = CreateObject("Scripting.Dictionary")
    dict.CompareMode = vbTextCompare

    Dim sAux As String, sDesc As String
    Dim asignadoV As Double, afectadoV As Double, creditoV As Double
    Dim rubroV As Variant
    Dim sourceMapped As Boolean, asigOk As Boolean, afecOk As Boolean, credOk As Boolean

    For r = 2 To nRows
        If cRubro > 0 Then rubroV = ArrRubro(r, 1) Else rubroV = Empty
        If IsRegistroSueldos(ArrPG(r, 1), ArrSPG(r, 1), rubroV) Then
            sAux = RauxKey(ArrAux(r, 1))
            key = SueldosKey(ArrPG(r, 1), ArrSPG(r, 1), ArrAux(r, 1))
            sourceMapped = (Len(sAux) > 0 And Len(key) > 0)
            asigOk = Integridad_RegistrarFuenteSegura( _
                INTEGRITY_PRIMARY_SHEET, "AsignadosGastos", "Asignado", _
                arrAsig(r, 1), sourceMapped, _
                IIf(sourceMapped, key, "CLAVE_VACIA"), _
                "Sueldos/Asignados fila " & CStr(rng.row + r - 1))
            afecOk = False
            If cAfec > 0 Then
                afecOk = Integridad_RegistrarFuenteSegura( _
                    INTEGRITY_PRIMARY_SHEET, "AsignadosGastos", "Afectado", _
                    arrAfec(r, 1), sourceMapped, _
                    IIf(sourceMapped, key, "CLAVE_VACIA"), _
                    "Sueldos/Asignados fila " & CStr(rng.row + r - 1))
            End If
            credOk = False
            If cCred > 0 Then
                credOk = Integridad_RegistrarFuenteSegura( _
                    INTEGRITY_PRIMARY_SHEET, "AsignadosGastos", "Credito disponible", _
                    arrCred(r, 1), sourceMapped, _
                    IIf(sourceMapped, key, "CLAVE_VACIA"), _
                    "Sueldos/Asignados fila " & CStr(rng.row + r - 1))
            End If
            If Not sourceMapped Then GoTo NextR

            sDesc = ""
            If cDesc > 0 Then
                If Not IsNull(ArrDesc(r, 1)) Then sDesc = Trim$(CStr(ArrDesc(r, 1)))
            End If

            If Not dict.Exists(key) Then
                dict.Add key, Array( _
                    Right$("00" & OnlyDigits(ArrPG(r, 1)), 2), _
                    Right$("000" & OnlyDigits(ArrSPG(r, 1)), 3), _
                    sAux, _
                    sDesc, _
                    0#, _
                    0#, _
                    0#)
            End If

            vals = dict(key)
            If Len(sDesc) > 0 Then vals(3) = sDesc
            If asigOk Then
                asignadoV = CDblFast(arrAsig(r, 1))
                vals(4) = vals(4) + asignadoV
            End If
            If cAfec > 0 And afecOk Then
                afectadoV = CDblFast(arrAfec(r, 1))
                vals(5) = vals(5) + afectadoV
            End If
            If cCred > 0 And credOk Then
                creditoV = CDblFast(arrCred(r, 1))
                vals(6) = vals(6) + creditoV
            End If
            dict(key) = vals
        End If
NextR:
    Next r

    Set wb = wsSrc.parent
    On Error Resume Next
    Application.DisplayAlerts = False
    wb.Sheets("ValoresSueldos").Delete
    Application.DisplayAlerts = True
    On Error GoTo 0

    Set wsOut = wb.Sheets.Add
    wsOut.name = "ValoresSueldos"
    wsOut.Range("A1:G1").Value2 = Array("PG", "Spg", "Rubro Auxiliar", "Descripcin", "Asignado", "Afectado", "Crdito disponible")

    If dict.count > 0 Then
        Dim i As Long, keys As Variant, out
        keys = dict.keys
        ReDim out(1 To dict.count, 1 To 7)
        For i = 0 To dict.count - 1
            vals = dict(keys(i))
            out(i + 1, 1) = vals(0)
            out(i + 1, 2) = vals(1)
            out(i + 1, 3) = vals(2)
            out(i + 1, 4) = vals(3)
            out(i + 1, 5) = vals(4)
            out(i + 1, 6) = vals(5)
            out(i + 1, 7) = vals(6)
        Next i
        wsOut.Range("A2").Resize(dict.count, 7).Value2 = out
    End If

    Set CrearValoresSueldos_SinPivot = wsOut
End Function

Private Sub Paso2_CrearReporte_Sueldos(wsValores As Worksheet, _
                                      ByRef wsRep As Worksheet, _
                                      ByRef firstRow As Long, _
                                      ByRef lastRow As Long, _
                                      ByVal wb As Workbook, _
                                      ByRef rowByKey As Object, _
                                      ByRef arrAsignado As Variant)

    If wsValores Is Nothing Then Exit Sub

    Dim filaTot As Long

    Set wsRep = wb.Sheets(1)
    wsRep.name = "Sueldos"

    On Error Resume Next
    FormatearHojaLog Nothing
    On Error GoTo 0

    Dim headers
    headers = Array( _
        "R. Aux", _
        "Descripcin R.Aux.", _
        "Ene", "Feb", "Mar", "Abr", "May", "Jun", "Jul", "Ago", "Set", "Oct", "Nov", "Dic", _
        "Acumulado", _
        "Afectado", _
        "Comprometido", _
        "Comp. no liq.", _
        "Crdito disponible", _
        "% Ejecutado", _
        "Asignado" _
    )

    Dim totalCols As Long
    totalCols = UBound(headers) + 1

    Dim i As Long
    For i = LBound(headers) To UBound(headers)
        wsRep.Cells(2, i + 1).Value2 = headers(i)
    Next i

    With wsRep.Range("A1:B1")
        .Merge
        .Value2 = "Fecha de reporte: (se definir en PASO 3/5)"
        .HorizontalAlignment = xlLeft
        .VerticalAlignment = xlCenter
        .Font.Size = 11
    End With

    On Error Resume Next
    wsRep.Range("A1").Characters(1, 18).Font.Bold = True
    On Error GoTo 0

    With wsRep.Range(wsRep.Cells(2, 1), wsRep.Cells(2, UBound(headers) + 1))
        .Font.Bold = True
        .Font.Size = 11
        .Interior.Color = RGB(184, 204, 228)
        .Borders.Weight = xlThin
    End With
    wsRep.Range(wsRep.Cells(2, 3), wsRep.Cells(2, 14)).HorizontalAlignment = xlCenter

    With wsRep.Range(wsRep.Cells(1, 3), wsRep.Cells(1, 14))
        .Merge
        .Value2 = "EJECUCIONES"
        .Font.Bold = True
        .Font.Size = 11
        .Interior.Color = RGB(200, 200, 200)
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
        .Borders.Weight = xlThin
    End With

    firstRow = 3

    Dim h As Object: Set h = HeaderMapCached(wsValores, 1)
    Dim cPG As Long, cSpg As Long, cAux As Long, cDesc As Long
    Dim cAsig As Long, cAfec As Long, cCred As Long

    cPG = FirstHdr(h, Array("PG"))
    cSpg = FirstHdr(h, Array("SPG", "Spg"))
    cAux = FirstHdr(h, Array("RUBRO AUXILIAR", "RUBRO AUX", "R. AUX"))
    cDesc = FirstHdr(h, Array("DESCRIPCIN", "DESCRIPCION"))
    cAsig = FirstHdr(h, Array("ASIGNADO"))
    cAfec = FirstHdr(h, Array("AFECTADO"))
    cCred = FirstHdr(h, Array("CRDITO DISPONIBLE", "CREDITO DISPONIBLE"))

    If cPG * cSpg * cAux * cAsig = 0 Then
        MsgBox "Sueldos: 'ValoresSueldos' sin columnas clave (PG/Spg/Rubro Auxiliar/Asignado).", vbCritical
        Exit Sub
    End If

    Dim lastV As Long: lastV = wsValores.Cells(wsValores.Rows.count, cAux).End(xlUp).row
    Dim n As Long: n = lastV - 1
    If n <= 0 Then
        lastRow = firstRow - 1
        Set rowByKey = CreateObject("Scripting.Dictionary")
        wsValores.parent.Close saveChanges:=False
        Exit Sub
    End If

    Dim aPG, aSPG, aAux, aDesc, aAsig, aAfec, aCred
    aPG = wsValores.Range(wsValores.Cells(2, cPG), wsValores.Cells(lastV, cPG)).Value2
    aSPG = wsValores.Range(wsValores.Cells(2, cSpg), wsValores.Cells(lastV, cSpg)).Value2
    aAux = wsValores.Range(wsValores.Cells(2, cAux), wsValores.Cells(lastV, cAux)).Value2
    If cDesc > 0 Then aDesc = wsValores.Range(wsValores.Cells(2, cDesc), wsValores.Cells(lastV, cDesc)).Value2
    aAsig = wsValores.Range(wsValores.Cells(2, cAsig), wsValores.Cells(lastV, cAsig)).Value2
    If cAfec > 0 Then aAfec = wsValores.Range(wsValores.Cells(2, cAfec), wsValores.Cells(lastV, cAfec)).Value2
    If cCred > 0 Then aCred = wsValores.Range(wsValores.Cells(2, cCred), wsValores.Cells(lastV, cCred)).Value2

    Dim out As Variant
    ReDim out(1 To n, 1 To totalCols)
    ReDim arrAsignado(1 To n)

    Set rowByKey = CreateObject("Scripting.Dictionary")
    rowByKey.CompareMode = vbTextCompare

    Dim r As Long, key As String
    For r = 1 To n
        out(r, 1) = RauxKey(SafeArrVal(aAux, r, 1))
        If cDesc > 0 Then out(r, 2) = SafeArrVal(aDesc, r, 1)
        arrAsignado(r) = CDblFast(SafeArrVal(aAsig, r, 1))
        out(r, 21) = arrAsignado(r)
        If cAfec > 0 Then out(r, 16) = CDblFast(SafeArrVal(aAfec, r, 1))
        If cCred > 0 Then out(r, 19) = CDblFast(SafeArrVal(aCred, r, 1))
        key = SueldosKey(SafeArrVal(aPG, r, 1), SafeArrVal(aSPG, r, 1), SafeArrVal(aAux, r, 1))
        If Len(out(r, 1)) > 0 And Len(key) > 0 Then
            If Not rowByKey.Exists(key) Then rowByKey.Add key, r
        End If
    Next r

    wsRep.Cells(firstRow, 1).Resize(n, totalCols).Value2 = out
    lastRow = firstRow + n - 1

    Dim hRep As Object: Set hRep = HeaderMapCached(wsRep, 2)
    Dim colPct As Long
    colPct = hdr(hRep, "% Ejecutado")
    If colPct < 1 Then colPct = hdr(hRep, "% Ejec")
    If colPct < 1 Then colPct = totalCols

    If lastRow >= firstRow Then
        With wsRep.Range(wsRep.Cells(firstRow, 1), wsRep.Cells(lastRow, totalCols))
            .Font.name = "Calibri"
            .Font.Size = 10
        End With
    End If

    filaTot = lastRow + 1
    wsRep.Cells(filaTot, 2).Value2 = "TOTAL"

    With wsRep
        .Range(.Cells(firstRow, 3), .Cells(lastRow, 19)).NumberFormat = "#,##0"
        .Range(.Cells(firstRow, colPct), .Cells(lastRow, colPct)).NumberFormat = "0.00%"
        AplicarZebra wsRep, firstRow, lastRow, totalCols
        .Range(.Cells(2, 1), .Cells(lastRow, totalCols)).Columns.AutoFit
    End With

    Dim c As Long
    For c = 3 To 19
        wsRep.Cells(filaTot, c).formula = "=SUM(" & wsRep.Cells(firstRow, c).Address(False, False) & ":" & wsRep.Cells(lastRow, c).Address(False, False) & ")"
    Next c
    wsRep.Cells(filaTot, 18).formulaR1C1 = "=RC[-3]-RC[-1]"
    wsRep.Cells(filaTot, colPct).Value2 = 0
    wsRep.Cells(filaTot, 21).formulaR1C1 = "=SUM(R" & firstRow & "C:R" & lastRow & "C)"
    wsRep.Range(wsRep.Cells(firstRow, 21), wsRep.Cells(filaTot, 21)).NumberFormat = "#,##0"
    wsRep.Range(wsRep.Cells(filaTot, colPct), wsRep.Cells(filaTot, colPct)).NumberFormat = "0.00%"

    With wsRep.Rows(filaTot)
        .Font.Bold = True
        .Font.Size = 10
    End With

    On Error Resume Next
    wsRep.names("FilaTotales").Delete
    On Error GoTo 0
    wsRep.names.Add name:="FilaTotales", RefersTo:=wsRep.Cells(filaTot, 1)

    If lastRow >= firstRow Then
        With wsRep.Range(wsRep.Cells(2, 1), wsRep.Cells(lastRow, totalCols)).Borders
            .item(xlEdgeLeft).Weight = xlThin
            .item(xlEdgeTop).Weight = xlThin
            .item(xlEdgeBottom).Weight = xlThin
            .item(xlEdgeRight).Weight = xlThin
            .item(xlInsideVertical).Weight = xlThin
            .item(xlInsideHorizontal).Weight = xlThin
        End With

        On Error Resume Next
        wsRep.Activate
        wsRep.Range("A3").Select
        With wsRep.parent.Windows(1)
            .FreezePanes = False
            .SplitRow = 0: .SplitColumn = 0
            .FreezePanes = True
        End With
        On Error GoTo 0
    End If

    wsValores.parent.Close saveChanges:=False
End Sub

Private Sub ProcesarEjecucionesPorMes_SinPivot_Sueldos( _
    ByVal wsRep As Worksheet, _
    ByVal firstRow As Long, _
    ByVal lastRow As Long, _
    ByRef fechaReporte As Date, _
    ByVal rowByKey As Object, _
    ByRef wbOrigen As Workbook)

    If wsRep Is Nothing Or lastRow < firstRow Then Exit Sub
    If rowByKey Is Nothing Then Exit Sub

    Dim carpeta As String, ultPath As String
    carpeta = PathEjecuciones()
    ultPath = UltimoExcelPorCreacion(carpeta, 15#)
    If Len(ultPath) = 0 Then Exit Sub

    fechaReporte = FileDateTime(ultPath)

    Dim wb As Workbook, ws As Worksheet, rng As Range, h As Object
    Set wb = AbrirLigero(ultPath, True)
    Set wbOrigen = wb
    Set ws = wb.Sheets(1)

    Dim inact As VbMsgBoxResult: inact = ResolverProcesarInactivas(REPORTE_SUELDOS)

    Set rng = RangoDatosTight(ws, 1, 1)
    If rng Is Nothing Then wb.Close False: Exit Sub
    Set h = HeaderMapCached(ws, 1)

    Dim cPG As Long, cSpg As Long, cAux As Long, cRubro As Long
    Dim cFecha As Long, cImp As Long, cEstado As Long
    cPG = FirstHdr(h, Array("PG CÓDIGO NUMÉRICO", "PG CODIGO NUMERICO", PF_PG_NUM, PF_PG))
    cSpg = FirstHdr(h, Array("SPG CÓDIGO NUMÉRICO", "SPG CODIGO NUMERICO", PF_SPG_NUM, PF_SPG))
    cAux = FirstHdr(h, Array("R. AUX CÓDIGO NUMÉRICO", "RUBRO AUX", "RUBRO AUXILIAR", "R. AUX"))
    cRubro = FirstHdr(h, Array("RUBRO CÓDIGO NUMÉRICO", "RUBRO CODIGO NUMERICO", "RUBRO"))
    cFecha = FirstHdr(h, Array("FECHA VALOR", "FECHA DE VALOR", "FECHA"))
    cImp = FirstHdr(h, Array("IMPORTE MONEDA NACIONAL", "IMPORTE", "MONTO"))
    cEstado = FirstHdr(h, Array("ESTADO"))

    If cPG * cSpg * cAux * cFecha * cImp = 0 Then wb.Close False: Exit Sub
    Integridad_MarcarFuente "Ejecuciones"

    Dim rPG As Long, rSPG As Long, raux As Long, rF As Long, rI As Long
    Dim rEst As Long, rRub As Long
    rPG = cPG - rng.Column + 1
    rSPG = cSpg - rng.Column + 1
    raux = cAux - rng.Column + 1
    rF = cFecha - rng.Column + 1
    rI = cImp - rng.Column + 1
    If cEstado > 0 Then rEst = cEstado - rng.Column + 1
    If cRubro > 0 Then rRub = cRubro - rng.Column + 1

    Dim n As Long: n = rng.Rows.count
    If n < 2 Then wb.Close False: Exit Sub

    Dim A_PG, A_SPG, A_Aux, A_F, A_I, A_E, A_Rubro
    A_PG = rng.Columns(rPG).Value2
    A_SPG = rng.Columns(rSPG).Value2
    A_Aux = rng.Columns(raux).Value2
    A_F = rng.Columns(rF).Value2
    A_I = rng.Columns(rI).Value2
    If rEst > 0 Then A_E = rng.Columns(rEst).Value2
    If rRub > 0 Then A_Rubro = rng.Columns(rRub).Value2

    Dim out() As Double
    ReDim out(1 To (lastRow - firstRow + 1), 1 To 12)

    Dim r As Long, k As String, mm As Long, rr As Long, ok As Boolean
    Dim importe As Double, sourceMapped As Boolean
    Dim rubroVal As Variant
    For r = 2 To n
        ok = True
        If rEst > 0 Then ok = (inact = vbYes) Or (CStr(A_E(r, 1)) = ITEM_ACTIVA)
        If ok And (rEst > 0) Then
            If DebeExcluirRegistroSueldos(A_E(r, 1), A_F(r, 1)) Then ok = False
        End If
        If Not ok Then GoTo NextRow

        If rRub > 0 Then
            rubroVal = A_Rubro(r, 1)
        Else
            rubroVal = ""
        End If
        If IsRegistroSueldos(A_PG(r, 1), A_SPG(r, 1), rubroVal) Then
            mm = TryGetMonth(A_F(r, 1))
            If mm < 1 Or mm > 12 Then
                Integridad_RegistrarProblema "Sueldos/Ejecuciones fila " & _
                    CStr(rng.row + r - 1) & ": fecha o mes invalido [" & _
                    SafeShow(A_F(r, 1)) & "]"
                GoTo NextRow
            End If
            k = SueldosKey(A_PG(r, 1), A_SPG(r, 1), A_Aux(r, 1))
            sourceMapped = (Len(k) > 0 And rowByKey.Exists(k))
            If Not Integridad_RegistrarFuenteSegura( _
                INTEGRITY_PRIMARY_SHEET, "Ejecuciones", Integridad_MesHeader(mm), _
                A_I(r, 1), sourceMapped, _
                IIf(Len(k) = 0, "CLAVE_VACIA", k), _
                "Sueldos/Ejecuciones fila " & CStr(rng.row + r - 1)) Then
                GoTo NextRow
            End If
            If sourceMapped Then
                rr = rowByKey(k)
                importe = CDblFast(A_I(r, 1))
                out(rr, mm) = out(rr, mm) + importe
            End If
        End If
NextRow:
    Next r

    wsRep.Range(wsRep.Cells(firstRow, 3), wsRep.Cells(lastRow, 14)).Value2 = out

    With wsRep.Range("A1:B1")
        .Merge
        .Value2 = "Fecha de reporte: " & Format(fechaReporte, "dd/mm/yyyy")
        .HorizontalAlignment = xlLeft
        .VerticalAlignment = xlCenter
        .Font.Size = 11
    End With

    On Error Resume Next
    wsRep.Range("A1").Characters(1, 18).Font.Bold = True
    On Error GoTo 0

    wb.Close False
End Sub

Private Sub ProcesarCompromisosAcumulado_SinPivot_Sueldos( _
    ByVal wsRep As Worksheet, _
    ByVal firstRow As Long, _
    ByVal lastRow As Long, _
    ByRef fechaComp As Date, _
    ByVal rowByKey As Object, _
    ByRef wbOrigen As Workbook)

    If wsRep Is Nothing Or lastRow < firstRow Then Exit Sub
    If rowByKey Is Nothing Then Exit Sub

    Dim carpeta As String, ultPath As String
    carpeta = PathCompromisos()
    ultPath = UltimoExcelPorCreacion(carpeta, 15#)
    If Len(ultPath) = 0 Then Exit Sub

    fechaComp = FileDateTime(ultPath)

    Dim wb As Workbook, ws As Worksheet, rng As Range, h As Object
    Set wb = AbrirLigero(ultPath, True)
    Set wbOrigen = wb
    Set ws = wb.Sheets(1)

    Dim inact As VbMsgBoxResult: inact = ResolverProcesarInactivas(REPORTE_SUELDOS)

    Set rng = RangoDatosTight(ws, 1, 1)
    If rng Is Nothing Then wb.Close False: Exit Sub
    Set h = HeaderMapCached(ws, 1)

    Dim cPG As Long, cSpg As Long, cAux As Long, cImp As Long, cEstado As Long, cRubro As Long, cFecha As Long
    cPG = FirstHdr(h, Array("PG CÓDIGO NUMÉRICO", "PG CODIGO NUMERICO", PF_PG_NUM, PF_PG))
    cSpg = FirstHdr(h, Array("SPG CÓDIGO NUMÉRICO", "SPG CODIGO NUMERICO", PF_SPG_NUM, PF_SPG))
    cAux = FirstHdr(h, Array("R. AUX CÓDIGO NUMÉRICO", "RUBRO AUX", "RUBRO AUXILIAR", "R. AUX"))
    cImp = FirstHdr(h, Array("IMPORTE MONEDA NACIONAL", "IMPORTE", "MONTO"))
    cEstado = FirstHdr(h, Array("ESTADO"))
    cRubro = FirstHdr(h, Array("RUBRO CÓDIGO NUMÉRICO", "RUBRO CODIGO NUMERICO", "RUBRO"))
    cFecha = FirstHdr(h, Array("FECHA VALOR", "FECHA DE VALOR", "FECHA"))

    If cPG * cSpg * cAux * cImp * cFecha = 0 Then wb.Close False: Exit Sub
    Integridad_MarcarFuente "Compromisos"

    Dim rPG As Long, rSPG As Long, raux As Long, rI As Long, rE As Long, rRub As Long, rF As Long
    rPG = cPG - rng.Column + 1
    rSPG = cSpg - rng.Column + 1
    raux = cAux - rng.Column + 1
    rI = cImp - rng.Column + 1
    rF = cFecha - rng.Column + 1
    If cEstado > 0 Then rE = cEstado - rng.Column + 1
    If cRubro > 0 Then rRub = cRubro - rng.Column + 1

    Dim n As Long: n = rng.Rows.count
    If n < 2 Then wb.Close False: Exit Sub

    Dim A_PG, A_SPG, A_Aux, A_I, A_E, A_Rubro, A_F
    A_PG = rng.Columns(rPG).Value2
    A_SPG = rng.Columns(rSPG).Value2
    A_Aux = rng.Columns(raux).Value2
    A_I = rng.Columns(rI).Value2
    A_F = rng.Columns(rF).Value2
    If rE > 0 Then A_E = rng.Columns(rE).Value2
    If rRub > 0 Then A_Rubro = rng.Columns(rRub).Value2

    Dim out() As Double
    ReDim out(1 To (lastRow - firstRow + 1), 1 To 1)

    Dim r As Long, k As String, rr As Long, ok As Boolean
    Dim mm As Long, importe As Double, sourceMapped As Boolean
    Dim rubroVal As Variant
    For r = 2 To n
        ok = True
        If rE > 0 Then ok = (inact = vbYes) Or (CStr(A_E(r, 1)) = ITEM_ACTIVA)
        If ok And (rE > 0) Then
            If DebeExcluirRegistroSueldos(A_E(r, 1), A_F(r, 1)) Then ok = False
        End If
        If Not ok Then GoTo NextComp

        If rRub > 0 Then
            rubroVal = A_Rubro(r, 1)
        Else
            rubroVal = ""
        End If
        If IsRegistroSueldos(A_PG(r, 1), A_SPG(r, 1), rubroVal) Then
            mm = TryGetMonth(A_F(r, 1))
            If mm < 1 Or mm > 12 Then
                Integridad_RegistrarProblema "Sueldos/Compromisos fila " & _
                    CStr(rng.row + r - 1) & ": fecha o mes invalido [" & _
                    SafeShow(A_F(r, 1)) & "]"
                GoTo NextComp
            End If
            k = SueldosKey(A_PG(r, 1), A_SPG(r, 1), A_Aux(r, 1))
            sourceMapped = (Len(k) > 0 And rowByKey.Exists(k))
            If Not Integridad_RegistrarFuenteSegura( _
                INTEGRITY_PRIMARY_SHEET, "Compromisos", "Comprometido", _
                A_I(r, 1), sourceMapped, _
                IIf(Len(k) = 0, "CLAVE_VACIA", k), _
                "Sueldos/Compromisos fila " & CStr(rng.row + r - 1)) Then
                GoTo NextComp
            End If
            If sourceMapped Then
                rr = rowByKey(k)
                importe = CDblFast(A_I(r, 1))
                out(rr, 1) = out(rr, 1) + importe
            End If
        End If
NextComp:
    Next r

    wsRep.Range(wsRep.Cells(firstRow, 17), wsRep.Cells(lastRow, 17)).Value2 = out

    wb.Close False
End Sub
Private Sub Paso5_FinYGuardar_Sueldos( _
    ByVal wsRep As Worksheet, _
    ByVal firstRow As Long, _
    ByVal lastRow As Long, _
    ByVal fechaReporte As Date, _
    ByVal arrAsignado As Variant, _
    ByVal mesCerrado As Long, _
    ByVal anioProyeccion As Long)

    If wsRep Is Nothing Or lastRow < firstRow Then Exit Sub

    If fechaReporte <= 0 Then fechaReporte = Date

    Dim n As Long: n = lastRow - firstRow + 1
    If n <= 0 Then Exit Sub

    Dim arrMes, arrComp
    arrMes = wsRep.Range(wsRep.Cells(firstRow, 3), wsRep.Cells(lastRow, 14)).Value2
    arrComp = wsRep.Range(wsRep.Cells(firstRow, 17), wsRep.Cells(lastRow, 17)).Value2

    Dim arrAcum(), arrAcVsComp(), arrPEjec()
    ReDim arrAcum(1 To n, 1 To 1)
    ReDim arrAcVsComp(1 To n, 1 To 1)
    ReDim arrPEjec(1 To n, 1 To 1)

    Dim i As Long, j As Long
    Dim asignado As Double, acum As Double, comp As Double
    Dim totalAsignado As Double, totalAcum As Double

    For i = 1 To n
        acum = 0
        For j = 1 To 12
            If IsNumeric(arrMes(i, j)) Then acum = acum + CDbl(arrMes(i, j))
        Next j
        arrAcum(i, 1) = acum
        comp = 0
        If IsNumeric(SafeArrVal(arrComp, i, 1)) Then comp = CDbl(SafeArrVal(arrComp, i, 1))
        arrAcVsComp(i, 1) = acum - comp

        asignado = 0
        If Not IsEmpty(arrAsignado) Then
            On Error Resume Next
            asignado = arrAsignado(i)
            On Error GoTo 0
        End If
        totalAsignado = totalAsignado + asignado
        totalAcum = totalAcum + acum

        If asignado <> 0 Then
            arrPEjec(i, 1) = acum / asignado
        Else
            arrPEjec(i, 1) = 0
        End If
    Next i

    wsRep.Range(wsRep.Cells(firstRow, 15), wsRep.Cells(lastRow, 15)).Value2 = arrAcum
    wsRep.Range(wsRep.Cells(firstRow, 18), wsRep.Cells(lastRow, 18)).Value2 = arrAcVsComp
    Dim hRep As Object: Set hRep = HeaderMapCached(wsRep, 2)
    Dim colPct As Long
    colPct = hdr(hRep, "% Ejecutado")
    If colPct < 1 Then colPct = hdr(hRep, "% Ejec")
    If colPct < 1 Then colPct = wsRep.Cells(2, wsRep.Columns.count).End(xlToLeft).Column

    wsRep.Range(wsRep.Cells(firstRow, colPct), wsRep.Cells(lastRow, colPct)).Value2 = arrPEjec
    OcultarColumnasComprometido wsRep, 2

    With wsRep
        .Range(.Cells(firstRow, 15), .Cells(lastRow, 19)).NumberFormat = "#,##0"
        .Range(.Cells(firstRow, colPct), .Cells(lastRow, colPct)).NumberFormat = "0.00%"
    End With

    Dim filaTot As Long
    On Error Resume Next
    filaTot = wsRep.names("FilaTotales").RefersToRange.row
    On Error GoTo 0

    If filaTot >= firstRow Then
        wsRep.Range(wsRep.Cells(filaTot, 15), wsRep.Cells(filaTot, colPct)).Calculate
        If totalAsignado <> 0 Then
            wsRep.Cells(filaTot, colPct).Value2 = totalAcum / totalAsignado
        Else
            wsRep.Cells(filaTot, colPct).Value2 = 0
        End If
        wsRep.Range(wsRep.Cells(filaTot, colPct), wsRep.Cells(filaTot, colPct)).NumberFormat = "0.00%"
    End If

    RecalcularFilaTotales wsRep

    With wsRep.Range("A1:B1")
        .Merge
        .Value2 = "Fecha de reporte: " & Format(fechaReporte, "dd/mm/yyyy")
        .HorizontalAlignment = xlLeft
        .VerticalAlignment = xlCenter
        .Font.Size = 11
    End With

    On Error Resume Next
    wsRep.Range("A1").Characters(1, 18).Font.Bold = True
    On Error GoTo 0

    AgregarCuadroResumenEjecucion_Sueldos wsRep, firstRow, lastRow, fechaReporte

    Proy_AgregarSueldos wsRep, firstRow, lastRow, mesCerrado, anioProyeccion
    GuardarReporteSueldos wsRep, fechaReporte
End Sub

Private Sub AgregarCuadroResumenEjecucion_Sueldos( _
    wsRep As Worksheet, _
    ByVal firstRow As Long, _
    ByVal lastRow As Long, _
    ByVal fechaReporte As Date)

    If wsRep Is Nothing Then Exit Sub
    If lastRow < firstRow Then Exit Sub

    Dim anio As Long, inicioAnio As Date, inicioSig As Date
    Dim diasTot As Long, diasTrans As Long, pctLineal As Double
    anio = Year(fechaReporte)
    inicioAnio = DateSerial(anio, 1, 1)
    inicioSig = DateSerial(anio + 1, 1, 1)
    diasTot = inicioSig - inicioAnio
    diasTrans = DateDiff("d", inicioAnio, fechaReporte) + 1
    If diasTot <= 0 Then Exit Sub
    pctLineal = diasTrans / diasTot

    Dim filaTot As Long
    On Error Resume Next
    filaTot = wsRep.names("FilaTotales").RefersToRange.row
    On Error GoTo 0
    If filaTot < firstRow Then Exit Sub

    Dim hRep As Object: Set hRep = HeaderMapCached(wsRep, 2)
    Dim colPct As Long
    colPct = hdr(hRep, "% Ejecutado")
    If colPct < 1 Then colPct = hdr(hRep, "% Ejec")
    If colPct < 1 Then colPct = wsRep.Cells(2, wsRep.Columns.count).End(xlToLeft).Column

    Dim c0 As Long
    c0 = Application.Max(1, colPct - 2)

    Dim r0 As Long
    r0 = filaTot + 2

    With wsRep
        .Range(.Cells(r0 + 0, c0), .Cells(r0 + 0, c0 + 1)).Merge
        .Range(.Cells(r0 + 1, c0), .Cells(r0 + 1, c0 + 1)).Merge
        .Range(.Cells(r0 + 2, c0), .Cells(r0 + 2, c0 + 1)).Merge

        .Cells(r0 + 0, c0).Value2 = "Ejec. lineal"
        .Cells(r0 + 1, c0).Value2 = "Ejec. real"
        .Cells(r0 + 2, c0).Value2 = "Diferencia"

        .Cells(r0 + 0, colPct).Value2 = pctLineal
        .Cells(r0 + 1, colPct).formula = "=" & .Cells(filaTot, colPct).Address(False, False)
        .Cells(r0 + 2, colPct).formula = "=" & .Cells(r0 + 0, colPct).Address(False, False) & "-" & .Cells(r0 + 1, colPct).Address(False, False)

        .Range(.Cells(r0, colPct), .Cells(r0 + 2, colPct)).NumberFormat = "0.00%"

        With .Range(.Cells(r0, c0), .Cells(r0 + 2, colPct))
            .Font.name = "Calibri": .Font.Size = 10
            .Borders(xlEdgeLeft).Weight = xlThin
            .Borders(xlEdgeTop).Weight = xlThin
            .Borders(xlEdgeBottom).Weight = xlThin
            .Borders(xlEdgeRight).Weight = xlThin
            .Borders(xlInsideVertical).Weight = xlThin
            .Borders(xlInsideHorizontal).Weight = xlThin
        End With
        .Range(.Cells(r0, c0), .Cells(r0 + 2, c0 + 1)).Interior.Color = RGB(230, 230, 230)

        Dim rngE As Range, celLinea As Range
        Dim idx As Long, fc As FormatCondition, fml As String
        Set celLinea = .Cells(r0, colPct)
        Set rngE = .Range(.Cells(firstRow, colPct), .Cells(lastRow, colPct))

        If rngE.FormatConditions.count > 0 Then
            For idx = rngE.FormatConditions.count To 1 Step -1
                On Error Resume Next
                fml = rngE.FormatConditions(idx).Formula1
                On Error GoTo 0
                If InStr(1, fml, celLinea.Address(True, True), vbTextCompare) > 0 Then
                    rngE.FormatConditions(idx).Delete
                End If
            Next idx
        End If

        Set fc = rngE.FormatConditions.Add(Type:=xlExpression, _
            Formula1:="=" & rngE.Cells(1, 1).Address(False, False) & ">" & celLinea.Address(True, True))
        fc.StopIfTrue = False
        fc.Interior.Color = RGB(255, 192, 0)
    End With
End Sub

Private Sub AutoFitSueldos(ByVal ws As Worksheet)
    If ws Is Nothing Then Exit Sub

    Dim lastRow As Long
    lastRow = ws.Cells(ws.Rows.count, 1).End(xlUp).row
    If lastRow < 2 Then Exit Sub

    Dim hadTitulo As Boolean, hadEjec As Boolean
    Dim txtTitulo As String, txtEjec As String
    Dim rngTitulo As Range, rngEjec As Range

    Set rngTitulo = ws.Range("A1:B1")
    Set rngEjec = ws.Range("C1:N1")

    If rngTitulo.MergeCells Then
        hadTitulo = True
        txtTitulo = rngTitulo(1, 1).Value2
        rngTitulo.UnMerge
    End If

    If rngEjec.MergeCells Then
        hadEjec = True
        txtEjec = rngEjec(1, 1).Value2
        rngEjec.UnMerge
    End If

    Dim lastCol As Long
    lastCol = ws.Cells(2, ws.Columns.count).End(xlToLeft).Column
    If lastCol < 1 Then Exit Sub

    With ws.Range(ws.Cells(2, 1), ws.Cells(lastRow, lastCol))
        .WrapText = False
        .Columns.AutoFit
    End With

    If ws.Columns(1).ColumnWidth < Len(ws.Cells(2, 1).Value2) + 2 Then
        ws.Columns(1).ColumnWidth = Len(ws.Cells(2, 1).Value2) + 2
    End If

    If hadEjec Then
        With ws.Range("C1:N1")
            .Merge
            .Value2 = txtEjec
            .HorizontalAlignment = xlCenter
            .VerticalAlignment = xlCenter
            .Font.Bold = True
            .Font.Size = 11
            .Interior.Color = RGB(200, 200, 200)
            .Borders.Weight = xlThin
        End With
    End If

    If hadTitulo Then
        With ws.Range("A1:B1")
            .Merge
            .Value2 = txtTitulo
            .HorizontalAlignment = xlLeft
            .VerticalAlignment = xlCenter
            .Font.Bold = True
            .Font.Size = 11
        End With
    End If
End Sub

Private Sub GuardarReporteSueldos(wsRep As Worksheet, ByVal fechaReporte As Date)
    If wsRep Is Nothing Then Exit Sub
    Dim t0 As Double: t0 = Timer

    Dim wb As Workbook: Set wb = wsRep.parent
    Dim base As String: base = PathReportesGenerados()
    Dim rutaMes As String: rutaMes = base & Format(fechaReporte, "mm-yyyy") & "\"
    EnsureFolder base
    EnsureFolder rutaMes

    AutoFitSueldos wsRep

    Dim hRep As Object: Set hRep = HeaderMapCached(wsRep, 2)
    Dim colPct As Long
    colPct = hdr(hRep, "% Ejecutado")
    If colPct < 1 Then colPct = hdr(hRep, "% Ejec")
    If colPct < 1 Then colPct = wsRep.Cells(2, wsRep.Columns.count).End(xlToLeft).Column

    Dim lastDataRow As Long
    lastDataRow = wsRep.Cells(wsRep.Rows.count, 1).End(xlUp).row

    With wsRep
        .Range(.Cells(3, colPct), .Cells(lastDataRow, colPct)).NumberFormat = "0.00%"
    End With

    Dim wsLog As Worksheet
    On Error Resume Next
    Set wsLog = wb.Sheets("Log")
    On Error GoTo 0
    If Not wsLog Is Nothing Then FormatearHojaLog wsLog

    On Error Resume Next
    If wsRep.Index <> 1 Then wsRep.Move Before:=wb.Sheets(1)
    On Error GoTo 0
    wsRep.Activate

    On Error Resume Next
    With wsRep.parent.Windows(1)
        .FreezePanes = False
        .SplitRow = 0: .SplitColumn = 0
    End With
    wsRep.Range("A3").Select
    With wsRep.parent.Windows(1)
        .FreezePanes = True
    End With
    On Error GoTo 0

    Dim nombre As String
    nombre = NombreArchivoReporteSeguimiento("Reporte_Sueldos", fechaReporte, ".xlsx")

    Application.DisplayAlerts = False
    SaveReportWorkbook wb, rutaMes & nombre, "Sueldos", "Sueldos"
    Application.DisplayAlerts = True

    LogAdd "GUARDAR", "Sueldos", rutaMes & nombre & " | Tiempo=" & DuracionTexto(Timer - t0)

    On Error Resume Next
    wsRep.Activate
    On Error GoTo 0

    wb.Close saveChanges:=False
    Set gLogBook = Nothing
End Sub
'========================================================
' REPORTE DE DESTAJOS (R.Aux = 42112)
'   - Clave de fila: UE (código 4 dgitos)
'   - Cupos: archivo Cupos Destajos, clave UE
'   - Columnas (fila 2):
'     R. Aux | Descripcin R.Aux. | UE (texto) | UE | Asignado | Cupo |
'     Ene..Dic | Acumulado | Afectado | Comprometido | Comp. no liq. |
'     Saldo | % Ejecutado | % Comp
'========================================================

' --- Ruta CUPOS Destajos ---
Public Function PathCuposDestajos() As String
    On Error Resume Next

    Dim base As String: base = SP_Base()
    Dim root As String: root = ThisWorkbook.path
    Dim cand As Variant, p As Variant

    cand = Array( _
        RutaAlias("Cupo_Destajos"), _
        RutaAlias("Cupos\Destajos\Cupos DESTAJOS.xlsx"), _
        RutaAlias("Cupos\Cupos DESTAJOS.xlsx"), _
        CombinePathsStrict(base, "Cupos\Destajos\Cupos DESTAJOS.xlsx"), _
        CombinePathsStrict(base, "Cupos\Cupos DESTAJOS.xlsx"), _
        CombinePathsStrict(base, "DatosDescargados\Cupos\Destajos\Cupos DESTAJOS.xlsx"), _
        CombinePathsStrict(root, "Cupos\Destajos\Cupos DESTAJOS.xlsx"), _
        CombinePathsStrict(root, "DatosDescargados\Cupos\Destajos\Cupos DESTAJOS.xlsx") _
    )
    For Each p In cand
        If Len(CStr(p)) > 0 Then
            If Len(Dir$(CStr(p))) > 0 Then
                PathCuposDestajos = CStr(p)
                Exit Function
            End If
        End If
    Next p
    PathCuposDestajos = ""

End Function

Private Sub IncorporarClavesCupos_Destajos( _
    ByVal dict As Object, _
    ByVal rutaCupos As String)

    Dim wb As Workbook, ws As Worksheet, rng As Range
    On Error GoTo EH

    If dict Is Nothing Then Exit Sub
    If Len(rutaCupos) = 0 Then Exit Sub
    If Len(Dir$(rutaCupos)) = 0 Then Exit Sub

    Set wb = AbrirLigero(rutaCupos, True)
    If wb Is Nothing Then
        On Error Resume Next
        Set wb = Workbooks.Open(fileName:=rutaCupos, readOnly:=True)
        On Error GoTo EH
    End If
    If wb Is Nothing Then Exit Sub

    For Each ws In wb.Worksheets
        Set rng = RangoDatosTight(ws, 1, 1)
        If Not rng Is Nothing Then Exit For
    Next ws
    If rng Is Nothing Then GoTo FIN

    ' El archivo oficial tiene dos columnas llamadas UE: la primera conserva
    ' la etiqueta descriptiva y la segunda contiene el codigo que forma la clave.
    Dim cUEEtiqueta As Long, cUECodigo As Long, col As Long, topRow As Long
    Dim head As String
    topRow = rng.row
    For col = rng.Column To rng.Column + rng.Columns.count - 1
        head = UCase$(Trim$(CStr(ws.Cells(topRow, col).Value2)))
        If head = "UE" Then
            If cUEEtiqueta = 0 Then
                cUEEtiqueta = col
            ElseIf cUECodigo = 0 Then
                cUECodigo = col
            End If
        End If
    Next col
    If cUECodigo = 0 Then cUECodigo = cUEEtiqueta
    If cUECodigo = 0 Then GoTo FIN

    Dim lastV As Long, r As Long, k As String, ueLabel As String
    Dim vals As Variant, agregadas As Long
    lastV = ws.Cells(ws.Rows.count, cUECodigo).End(xlUp).row
    For r = topRow + 1 To lastV
        k = NormalizeUE(ws.Cells(r, cUECodigo).Value2)
        If Len(k) > 0 And Not dict.Exists(k) Then
            ueLabel = NzS(ws.Cells(r, cUEEtiqueta).Value2)
            If Len(ueLabel) = 0 Then ueLabel = k
            vals = Array("42112", "Destajo", ueLabel, k, 0#, 0#)
            dict.Add k, vals
            agregadas = agregadas + 1
        End If
    Next r
    LogAdd "CUPOS_DESTAJOS", "Union de claves", _
        "Claves agregadas desde Cupos=" & CStr(agregadas)

FIN:
    If Not wb Is Nothing Then wb.Close saveChanges:=False
    Exit Sub

EH:
    LogAdd "ERROR", "IncorporarClavesCupos_Destajos", _
        Err.Number & " - " & Err.Description
    Resume FIN
End Sub

Private Function CrearValoresDestajos_SinPivot( _
    ByVal wsSrc As Worksheet, _
    Optional ByVal rutaCupos As String = "") As Worksheet
Dim rng As Range, h As Object
Dim wb As Workbook, wsOut As Worksheet
Dim cAux As Long, cDescAux As Long
Dim cUE As Long, cUEtxt As Long, cAsig As Long, cAfec As Long
Dim A_Aux, A_Desc, A_UE, A_UEtxt, A_Asig, A_Afec
Dim dict As Object, r As Long, n As Long, k As String, vals As Variant


If wsSrc Is Nothing Then Exit Function


Set rng = RangoDatosTight(wsSrc, 1, 1): If rng Is Nothing Then Exit Function
Set h = HeaderMapCached(wsSrc, 1)


cAux = FirstHdr(h, Array("R. AUX CÓDIGO NUMÉRICO", "R. AUX CODIGO NUMERICO", "R. Aux", "Rubro Auxiliar"))
cDescAux = FirstHdr(h, Array("Descripcin R.Aux.", "Descripcion R.Aux.", "Descripcin R.Aux", "Descripcin R.Aux."))
cUE = FirstHdr(h, Array("UE", "UE (código)", "UE Código numérico", "UE Código numerico", _
                         "UE Código numérico", "UE Código numerico"))
cUEtxt = FirstHdr(h, Array("UE (texto)", "UE Descripcin", "UE Descripcion"))
cAsig = FirstHdr(h, Array("Asignado", "Suma de Asignado"))
cAfec = FirstHdr(h, Array("Afectado", "Suma de Afectado", "Afectado Moneda Nacional"))


If cAux * cUE * cAsig = 0 Then Exit Function
Integridad_MarcarFuente "AsignadosGastos"


A_Aux = rng.Columns(cAux - rng.Column + 1).Value2
If cDescAux > 0 Then A_Desc = rng.Columns(cDescAux - rng.Column + 1).Value2
A_UE = rng.Columns(cUE - rng.Column + 1).Value2
If cUEtxt > 0 Then A_UEtxt = rng.Columns(cUEtxt - rng.Column + 1).Value2
A_Asig = rng.Columns(cAsig - rng.Column + 1).Value2
If cAfec > 0 Then A_Afec = rng.Columns(cAfec - rng.Column + 1).Value2


n = rng.Rows.count: If n < 2 Then Exit Function
Set dict = CreateObject("Scripting.Dictionary"): dict.CompareMode = vbTextCompare


Dim descAux As String, sUE As String, ueLabel As String, asigV As Double
Dim sourceMapped As Boolean, asigOk As Boolean, afecOk As Boolean
For r = 2 To n
If AuxMatchDestajos(A_Aux(r, 1)) Then
sUE = NormalizeUE(A_UE(r, 1))
sourceMapped = (Len(sUE) > 0)
asigOk = Integridad_RegistrarFuenteSegura( _
    INTEGRITY_PRIMARY_SHEET, "AsignadosGastos", "Asignado", _
    A_Asig(r, 1), sourceMapped, _
    IIf(sourceMapped, sUE, "CLAVE_VACIA"), _
    "Destajos/Asignados fila " & CStr(rng.row + r - 1))
afecOk = False
If cAfec > 0 Then
    afecOk = Integridad_RegistrarFuenteSegura( _
        INTEGRITY_PRIMARY_SHEET, "AsignadosGastos", "Afectado", _
        A_Afec(r, 1), sourceMapped, _
        IIf(sourceMapped, sUE, "CLAVE_VACIA"), _
        "Destajos/Asignados fila " & CStr(rng.row + r - 1))
End If
If Not sourceMapped Then GoTo NextR


If cDescAux > 0 Then descAux = CStr(A_Desc(r, 1)) Else descAux = "Destajo"
If cUEtxt > 0 Then ueLabel = CStr(A_UEtxt(r, 1)) Else ueLabel = ""
If Len(ueLabel) = 0 Then ueLabel = sUE


k = sUE
If Not dict.Exists(k) Then dict.Add k, Array("42112", descAux, ueLabel, sUE, 0#, 0#)


vals = dict(k)
If asigOk Then
asigV = CDblFast(A_Asig(r, 1))
vals(4) = vals(4) + asigV ' Asignado
End If
If cAfec > 0 And afecOk Then vals(5) = vals(5) + CDblFast(A_Afec(r, 1)) ' Afectado (opcional)
If Len(Trim$(descAux)) > 0 Then vals(1) = descAux
If Len(Trim$(ueLabel)) > 0 Then vals(2) = ueLabel
dict(k) = vals
End If
NextR:
Next r


' La grilla debe admitir toda UE informada en Cupos, aunque Asignados no tenga
' una fila para ella. Esas claves nacen con Asignado/Afectado en cero y luego
' reciben Cupo, Ejecuciones y Compromisos por el mismo codigo normalizado.
IncorporarClavesCupos_Destajos dict, rutaCupos


Set wb = wsSrc.parent
On Error Resume Next: Application.DisplayAlerts = False: wb.Sheets("ValoresDestajos").Delete: Application.DisplayAlerts = True: On Error GoTo 0
Set wsOut = wb.Sheets.Add: wsOut.name = "ValoresDestajos"
wsOut.Columns("A").NumberFormat = "@"
wsOut.Range("A1:F1").Value2 = Array("Rubro Auxiliar", "Descripcin R.Aux.", "UE (texto)", "UE", "Asignado", "Afectado")


If dict.count > 0 Then
Dim out() As Variant, keys As Variant, i As Long
keys = dict.keys
ReDim out(1 To dict.count, 1 To 6)
For i = 0 To dict.count - 1
vals = dict(keys(i))
out(i + 1, 1) = vals(0)
out(i + 1, 2) = vals(1)
out(i + 1, 3) = vals(2)
out(i + 1, 4) = vals(3)
out(i + 1, 5) = vals(4)
out(i + 1, 6) = vals(5)
Next i
wsOut.Range("A2").Resize(dict.count, 6).Value2 = out
End If


Set CrearValoresDestajos_SinPivot = wsOut
End Function

' --- PASO 1: abrir Asignados y construir ValoresDestajos ---
Private Sub Paso1_PrepararDatosBase_Destajos(ByRef wsValores As Worksheet, _
    Optional ByRef wbAsignados As Workbook, _
    Optional ByVal rutaCupos As String = "")
    Dim wsSrc As Worksheet
    Set wsValores = Nothing
    If Not wbAsignados Is Nothing Then
        Set wsSrc = wbAsignados.Worksheets(1)
    Else
        Set wsSrc = AbrirUltimoAsignado()
        If wsSrc Is Nothing Then Exit Sub
        Set wbAsignados = wsSrc.parent
    End If
    Set wsValores = CrearValoresDestajos_SinPivot(wsSrc, rutaCupos)
End Sub

' --- PASO 2: crear el libro de reporte y volcar Asignados ---
Private Sub Paso2_CrearReporte_Destajos( _
    ByVal wsValores As Worksheet, _
    ByRef wsRep As Worksheet, _
    ByRef firstRow As Long, _
    ByRef lastRow As Long, _
    ByVal wb As Workbook)

    If wsValores Is Nothing Then Exit Sub
    Set wsRep = wb.Sheets(1)
    wsRep.name = "Destajos"

    Dim headers
    headers = Array( _
        "R. Aux", "Descripción R.Aux.", "UE", "Cod UE", "Asignado", "Cupo", _
        "Ene", "Feb", "Mar", "Abr", "May", "Jun", "Jul", "Ago", "Set", "Oct", "Nov", "Dic", _
        "Acumulado", "Afectado", "Comp. no liq.", "Saldo", "% Ejecutado" _
    )

    Dim i As Long, totalCols As Long
    For i = LBound(headers) To UBound(headers)
        wsRep.Cells(2, i + 1).Value2 = FixAccentsString(headers(i))
    Next i
    totalCols = UBound(headers) + 1
    wsRep.Columns(1).NumberFormat = "@"

    With wsRep.Range("A1:C1")
        .Merge
        .Value2 = FixAccentsString("Fecha de reporte: (se definir en PASO 3/5)")
        .HorizontalAlignment = xlLeft
        .VerticalAlignment = xlCenter
        .Font.Size = 11
    End With
    On Error Resume Next
    wsRep.Range("A1").Characters(1, 18).Font.Bold = True
    On Error GoTo 0

    With wsRep.Range(wsRep.Cells(2, 1), wsRep.Cells(2, totalCols))
        .Font.Bold = True
        .Font.Size = 11
        .Interior.Color = RGB(184, 204, 228)
        .Borders.Weight = xlThin
    End With
    With wsRep.Range(wsRep.Cells(1, 7), wsRep.Cells(1, 18))
        .Merge
        .Value2 = FixAccentsString("EJECUTADO")
        .Font.Bold = True
        .Font.Size = 11
        .Interior.Color = RGB(200, 200, 200)
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
        .Borders.Weight = xlThin
    End With
    wsRep.Range(wsRep.Cells(2, 7), wsRep.Cells(2, 18)).HorizontalAlignment = xlCenter

    firstRow = 3

    ' === Mapear columnas de la hoja ValoresDestajos ===
    Dim h As Object: Set h = HeaderMapCached(wsValores, 1)
    Dim cAux As Long, cDesc As Long, cUEtxt As Long, cUE As Long, cAsig As Long, cAfec As Long
    cAux = hdr(h, "RUBRO AUXILIAR")
    cDesc = FirstHdr(h, Array("DESCRIPCIN R.AUX.", "DESCRIPCION R.AUX."))
    cUEtxt = FirstHdr(h, Array("UE (TEXTO)", "UE DESCRIPCIN", "UE DESCRIPCION"))
    cUE = hdr(h, "UE")
    cAsig = hdr(h, "ASIGNADO")
    cAfec = hdr(h, "AFECTADO")

    If cAux * cUE * cAsig = 0 Then Exit Sub

    Dim lastV As Long
    lastV = wsValores.Cells(wsValores.Rows.count, cUE).End(xlUp).row

    Dim n As Long
    n = lastV - 1
    If n <= 0 Then
        lastRow = firstRow - 1
        Exit Sub
    End If

    Dim aAux, aDesc, aUEtxt, aUE, aAsig, aAfec, out
    aAux = wsValores.Range(wsValores.Cells(2, cAux), wsValores.Cells(lastV, cAux)).Value2
    If cDesc > 0 Then aDesc = wsValores.Range(wsValores.Cells(2, cDesc), wsValores.Cells(lastV, cDesc)).Value2
    If cUEtxt > 0 Then aUEtxt = wsValores.Range(wsValores.Cells(2, cUEtxt), wsValores.Cells(lastV, cUEtxt)).Value2
    aUE = wsValores.Range(wsValores.Cells(2, cUE), wsValores.Cells(lastV, cUE)).Value2
    aAsig = wsValores.Range(wsValores.Cells(2, cAsig), wsValores.Cells(lastV, cAsig)).Value2
    If cAfec > 0 Then aAfec = wsValores.Range(wsValores.Cells(2, cAfec), wsValores.Cells(lastV, cAfec)).Value2

    ReDim out(1 To n, 1 To totalCols)

    Dim r As Long, ueCode As String, ueLabel As String, ueCodeFromLabel As String
    Dim ueRawCode As String
    For r = 1 To n
        out(r, 1) = "42112"                                  ' R.Aux fijo
        If cDesc > 0 Then out(r, 2) = aDesc(r, 1) Else out(r, 2) = "Destajo"
        ueRawCode = Trim$(CStr(aUE(r, 1)))
        ueCode = NormalizeUE(ueRawCode)
        ueLabel = ""

        If cUEtxt > 0 Then
            ueLabel = Trim$(CStr(aUEtxt(r, 1)))
        End If

        If Len(ueLabel) = 0 Then ueLabel = ueRawCode

        If Len(ueCode) = 0 Then
            ueCodeFromLabel = NormalizeUE(ueLabel)
            If Len(ueCodeFromLabel) > 0 Then ueCode = ueCodeFromLabel
        End If

        If Len(ueLabel) = 0 Then ueLabel = ueCode

        out(r, 3) = ueLabel                                  ' UE como aparece en Asignados
        out(r, 4) = ueCode                                   ' Código numérico de UE

        out(r, 5) = CDblFast(aAsig(r, 1))          ' Asignado
        If cAfec > 0 Then out(r, 20) = CDblFast(aAfec(r, 1)) Else out(r, 20) = 0
    Next r

    wsRep.Cells(firstRow, 1).Resize(n, totalCols).Value2 = out
    lastRow = firstRow + n - 1

    ' === Formatos base ===
    With wsRep
        .Range(.Cells(firstRow, 5), .Cells(lastRow, 5)).NumberFormat = "#,##0"     ' Asignado
        .Range(.Cells(firstRow, 6), .Cells(lastRow, 6)).NumberFormat = "#,##0"     ' Cupo
        .Range(.Cells(firstRow, 7), .Cells(lastRow, 19)).NumberFormat = "#,##0"    ' Meses + Acumulado
        .Range(.Cells(firstRow, 23), .Cells(lastRow, 23)).NumberFormat = "0.00%"   ' %

        AplicarZebra wsRep, firstRow, lastRow, totalCols

        With .Range(.Cells(2, 1), .Cells(lastRow, totalCols)).Borders

            .item(xlEdgeLeft).Weight = xlThin
            .item(xlEdgeTop).Weight = xlThin
            .item(xlEdgeBottom).Weight = xlThin
            .item(xlEdgeRight).Weight = xlThin
            .item(xlInsideVertical).Weight = xlThin
            .item(xlInsideHorizontal).Weight = xlThin
        End With
        On Error Resume Next
        wsRep.Activate: wsRep.Range("A3").Select
        With wsRep.parent.Windows(1)
            .FreezePanes = False: .SplitRow = 0: .SplitColumn = 0: .FreezePanes = True
        End With
        On Error GoTo 0
    End With

    ' === Fila total ===
    Dim filaTot As Long: filaTot = lastRow + 1
    wsRep.Cells(filaTot, 3).ClearContents
    wsRep.Cells(filaTot, 4).Value2 = "TOTAL"
    Dim c As Long
    For c = 5 To 22 ' Asignado..Saldo (sin %)
        wsRep.Cells(filaTot, c).formula = "=SUM(" & wsRep.Cells(firstRow, c).Address(False, False) & ":" & wsRep.Cells(lastRow, c).Address(False, False) & ")"
    Next c
    wsRep.Range(wsRep.Cells(filaTot, 5), wsRep.Cells(filaTot, 22)).NumberFormat = "#,##0"
    On Error Resume Next: wsRep.names("FilaTotales").Delete: On Error GoTo 0
    wsRep.names.Add name:="FilaTotales", RefersTo:=wsRep.Cells(filaTot, 1)
    wsRep.Rows(filaTot).Font.Bold = True
End Sub

' --- Cupos por UE desde Cupos Destajos (col 6 del reporte) ---
Private Sub CargarCuposEnReporte_Destajos( _
    ByVal wsRep As Worksheet, _
    ByVal firstRow As Long, _
    ByVal lastRow As Long, _
    Optional ByVal rutaFija As String = "")

    Dim ruta As String
    ruta = rutaFija
    If Len(ruta) = 0 Then ruta = PathCuposDestajos()

    Dim n As Long: n = lastRow - firstRow + 1
    If n <= 0 Then Exit Sub

    Dim out() As Variant, i As Long
    ReDim out(1 To n, 1 To 1)

    If Len(ruta) = 0 Or Len(Dir$(ruta)) = 0 Then
        wsRep.Range(wsRep.Cells(firstRow, 6), wsRep.Cells(lastRow, 6)).Value2 = out
        LogAdd "CUPOS_DESTAJOS", "Ruta invlida o archivo no existe", ruta
        Exit Sub
    End If

    Dim wb As Workbook, ws As Worksheet, rng As Range
    Set wb = AbrirLigero(ruta, True)
    If wb Is Nothing Then On Error Resume Next: Set wb = Workbooks.Open(fileName:=ruta, readOnly:=True): On Error GoTo 0
    If wb Is Nothing Then
        wsRep.Range(wsRep.Cells(firstRow, 6), wsRep.Cells(lastRow, 6)).Value2 = out
        LogAdd "CUPOS_DESTAJOS", "No se pudo abrir", ruta
        Exit Sub
    End If

    ' Buscar la primera hoja con datos
    Set rng = Nothing
    For Each ws In wb.Worksheets
        Set rng = RangoDatosTight(ws, 1, 1)
        If Not rng Is Nothing Then Exit For
    Next ws
    If rng Is Nothing Then wb.Close False: GoTo VOLC0

    ' Encabezado esperado: UE | UE | Cupo  (tomar 2 UE como numérico)
    Dim cUE1 As Long, cUE2 As Long, cCupo As Long, col As Long, topRow As Long
    topRow = rng.row
    cUE1 = 0: cUE2 = 0: cCupo = 0

    For col = rng.Column To rng.Column + rng.Columns.count - 1
        Dim head As String
        head = UCase$(Trim$(CStr(ws.Cells(topRow, col).Value2)))
        If head = "UE" Then
            If cUE1 = 0 Then
                cUE1 = col
            ElseIf cUE2 = 0 Then
                cUE2 = col
            End If
        ElseIf head = "CUPO" Then
            cCupo = col
        End If
    Next col

    ' Si no detectamos el 2 UE, usar el primero como fallback
    If cUE2 = 0 Then cUE2 = cUE1

    If cUE2 = 0 Or cCupo = 0 Then wb.Close False: GoTo VOLC0
    Integridad_MarcarFuente "Cupos"

    Dim lastV As Long
    lastV = ws.Cells(ws.Rows.count, cUE2).End(xlUp).row
    If lastV < 2 Then wb.Close False: GoTo VOLC0

    Dim ArrUE As Variant, arrImp As Variant
    ArrUE = ws.Range(ws.Cells(2, cUE2), ws.Cells(lastV, cUE2)).Value2
    arrImp = ws.Range(ws.Cells(2, cCupo), ws.Cells(lastV, cCupo)).Value2

    Dim dict As Object: Set dict = CreateObject("Scripting.Dictionary"): dict.CompareMode = vbTextCompare
    Dim map As Object: Set map = BuildRowByKey(wsRep, firstRow, lastRow, 4)
    Dim k As String, sourceMapped As Boolean
    For i = 1 To UBound(ArrUE, 1)
        k = NormalizeUE(ArrUE(i, 1))
        sourceMapped = (Len(k) > 0 And map.Exists(k))
        If Integridad_RegistrarFuenteSegura( _
            INTEGRITY_PRIMARY_SHEET, "Cupos", "Cupo", _
            arrImp(i, 1), sourceMapped, _
            IIf(Len(k) = 0, "CLAVE_VACIA", k), _
            "Destajos/Cupos fila " & CStr(i + 1)) And sourceMapped Then
            If dict.Exists(k) Then
                dict(k) = CDblFast(dict(k)) + CDblFast(arrImp(i, 1))
            Else
                dict.Add k, CDblFast(arrImp(i, 1))
            End If
        End If
    Next i

    ' Claves del reporte = col 4 (UE código normalizado)
    Dim arrKeys As Variant
    arrKeys = wsRep.Range(wsRep.Cells(firstRow, 4), wsRep.Cells(lastRow, 4)).Value2
    For i = 1 To n
        k = NormalizeUE(arrKeys(i, 1))
        If Len(k) > 0 And dict.Exists(k) Then
            out(i, 1) = CDblFast(dict(k))
        Else
            out(i, 1) = 0
        End If
    Next i

    wsRep.Range(wsRep.Cells(firstRow, 6), wsRep.Cells(lastRow, 6)).Value2 = out
    LogAdd "CUPOS_DESTAJOS", "Cargados", "Claves=" & dict.count
    wb.Close False
    Exit Sub

VOLC0:
    wsRep.Range(wsRep.Cells(firstRow, 6), wsRep.Cells(lastRow, 6)).Value2 = out
    LogAdd "CUPOS_DESTAJOS", "Sin datos", ruta
End Sub

' --- PASO 3: EJECUTADO por mes (clave UE) ---
Private Sub ProcesarEjecucionesPorMes_SinPivot_Destajos( _
    ByVal wsRep As Worksheet, _
    ByVal firstRow As Long, _
    ByVal lastRow As Long, _
    ByRef fechaRep As Date, _
    Optional ByVal rowByKey As Object = Nothing)

    If wsRep Is Nothing Or lastRow < firstRow Then Exit Sub

    Dim ult As String: ult = UltimoExcelPorCreacion(PathEjecuciones())
    If Len(ult) = 0 Then Exit Sub
    fechaRep = FileCreationDate(ult)
    LogAdd "EJEC_MENS", "Fuente", ult

    Dim wb As Workbook, ws As Worksheet, rng As Range, h As Object
    Dim cPG As Long, cSpg As Long, cAux As Long, cUE As Long, cF As Long, cI As Long, cE As Long
    Dim rPG As Long, rSPG As Long, raux As Long, rUE As Long, rF As Long, rI As Long, rE As Long
    Dim A_PG, A_SPG, A_Aux, A_UE, A_F, A_I, A_E
    Dim inact As VbMsgBoxResult, ok As Boolean
    Dim cntIn As Long, cntMatch As Long, cntKey As Long
    Dim sumEj As Double

    Set wb = AbrirLigero(ult, True)
    If wb Is Nothing Then Exit Sub
    Set ws = wb.Sheets(1)

    inact = ResolverProcesarInactivas(REPORTE_DESTAJOS)

    Set rng = RangoDatosTight(ws, 1, 1): If rng Is Nothing Then wb.Close False: Exit Sub
    cntIn = rng.Rows.count - 1

    Set h = HeaderMapCached(ws, 1)
    cPG = FirstHdr(h, Array("PG CÓDIGO NUMÉRICO", "PG CODIGO NUMERICO", "PG", "PG Código numérico"))
    cSpg = FirstHdr(h, Array("SPG CÓDIGO NUMÉRICO", "SPG CODIGO NUMERICO", "SPG", "Spg Código numérico"))
    cAux = FirstHdr(h, Array("R. AUX CÓDIGO NUMÉRICO", "R. AUX CODIGO NUMERICO", "Rubro Código numérico", "R. Aux Código numérico"))
    cUE = FirstHdr(h, Array("UE CÓDIGO NUMÉRICO", "UE CODIGO NUMERICO", "UE"))
    cF = FirstHdr(h, Array("FECHA VALOR", "Fecha valor"))
    cI = FirstHdr(h, Array("IMPORTE MONEDA NACIONAL", "Importe moneda nacional", "IMPORTE", "MONTO"))
    cE = FirstHdr(h, Array("ESTADO"))

    If cPG * cSpg * cAux * cUE * cF * cI = 0 Then wb.Close False: Exit Sub
    Integridad_MarcarFuente "Ejecuciones"

    rPG = cPG - rng.Column + 1: rSPG = cSpg - rng.Column + 1
    raux = cAux - rng.Column + 1: rUE = cUE - rng.Column + 1
    rF = cF - rng.Column + 1: rI = cI - rng.Column + 1
    If cE > 0 Then rE = cE - rng.Column + 1

    A_PG = rng.Columns(rPG).Value2
    A_SPG = rng.Columns(rSPG).Value2
    A_Aux = rng.Columns(raux).Value2
    A_UE = rng.Columns(rUE).Value2
    A_F = rng.Columns(rF).Value2
    A_I = rng.Columns(rI).Value2
    If rE > 0 Then A_E = rng.Columns(rE).Value2

    Dim map As Object
    If rowByKey Is Nothing Then
        Set map = BuildRowByKey(wsRep, firstRow, lastRow, 4) ' UE col 4
    Else
        Set map = rowByKey
    End If

    Dim n As Long: n = lastRow - firstRow + 1
    Dim out() As Double: ReDim out(1 To n, 1 To 12)

    Dim r As Long, k As String, rr As Long, mm As Long
    Dim importe As Double, sourceMapped As Boolean
    For r = 2 To rng.Rows.count
        Dim pasaPG As Boolean
        pasaPG = (K_PG = 0)
        If Not pasaPG Then On Error Resume Next: pasaPG = (CLngFast(A_PG(r, 1)) = K_PG): On Error GoTo 0

        If pasaPG And AuxMatchDestajos(A_Aux(r, 1)) Then
            ok = True
            If rE > 0 Then
                If inact = vbYes Then
                    ok = True
                Else
                    ok = Not EsInactivoText(A_E(r, 1))
                End If
            End If
            If ok Then
                k = NormalizeUE(A_UE(r, 1))
                mm = TryGetMonth(A_F(r, 1))
                If mm < 1 Or mm > 12 Then
                    Integridad_RegistrarProblema "Destajos/Ejecuciones fila " & _
                        CStr(rng.row + r - 1) & ": fecha o mes invalido [" & _
                        SafeShow(A_F(r, 1)) & "]"
                    GoTo NextEjecDestajo
                End If
                sourceMapped = (Len(k) > 0 And map.Exists(k))
                If Not Integridad_RegistrarFuenteSegura( _
                    INTEGRITY_PRIMARY_SHEET, "Ejecuciones", Integridad_MesHeader(mm), _
                    A_I(r, 1), sourceMapped, _
                    IIf(Len(k) = 0, "CLAVE_VACIA", k), _
                    "Destajos/Ejecuciones fila " & CStr(rng.row + r - 1)) Then
                    GoTo NextEjecDestajo
                End If
                If sourceMapped Then
                    rr = map(k)
                    importe = CDblFast(A_I(r, 1))
                    out(rr, mm) = out(rr, mm) + importe
                    cntMatch = cntMatch + 1: cntKey = cntKey + 1
                    sumEj = sumEj + importe
                End If
            End If
        End If
NextEjecDestajo:
    Next r

    wsRep.Range(wsRep.Cells(firstRow, 7), wsRep.Cells(lastRow, 18)).Value2 = out

    With wsRep.Range("A1:C1")
        .Merge: .Value2 = "Fecha de reporte: " & Format(fechaRep, "dd/mm/yyyy"): .Font.Size = 11
    End With
    On Error Resume Next: wsRep.Range("A1").Characters(1, 18).Font.Bold = True: On Error GoTo 0

    LogAdd "EJEC_MENS", "Stats", "In=" & cntIn & " | Match=" & cntMatch & " | ConClave=" & cntKey & " | Suma=" & Format(sumEj, "#,##0")

    wb.Close False
End Sub

' --- PASO 4: Compromisos (acumulado) y Afectado (si existe en Asignados base) ---
Private Sub ProcesarCompromisosAcumulado_SinPivot_Destajos( _
    ByVal wsRep As Worksheet, _
    ByVal firstRow As Long, _
    ByVal lastRow As Long, _
    ByRef fechaComp As Date, _
    Optional ByVal rowByKey As Object = Nothing, _
    Optional ByRef compromisosOut As Variant)

    If wsRep Is Nothing Or lastRow < firstRow Then Exit Sub

    Dim ult As String: ult = UltimoExcelPorCreacion(PathCompromisos())
    If Len(ult) = 0 Then Exit Sub
    fechaComp = FileDateTime(ult)

    Dim wb As Workbook, ws As Worksheet, rng As Range, h As Object
    Dim cPG As Long, cSpg As Long, cAux As Long, cUE As Long, cImp As Long, cEst As Long
    Dim rPG As Long, rSPG As Long, raux As Long, rUE As Long, rImp As Long, rEst As Long
    Dim A_PG, A_SPG, A_Aux, A_UE, A_Imp, A_Est
    Dim inact As VbMsgBoxResult, ok As Boolean

    Set wb = AbrirLigero(ult, True)
    Set ws = wb.Sheets(1)
    inact = ResolverProcesarInactivas(REPORTE_DESTAJOS)

    Set rng = RangoDatosTight(ws, 1, 1): If rng Is Nothing Then wb.Close False: Exit Sub
    Set h = HeaderMapCached(ws, 1)

    cPG = FirstHdr(h, Array(PF_PG_NUM, PF_PG, "PG", "PG Código numérico", "PG CODIGO NUMERICO"))
    cSpg = FirstHdr(h, Array(PF_SPG_NUM, PF_SPG, "SPG", "Spg Código numérico", "SPG CODIGO NUMERICO"))
    cAux = FirstHdr(h, Array("R. AUX CÓDIGO NUMÉRICO", "R. AUX CODIGO NUMERICO", "R. AUX", "Rubro Auxiliar"))
    cUE = FirstHdr(h, Array("UE CÓDIGO NUMÉRICO", "UE CODIGO NUMERICO", "UE"))
    cImp = FirstHdr(h, Array("IMPORTE MONEDA NACIONAL", "IMPORTE", "MONTO", "IMPORTE COMPROMISO"))
    cEst = FirstHdr(h, Array("ESTADO"))
    If cPG * cSpg * cAux * cUE * cImp = 0 Then wb.Close False: Exit Sub
    Integridad_MarcarFuente "Compromisos"

    rPG = cPG - rng.Column + 1: rSPG = cSpg - rng.Column + 1
    raux = cAux - rng.Column + 1: rUE = cUE - rng.Column + 1
    rImp = cImp - rng.Column + 1
    If cEst > 0 Then rEst = cEst - rng.Column + 1

    A_PG = rng.Columns(rPG).Value2
    A_SPG = rng.Columns(rSPG).Value2
    A_Aux = rng.Columns(raux).Value2
    A_UE = rng.Columns(rUE).Value2
    A_Imp = rng.Columns(rImp).Value2
    If rEst > 0 Then A_Est = rng.Columns(rEst).Value2

    Dim map As Object
    If rowByKey Is Nothing Then
        Set map = BuildRowByKey(wsRep, firstRow, lastRow, 4)
    Else
        Set map = rowByKey
    End If

    Dim out() As Double, n As Long, r As Long, k As String, rr As Long
    Dim importe As Double, sourceMapped As Boolean
    n = lastRow - firstRow + 1
    ReDim out(1 To n, 1 To 1)

    For r = 2 To rng.Rows.count
        If CLngFast(A_PG(r, 1)) = K_PG And RauxKey(A_Aux(r, 1)) = "042112" Then
            ok = True
            If rEst > 0 Then
                If inact = vbYes Then
                    ok = True
                Else
                    ok = Not EsInactivoText(A_Est(r, 1))
                End If
            End If
            If ok Then
                k = NormalizeUE(A_UE(r, 1))
                sourceMapped = (Len(k) > 0 And map.Exists(k))
                If Not Integridad_RegistrarFuenteSegura( _
                    INTEGRITY_PRIMARY_SHEET, "Compromisos", "Comprometido", _
                    A_Imp(r, 1), sourceMapped, _
                    IIf(Len(k) = 0, "CLAVE_VACIA", k), _
                    "Destajos/Compromisos fila " & CStr(rng.row + r - 1)) Then
                    GoTo NextCompDestajo
                End If
                If sourceMapped Then
                    rr = map(k)
                    importe = CDblFast(A_Imp(r, 1))
                    out(rr, 1) = out(rr, 1) + importe
                End If
            End If
        End If
NextCompDestajo:
    Next r

    compromisosOut = out

    wb.Close False
End Sub

' --- Derivados/porcentajes y guardado ---
Private Sub Paso5_FinYGuardar_Destajos( _
    ByVal wsRep As Worksheet, _
    ByVal firstRow As Long, _
    ByVal lastRow As Long, _
    ByVal fechaRep As Date, _
    Optional ByVal compromisos As Variant)

    If wsRep Is Nothing Or lastRow < firstRow Then Exit Sub

    Dim n As Long: n = lastRow - firstRow + 1
    Dim arrMes As Variant, arrAsig As Variant, arrCupo As Variant, arrComp As Variant, arrAfec As Variant
    Dim i As Long, j As Long
    Dim arrAcum(), arrAcVsComp(), arrSaldo(), arrPEjec()
    Dim lastFmtRow As Long

    arrMes = wsRep.Range(wsRep.Cells(firstRow, 7), wsRep.Cells(lastRow, 18)).Value2 ' Ene..Dic
    arrAsig = wsRep.Range(wsRep.Cells(firstRow, 5), wsRep.Cells(lastRow, 5)).Value2 ' Asignado
    arrCupo = wsRep.Range(wsRep.Cells(firstRow, 6), wsRep.Cells(lastRow, 6)).Value2 ' Cupo
    arrAfec = wsRep.Range(wsRep.Cells(firstRow, 20), wsRep.Cells(lastRow, 20)).Value2 ' Afectado (col 20)
    If IsArray(compromisos) Then
        arrComp = compromisos
    Else
        ReDim arrComp(1 To n, 1 To 1)
    End If

    ReDim arrAcum(1 To n, 1 To 1)
    ReDim arrAcVsComp(1 To n, 1 To 1)
    ReDim arrSaldo(1 To n, 1 To 1)
    ReDim arrPEjec(1 To n, 1 To 1)

    Dim s As Double, a As Double, cu As Double, c As Double, cup As Double
    For i = 1 To n
        s = 0
        For j = 1 To 12
            If IsNumeric(arrMes(i, j)) Then s = s + CDbl(arrMes(i, j))
        Next j
        arrAcum(i, 1) = s
        a = 0: If IsNumeric(arrAsig(i, 1)) Then a = CDbl(arrAsig(i, 1))
        cu = 0: If IsNumeric(arrCupo(i, 1)) Then cu = CDbl(arrCupo(i, 1))
        c = 0
        If IsArray(arrComp) Then
            If i >= LBound(arrComp, 1) And i <= UBound(arrComp, 1) Then
                If IsNumeric(arrComp(i, 1)) Then c = CDbl(arrComp(i, 1))
            End If
        End If
        arrAcVsComp(i, 1) = c - s
        arrSaldo(i, 1) = a - s ' ? si quers saldo vs Cupo: usar cu - s

        cup = 0: If IsNumeric(arrCupo(i, 1)) Then cup = CDbl(arrCupo(i, 1))

        If cup <> 0 Then
            arrPEjec(i, 1) = s / cup        ' % Ejecutado = Acum / Cupo
        Else
            arrPEjec(i, 1) = 0
        End If

    Next i

    wsRep.Range(wsRep.Cells(firstRow, 19), wsRep.Cells(lastRow, 19)).Value2 = arrAcum            ' Acumulado
    ' Afectado (col 20) queda tal cual
    wsRep.Range(wsRep.Cells(firstRow, 21), wsRep.Cells(lastRow, 21)).Value2 = arrAcVsComp        ' Comp. no liq.
    wsRep.Range(wsRep.Cells(firstRow, 22), wsRep.Cells(lastRow, 22)).Value2 = arrSaldo           ' Saldo
    wsRep.Range(wsRep.Cells(firstRow, 23), wsRep.Cells(lastRow, 23)).Value2 = arrPEjec           ' % Ejecutado

    With wsRep
        .Range(.Cells(firstRow, 19), .Cells(lastRow, 22)).NumberFormat = "#,##0"
        .Range(.Cells(firstRow, 23), .Cells(lastRow, 23)).NumberFormat = "0.00%"
    End With

    ' Recalcular fila TOTAL (usa el nombre guardado)
    RecalcularFilaTotales wsRep

    ' Fecha
    wsRep.Cells(1, 1).Value2 = "Fecha de reporte: " & Format(fechaRep, "dd/mm/yyyy")
    wsRep.Range("A1:C1").Font.Size = 11
    On Error Resume Next
    wsRep.Range("A1").Characters(1, 18).Font.Bold = True
    On Error GoTo 0

    ' Cuadro de % lineal vs real (sobre % Ejecutado col 23)
    AgregarCuadroResumenEjecucion_Destajos wsRep, firstRow, lastRow, fechaRep

    ' Ajustes visuales
    With wsRep
        .Columns("A:W").EntireColumn.AutoFit
        lastFmtRow = .Cells(.Rows.count, 1).End(xlUp).row
        .Range(.Cells(firstRow, 23), .Cells(lastFmtRow, 24)).NumberFormat = "0.00%"
        ' Activar hoja y congelar
        On Error Resume Next
        wsRep.Activate
        With wsRep.parent.Windows(1)
            .FreezePanes = False: .SplitRow = 0: .SplitColumn = 0
        End With
        wsRep.Range("A3").Select
        With wsRep.parent.Windows(1): .FreezePanes = True: End With
        On Error GoTo 0
    End With

    Dim wsLog As Worksheet
    On Error Resume Next
    Set wsLog = wsRep.parent.Sheets("Log")
    On Error GoTo 0
    If Not wsLog Is Nothing Then FormatearHojaLog wsLog

    GuardarReporteDestajos wsRep, fechaRep
End Sub

Private Sub AgregarCuadroResumenEjecucion_Destajos( _
ByVal wsRep As Worksheet, _
ByVal firstRow As Long, _
ByVal lastRow As Long, _
ByVal fechaRep As Date)


Dim anio As Long, inicio As Date, sig As Date
anio = Year(fechaRep)
inicio = DateSerial(anio, 1, 1): sig = DateSerial(anio + 1, 1, 1)
Dim pctLineal As Double
If sig > inicio Then pctLineal = (DateDiff("d", inicio, fechaRep) + 1) / (sig - inicio) Else pctLineal = 0


' Totales calculados en VBA para evitar que Manual Calculation devuelva 0
Dim rngAcum As Range, rngCupo As Range
Set rngAcum = wsRep.Range(wsRep.Cells(firstRow, 19), wsRep.Cells(lastRow, 19)) ' Acumulado
Set rngCupo = wsRep.Range(wsRep.Cells(firstRow, 6), wsRep.Cells(lastRow, 6)) ' Cupo


Dim totAcum As Double, totCupo As Double, realPct As Double
On Error Resume Next
totAcum = Application.WorksheetFunction.Sum(rngAcum)
totCupo = Application.WorksheetFunction.Sum(rngCupo)
On Error GoTo 0
If totCupo > 0 Then realPct = totAcum / totCupo Else realPct = 0


' Ubicacin del cuadro
Dim filaTot As Long: filaTot = wsRep.names("FilaTotales").RefersToRange.row
Dim hRep As Object: Set hRep = HeaderMapCached(wsRep, 2)
Dim colPctDest As Long
colPctDest = BuscarColumnaPorcentaje(hRep, "% Ejecutado", "% Ejec", "%Ejec", " % Ejecutado", "%EJEC%")
If colPctDest < 1 Then
    MsgBox "No se encontró la columna de '% Ejecutado' en el reporte de Destajos. " & _
           "No se pudo generar el cuadro de ejecución ni aplicar el resaltado.", vbExclamation
    Exit Sub
End If
Dim r0 As Long: r0 = filaTot + 2
Dim c0 As Long: c0 = Application.Max(1, colPctDest - 2) ' alinear % con la columna % Ejecutado
Dim colValores As Long: colValores = colPctDest


With wsRep
.Range(.Cells(r0 + 0, c0), .Cells(r0 + 0, c0 + 1)).Merge
.Range(.Cells(r0 + 1, c0), .Cells(r0 + 1, c0 + 1)).Merge
.Range(.Cells(r0 + 2, c0), .Cells(r0 + 2, c0 + 1)).Merge


.Cells(r0 + 0, c0).Value2 = "Ejec. lineal"
.Cells(r0 + 1, c0).Value2 = "Ejec. real"
.Cells(r0 + 2, c0).Value2 = "Diferencia"


.Cells(r0 + 0, colValores).Value2 = pctLineal
.Cells(r0 + 1, colValores).Value2 = realPct
.Cells(r0 + 2, colValores).formula = "=" & .Cells(r0 + 0, colValores).Address(False, False) & "-" & .Cells(r0 + 1, colValores).Address(False, False)


.Range(.Cells(r0, colValores), .Cells(r0 + 2, colValores)).NumberFormat = "0.00%"


With .Range(.Cells(r0, c0), .Cells(r0 + 2, c0 + 2))
.Font.name = "Calibri": .Font.Size = 10
.Borders(xlEdgeLeft).Weight = xlThin
.Borders(xlEdgeTop).Weight = xlThin
.Borders(xlEdgeBottom).Weight = xlThin
.Borders(xlEdgeRight).Weight = xlThin
.Borders(xlInsideVertical).Weight = xlThin
.Borders(xlInsideHorizontal).Weight = xlThin
End With
.Range(.Cells(r0, c0), .Cells(r0 + 2, c0 + 1)).Interior.Color = RGB(230, 230, 230)


' Resaltado contra la lnea (usa % Ejecutado)
Dim celLinea As Range, rngE As Range
Set celLinea = .Cells(r0, colValores)
Set rngE = .Range(.Cells(firstRow, colPctDest), .Cells(lastRow, colPctDest)) ' % Ejecutado
AplicarResaltadoSobreLinea rngE, celLinea
End With


' Log para auditar
LogAdd "CUADRO_RES", "Real%", "Acum=" & Format(totAcum, "#,##0") & _
" | Cupo=" & Format(totCupo, "#,##0") & _
" | %=" & Format(realPct, "0.00%")
End Sub

' OPCIONAL: si prefers dejarlo como frmula (dinmico), reemplaz la asignacin del valor real por:
'   .Cells(r0 + 1, c0 + 2).Formula = "=" & .Cells(filaTot, 19).Address(False, False) & "/" & .Cells(filaTot, 6).Address(False, False)
' (No usa funciones, as evitamos el problema de IFERROR/SE.ERROR por configuracin regional.)

Private Sub GuardarReporteDestajos(ByVal wsRep As Worksheet, ByVal fechaRep As Date)
    If wsRep Is Nothing Then Exit Sub
    Dim wb As Workbook: Set wb = wsRep.parent
    Dim base As String: base = PathReportesGenerados()
    Dim rutaMes As String: rutaMes = base & Format(fechaRep, "mm-yyyy") & "\"
    EnsureFolder base: EnsureFolder rutaMes

    ' Dejar la hoja activa al abrir
    On Error Resume Next
    wsRep.Activate
    wsRep.parent.Windows(1).ScrollRow = 1
    wsRep.parent.Windows(1).ScrollColumn = 1
    On Error GoTo 0

    Dim nombre As String
    nombre = NombreArchivoReporteSeguimiento("Reporte_Destajos", fechaRep, ".xlsx")
    Application.DisplayAlerts = False
    SaveReportWorkbook wb, rutaMes & nombre, "Destajos", "Destajos"
    Application.DisplayAlerts = True

    LogAdd "GUARDAR", "Destajos", rutaMes & nombre
    wb.Close saveChanges:=False
End Sub

' --- PUNTO DE ENTRADA ---
Public Sub GenerarReporteDestajos()
    Dim prevCalc As XlCalculation, prevScr As Boolean, prevEv As Boolean
    Dim prevStatusBar As Variant, t0 As Double: t0 = Timer
    Dim wsValores As Worksheet, wsRep As Worksheet
    Dim firstRow As Long, lastRow As Long
    Dim fechaEjec As Date, fechaComp As Date
    Dim compromisosArr As Variant

    InitReportContext True
    Integridad_IniciarReporte "Destajos"
    Dim wbAsig As Workbook, wbEjec As Workbook
    Set wbAsig = OpenAsignadosWB()
    Set wbEjec = OpenEjecucionesWB()

    Dim RutaCuposDestajos As String
    RutaCuposDestajos = RutaAlias("Cupos\Destajos\Cupos DESTAJOS.xlsx")
    If Len(RutaCuposDestajos) = 0 Or Len(Dir$(RutaCuposDestajos)) = 0 Then
    RutaCuposDestajos = PathCuposDestajos()
    End If
    LogAdd "CUPOS_DESTAJOS", "Ruta usada", RutaCuposDestajos

    prevCalc = Application.Calculation
    prevScr = Application.ScreenUpdating
    prevEv = Application.EnableEvents
    prevStatusBar = Application.StatusBar
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual

    Set gLogBook = Nothing
    LogInitLegacy
    LogAdd "INICIO", "GenerarReporteDestajos"

    On Error GoTo EH

    ClearHeaderMapCache
    If Not gSilent Then gTieneDecisionInactivas = False
    If gSilent Then gProcesarInactivas = gDefaultInactivas: gTieneDecisionInactivas = True

    LogPasoStart "PASO 1", "Valores base (Asignado)"
    Paso1_PrepararDatosBase_Destajos wsValores, wbAsig, RutaCuposDestajos
    If wsValores Is Nothing Then GoTo FIN
    LogPasoEnd "PASO 1", "OK"

    ' Crear workbook del reporte y migrar Log para NO dejar hoja Log en tu macro
    Dim wbRep As Workbook
    Set wbRep = Application.Workbooks.Add(xlWBATWorksheet)
    MigrarLogAlReporte wbRep
    On Error Resume Next: FormatearHojaLog Nothing: On Error GoTo 0

    LogPasoStart "PASO 2", "Crear reporte y volcar Asignado"
    Paso2_CrearReporte_Destajos wsValores, wsRep, firstRow, lastRow, wbRep
    If wsRep Is Nothing Then GoTo FIN
    LogPasoEnd "PASO 2", "Filas=" & (lastRow - firstRow + 1)

    LogPasoStart "PASO 3", "Ejecuciones por mes"
    Dim rowByKey As Object
    Set rowByKey = BuildRowByKey(wsRep, firstRow, lastRow, 4) ' UE col 4
    ProcesarEjecucionesPorMes_SinPivot_Destajos wsRep, firstRow, lastRow, fechaEjec, rowByKey
    LogPasoEnd "PASO 3", "Fecha=" & Format(fechaEjec, "dd/mm/yyyy")

    LogPasoStart "PASO 3b", "Cupos por UE"
    CargarCuposEnReporte_Destajos wsRep, firstRow, lastRow, RutaCuposDestajos
    LogPasoEnd "PASO 3b", "OK"

    LogPasoStart "PASO 4", "Compromisos acumulados"
    ProcesarCompromisosAcumulado_SinPivot_Destajos wsRep, firstRow, lastRow, fechaComp, rowByKey, compromisosArr
    LogPasoEnd "PASO 4", "Fecha=" & Format(fechaComp, "dd/mm/yyyy")

    LogPasoStart "PASO 5", "Derivados + Guardar"
    Paso5_FinYGuardar_Destajos wsRep, firstRow, lastRow, fechaEjec, compromisosArr
    LogPasoEnd "PASO 5", "OK"

FIN:
    Application.Calculation = prevCalc
    Application.EnableEvents = prevEv
    Application.ScreenUpdating = prevScr
    On Error Resume Next
    Application.StatusBar = "Reporte Destajos listo en " & Format(Timer - t0, "0.0") & " s."
    DoEvents
    Application.StatusBar = prevStatusBar
    If Not wbAsig Is Nothing Then wbAsig.Close saveChanges:=False
    If Not wbEjec Is Nothing Then wbEjec.Close saveChanges:=False
    On Error GoTo 0
    LogAdd "FIN", "OK", "Duracin=" & Format(Timer - t0, "0.00") & "s"
    Exit Sub

EH:
    MsgBox "Error en GenerarReporteDestajos (" & Err.Number & "): " & Err.Description, vbExclamation
    LogAdd "ERROR", "GenerarReporteDestajos", "N=" & Err.Number & " - " & Err.Description
    Resume FIN
End Sub

'========================
' Helpers
'========================
Private Function NormalizeUE(ByVal v As Variant) As String
' Extrae solo dgitos; devuelve como nmero sin ceros a la izquierda ("003" -> "3").
Dim s As String, t As String, i As Long, ch As String
s = CStr(v)
For i = 1 To Len(s)
ch = Mid$(s, i, 1)
If ch >= "0" And ch <= "9" Then t = t & ch
Next
If Len(t) = 0 Then
NormalizeUE = ""
Else
On Error Resume Next
NormalizeUE = CStr(CLng(t))
If Err.Number <> 0 Then NormalizeUE = t
On Error GoTo 0
End If
End Function


Private Function AuxMatchDestajos(ByVal v As Variant) As Boolean
' Verdadero si el rubro auxiliar es 42112 (ignora ceros a la izquierda y texto)
Dim n As Long
On Error Resume Next
n = CLng(CDbl(v))
If Err.Number <> 0 Then
Err.Clear
n = CLng(val(CStr(v)))
End If
On Error GoTo 0
AuxMatchDestajos = (n = 42112)
End Function

'====================================================================================
' REPORTE DE PRESTACIONES
'====================================================================================

' ==================== CONFIG PRESTACIONES ====================

Private Function EsSPGPrest(ByVal v As Variant) As Boolean
    Dim n As Long: On Error Resume Next: n = CLng(val(CStr(v))): On Error GoTo 0
    Select Case n
        Case 51, 55, 57, 59: EsSPGPrest = True
        Case Else:           EsSPGPrest = False
    End Select
End Function

' ===== Registro por nivel: meses(1..12), AsigActual, EjecMesPrev (mismo mes ao anterior), RatioPrevMes (acum/Asig prev en ese mes)

Private Function InitRegistro() As Variant
    Dim v(): ReDim v(0 To 3, 0 To 12)
    InitRegistro = v
End Function

Private Sub AccumAsignado(ByRef rec As Variant, ByVal v As Double)
    rec(1, 0) = rec(1, 0) + v
End Sub
Private Sub AccumEjecMes(ByRef rec As Variant, ByVal m As Long, ByVal v As Double)
    rec(0, m) = rec(0, m) + v
End Sub
Private Sub AccumPrevMes(ByRef rec As Variant, ByVal vMes As Double)
    rec(2, 0) = rec(2, 0) + vMes
End Sub
Private Sub SetRatioPrevAcum(ByRef rec As Variant, ByVal ratio As Double)
    rec(3, 0) = ratio
End Sub

' ========= Helpers para arrays =========

Private Function IsArrayInitialized(ByVal v As Variant) As Boolean
    On Error GoTo EH
    If IsArray(v) Then
        Dim lb As Long, ub As Long
        lb = LBound(v): ub = UBound(v)
        IsArrayInitialized = (ub >= lb)
    End If
    Exit Function
EH:
    IsArrayInitialized = False
End Function

Public Function To1D(ByVal v As Variant) As Variant
    ' Convierte matriz 2D (de rango) a vector 1D.
    ' Acepta:
    '  - 1D ya listo
    '  - 2D de Nx1 (columna) o 1xN (fila)
    If Not IsArray(v) Then
        To1D = v
        Exit Function
    End If
    On Error GoTo EH

    Dim lb1 As Long, ub1 As Long, lb2 As Long, ub2 As Long
    Dim tmp() As Variant, i As Long

    ' Intentar leer como 2D
    lb1 = LBound(v, 1): ub1 = UBound(v, 1)
    lb2 = LBound(v, 2): ub2 = UBound(v, 2)

    If lb1 = ub1 And lb2 = ub2 Then
        ' 1x1
        ReDim tmp(0 To 0): tmp(0) = v(lb1, lb2)
        To1D = tmp
    ElseIf lb2 = ub2 Then
        ' Nx1 (columna)
        ReDim tmp(lb1 To ub1)
        For i = lb1 To ub1
            tmp(i) = v(i, lb2)
        Next
        To1D = tmp
    ElseIf lb1 = ub1 Then
        ' 1xN (fila)
        ReDim tmp(lb2 To ub2)
        For i = lb2 To ub2
            tmp(i) = v(lb1, i)
        Next
        To1D = tmp
    Else
        ' Matriz de ms de 1xN o Nx1 ? elige tu columna antes de llamar
        Err.Raise vbObjectError + 540, "To1D", "La matriz no es 1xN ni Nx1. Seleccion la columna/ fila antes de ordenar."
    End If
    Exit Function
EH:
    ' Si no tiene 2 dimensiones, puede que ya sea 1D
    If IsArrayInitialized(v) Then
        To1D = v
    Else
        Dim z() As Variant
        ReDim z(0 To -1)
        To1D = z ' vaco
    End If
End Function

Private Function CmpVals(ByVal a As Variant, ByVal b As Variant) As Long
    ' Devuelve -1 si a<b, 0 si a=b, 1 si a>b
    ' Soporta nmeros y textos; Null/Empty como cadena vaca
    If IsNull(a) Or IsEmpty(a) Then a = ""
    If IsNull(b) Or IsEmpty(b) Then b = ""

    If IsNumeric(a) And IsNumeric(b) Then
        Dim da As Double, db As Double
        da = CDbl(a)
        db = CDbl(b)
        If da < db Then
            CmpVals = -1
        ElseIf da > db Then
            CmpVals = 1
        Else
            CmpVals = 0
        End If
    Else
        Dim r As Long
        r = StrComp(CStr(a), CStr(b), vbTextCompare)
        If r < 0 Then
            CmpVals = -1
        ElseIf r > 0 Then
            CmpVals = 1
        Else
            CmpVals = 0
        End If
    End If
End Function

' ========= QuickSort seguro para 1D =========
Public Sub QuickSort(ByRef a As Variant, Optional ByVal lo As Long = -1, Optional ByVal hi As Long = -1)
    ' Asegurar 1D y no vaco
    If Not IsArrayInitialized(a) Then Exit Sub
    If lo = -1 Or hi = -1 Then
        lo = LBound(a): hi = UBound(a)
    End If
    If hi <= lo Then Exit Sub

    Dim i As Long, j As Long
    Dim p As Variant, t As Variant
    i = lo: j = hi
    p = a((CLng(lo) + CLng(hi)) \ 2)   ' pivote seguro

    Do While i <= j
        Do While CmpVals(a(i), p) < 0
            i = i + 1
            If i > hi Then Exit Do
        Loop

        Do While CmpVals(a(j), p) > 0
            j = j - 1
            If j < lo Then Exit Do
        Loop

        If i <= j Then
            t = a(i)
            a(i) = a(j)
            a(j) = t
            i = i + 1
            j = j - 1
        End If
    Loop

    If lo < j Then QuickSort a, lo, j
    If i < hi Then QuickSort a, i, hi
End Sub

Private Sub LogRow(ByVal ws As Worksheet, ByRef rowL As Long, ByVal paso As String, ByVal detalle As String, ByVal obs As String)
    ws.Cells(rowL, 1).value = Now
    ws.Cells(rowL, 2).value = paso
    ws.Cells(rowL, 3).value = detalle
    ws.Cells(rowL, 4).value = obs
    rowL = rowL + 1
End Sub
' ======================
' Helpers Panel de Reportes (mes e inactivas)
' ======================

Private Function ParseMesNombre(ByVal s As Variant) As Long
    Dim m As Long, t As String
    t = LCase$(Trim$(CStr(s)))
    If IsNumeric(t) Then
        m = CLng(t)
    Else
        t = Replace(t, ".", "")
        Select Case Left$(t, 3)
            Case "ene": m = 1
            Case "feb": m = 2
            Case "mar": m = 3
            Case "abr": m = 4
            Case "may": m = 5
            Case "jun": m = 6
            Case "jul": m = 7
            Case "ago": m = 8
            Case "set", "sep": m = 9  ' setiembre/septiembre
            Case "oct": m = 10
            Case "nov": m = 11
            Case "dic": m = 12
        End Select
    End If
    If m < 1 Or m > 12 Then m = Month(Date)
    ParseMesNombre = m
End Function

Private Function BoolFromSiNo(ByVal v As Variant, Optional ByVal defaultVal As Boolean = False) As Boolean
    Dim t As String: t = LCase$(Trim$(CStr(v)))
    t = Replace$(t, ChrW$(237), "i")
    t = Replace$(t, ChrW$(205), "i")
    If t = "si" Or t = "s" Or t = "true" Or t = "1" Then BoolFromSiNo = True: Exit Function
    If t = "no" Or t = "n" Or t = "false" Or t = "0" Then BoolFromSiNo = False: Exit Function
    BoolFromSiNo = defaultVal
End Function

Private Sub GetPanelParams_Prest(ByRef mesCorte As Long, ByRef procesarInactivas As Boolean)
    Dim ws As Worksheet, nm As name, okMes As Boolean, okInac As Boolean
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets("Panel de Reportes")
    On Error GoTo 0

    mesCorte = 0: procesarInactivas = False

    ' 1) Intentar por Nombres definidos comunes
    For Each nm In ThisWorkbook.names
        Select Case LCase$(nm.name)
            Case "pr_mes", "panel_mes", "pr_mes_corte", "pr_mesprest", "mes_prestaciones"
                mesCorte = ParseMesNombre(nm.RefersToRange.value): okMes = True
            Case "pr_inactivas", "panel_inactivas", "procesar_inactivas", "pr_proc_inac"
                procesarInactivas = BoolFromSiNo(nm.RefersToRange.value, False): okInac = True
        End Select
    Next nm

    ' 2) Si no hay nombres, buscar rtulos en la hoja
    If (Not okMes Or Not okInac) And Not ws Is Nothing Then
        Dim f As Range
        If Not okMes Then
            Set f = Nothing
            On Error Resume Next
            Set f = ws.Cells.find(What:="Mes", LookAt:=xlPart, MatchCase:=False)
            On Error GoTo 0
            If Not f Is Nothing Then mesCorte = ParseMesNombre(f.Offset(0, 1).value)
        End If
        If Not okInac Then
            Set f = Nothing
            On Error Resume Next
            Set f = ws.Cells.find(What:="procesar inactivas", LookAt:=xlPart, MatchCase:=False)
            On Error GoTo 0
            If Not f Is Nothing Then procesarInactivas = BoolFromSiNo(f.Offset(0, 1).value, False)
        End If
    End If

    If mesCorte < 1 Or mesCorte > 12 Then mesCorte = Month(Date)
End Sub

Private Function Prest_FormatMesesLog() As String
    Dim parts() As String
    Dim idx As Long
    Dim mm As Long

    If mPrestEjecMeses Is Nothing Then Exit Function
    If mPrestEjecMeses.count = 0 Then Exit Function

    ReDim parts(0 To mPrestEjecMeses.count - 1)
    For mm = 1 To 12
        If mPrestEjecMeses.Exists(CStr(mm)) Then
            parts(idx) = CStr(mm)
            idx = idx + 1
        End If
    Next mm

    If idx = 0 Then
        Prest_FormatMesesLog = ""
    Else
        ReDim Preserve parts(0 To idx - 1)
        Prest_FormatMesesLog = Join(parts, ",")
    End If
End Function

Private Function Prest_SampleLog(ByVal sample As Collection, ByVal maxItems As Long) As String
    If sample Is Nothing Then Exit Function
    Dim count As Long
    count = sample.count
    If count = 0 Then Exit Function

    If maxItems <= 0 Then maxItems = count
    If maxItems > count Then maxItems = count

    Dim parts() As String
    ReDim parts(0 To maxItems - 1)

    Dim i As Long
    For i = 1 To maxItems
        parts(i - 1) = CStr(sample(i))
    Next i

    Prest_SampleLog = Join(parts, " | ")
End Function

Private Sub Prest_EnsureCodigueraConfig()
    If Not mPrestUseCodigueraInit Then
        UseCodiguera = True
        mPrestUseCodigueraInit = True
    End If
End Sub

Public Sub Prest_SetUseCodiguera(ByVal enabled As Boolean)
    UseCodiguera = enabled
    mPrestUseCodigueraInit = True
End Sub

Private Sub GenerarReportePrestaciones()
    Dim prevCalc As XlCalculation, prevScr As Boolean, prevEv As Boolean
    Dim prevStatusBar As Variant
    Dim wsValores As Worksheet
    Dim wsReporte As Worksheet
    Dim filaInicio As Long, filaUlt As Long
    Dim fechaRecaud As Date
    Dim interCount As Long
    Dim asigKeyCount As Long
    Dim ejecKeyCount As Long
    Dim reportRows As Long
    Dim cp5Logged As Boolean
    Dim mesesInfo As String
    Dim t0 As Double: t0 = Timer
    cp5Logged = False

    mPrestAsignadosLeidas = 0
    mPrestAsignadosFiltradas = 0
    mPrestAsignadosConClave = 0
    mPrestEjecLeidas = 0
    mPrestEjecValidas = 0
    mPrestAsignadosIncluidos = 0
    Set mPrestAsignadosSample = New Collection
    Set mPrestEjecSample = New Collection
    On Error Resume Next
    Set mPrestUELogCounters = CreateObject("Scripting.Dictionary")
    If Err.Number = 0 Then mPrestUELogCounters.CompareMode = vbTextCompare
    Err.Clear
    On Error GoTo 0
    On Error Resume Next
    Set mPrestEjecMeses = CreateObject("Scripting.Dictionary")
    On Error GoTo 0
    If Not mPrestEjecMeses Is Nothing Then
        mPrestEjecMeses.RemoveAll
        On Error Resume Next
        mPrestEjecMeses.CompareMode = vbTextCompare
        On Error GoTo 0
    End If
    mPrestAsignadosFolder = ""
    mPrestEjecFolder = ""

    InitReportContext True
    Prest_EnsureCodigueraConfig

    prevCalc = Application.Calculation
    prevScr = Application.ScreenUpdating
    prevEv = Application.EnableEvents
    prevStatusBar = Application.StatusBar

    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual

    Set gLogBook = Nothing
    LogInitLegacy
    modLogLite.LogInit "Prestaciones", LOG_DEBUG, True
    LogAdd "INICIO", "GenerarReportePrestaciones"

    On Error GoTo EH

    ClearHeaderMapCache

    If Not gSilent Then gTieneDecisionInactivas = False
    If gSilent Then
        gProcesarInactivas = gDefaultInactivas
        gTieneDecisionInactivas = True
    End If

    LogPasoStart "PASO 0", "Inicio | Usuario=" & Environ$("Username")
    LogPasoEnd "PASO 0", "OK"

    LogPasoStart "PASO 1", "Valores base | Usuario=" & Environ$("Username")
    Paso1_PrepararDatosBase_Prestaciones wsValores
    Dim cp0Info As String
    cp0Info = "AsignadosFile=" & NzS(mPrestAsignadosPath) & " | AsigFolder=" & NzS(mPrestAsignadosFolder) & _
              " | EjecFolder=" & NzS(mPrestEjecFolder) & " | EjecSel=" & NzS(mPrestEjecPath)
    modLogLite.LogStep "CP0", "Rutas detectadas", cp0Info, LOG_INFO
    If Len(mPrestAsignadosPath) = 0 Or Len(mPrestEjecPath) = 0 Then GoTo FIN
    LogPasoEnd "PASO 1", "OK"

    Dim wbRep As Workbook
    Set wbRep = Application.Workbooks.Add(xlWBATWorksheet)
    MigrarLogAlReporte wbRep
    On Error Resume Next
    FormatearHojaLog Nothing
    On Error GoTo 0

    LogPasoStart "PASO 2", "Crear reporte"
    Paso2_CrearReportePrestaciones wsValores, wsReporte, filaInicio, filaUlt, wbRep
    If wsReporte Is Nothing Then GoTo FIN
    LogPasoEnd "PASO 2", "Filas=" & (filaUlt - filaInicio + 1)
    modLogLite.LogStep "CP1", "Asignados cargados", _
        "Leídas=" & CStr(mPrestAsignadosLeidas) & " | Válidas=" & CStr(mPrestAsignadosFiltradas), LOG_INFO
    modLogLite.LogStep "CP2", "Claves Asignados", "ConClave=" & CStr(mPrestAsignadosConClave), LOG_INFO

    LogPasoStart "PASO 3", "Ejecuciones"
    Paso3_CargarEjecucionesPrestaciones fechaRecaud
    LogPasoEnd "PASO 3", "Fecha=" & Format(fechaRecaud, "dd/mm/yyyy")
    Dim cp3Info As String
    Dim cp3Creation As Date
    If Len(mPrestEjecPath) > 0 Then
        On Error Resume Next
        cp3Creation = FileCreationDate(mPrestEjecPath)
        On Error GoTo 0
        cp3Info = NzS(mPrestEjecPath)
        If cp3Creation > 0 Then cp3Info = cp3Info & " | Creado=" & Format$(cp3Creation, "yyyy-mm-dd hh:nn:ss")
    Else
        cp3Info = "(sin archivo)"
    End If
    modLogLite.LogStep "CP3", "Ejecuciones fuente", cp3Info, LOG_INFO
    mesesInfo = Prest_FormatMesesLog()
    If Len(mesesInfo) = 0 Then mesesInfo = "(sin meses)"
    modLogLite.LogStep "CP3", "Ejecuciones cargadas", _
        "Leídas=" & CStr(mPrestEjecLeidas) & " | Válidas=" & CStr(mPrestEjecValidas) & " | Meses=" & mesesInfo, LOG_INFO
    asigKeyCount = 0
    ejecKeyCount = 0
    interCount = 0
    Dim key As Variant
    If Not mPrestAsignadosKeys Is Nothing Then asigKeyCount = mPrestAsignadosKeys.count
    If Not mPrestEjecKeys Is Nothing Then ejecKeyCount = mPrestEjecKeys.count
    If asigKeyCount > 0 And ejecKeyCount > 0 Then
        For Each key In mPrestAsignadosKeys.keys
            If mPrestEjecKeys.Exists(key) Then interCount = interCount + 1
        Next key
    End If
    If interCount = 0 Then
        modLogLite.LogStep "CP4", "Intersección", _
            "Asignados=" & CStr(asigKeyCount) & " | Ejec=" & CStr(ejecKeyCount) & " | Inter=0", LOG_WARN
        Dim sampleAsig As String
        Dim sampleEjec As String
        sampleAsig = Prest_SampleLog(mPrestAsignadosSample, 5)
        If Len(sampleAsig) = 0 Then sampleAsig = "(sin claves)"
        sampleEjec = Prest_SampleLog(mPrestEjecSample, 5)
        If Len(sampleEjec) = 0 Then sampleEjec = "(sin claves)"
        modLogLite.LogStep "CP4", "Muestras Asignados", sampleAsig, LOG_DEBUG
        modLogLite.LogStep "CP4", "Muestras Ejecuciones", sampleEjec, LOG_DEBUG
    Else
        modLogLite.LogStep "CP4", "Intersección", _
            "Asignados=" & CStr(asigKeyCount) & " | Ejec=" & CStr(ejecKeyCount) & " | Inter=" & CStr(interCount), LOG_INFO
    End If

    LogPasoStart "PASO 4", "Derivados + Guardar"
    PasoFinal_FinYGuardar_Prestaciones wsReporte, filaInicio, filaUlt, fechaRecaud
    LogPasoEnd "PASO 4", "OK"
    reportRows = mPrestAsignadosIncluidos
    If reportRows = 0 Then
        Dim causaMasProbable As String
        If interCount = 0 Then
            causaMasProbable = "intersección vacía"
        ElseIf mPrestAsignadosConClave = 0 Then
            causaMasProbable = "sin claves en asignados"
        ElseIf ejecKeyCount = 0 Then
            causaMasProbable = "sin claves en ejecuciones"
        ElseIf mPrestAsignadosFiltradas = 0 Then
            causaMasProbable = "sin asignados tras filtro"
        ElseIf mPrestEjecLeidas = 0 Then
            causaMasProbable = "sin ejecuciones cargadas"
        Else
            causaMasProbable = "sin datos disponibles"
        End If
        modLogLite.LogStep "CP5", "Volcado", "FilasReporte=0 | Causa=" & causaMasProbable, LOG_WARN
        cp5Logged = True
    Else
        modLogLite.LogStep "CP5", "Volcado", "FilasReporte=" & CStr(reportRows), LOG_INFO
        cp5Logged = True
    End If

FIN:
    Application.Calculation = prevCalc
    Application.ScreenUpdating = prevScr
    Application.EnableEvents = prevEv
    Application.StatusBar = "Reporte Prestaciones listo en " & Format(Timer - t0, "0.0") & " s."
    DoEvents
    Application.StatusBar = prevStatusBar

    If Not cp5Logged Then
        Dim fbRows As Long
        If filaUlt >= filaInicio And filaInicio > 0 Then
            fbRows = filaUlt - filaInicio + 1
        Else
            fbRows = 0
        End If
        If fbRows = 0 Then
            Dim fbCausa As String
            If interCount = 0 Then
                fbCausa = "intersección vacía"
            ElseIf mPrestAsignadosConClave = 0 Then
                fbCausa = "sin claves en asignados"
            ElseIf ejecKeyCount = 0 Then
                fbCausa = "sin claves en ejecuciones"
            ElseIf mPrestAsignadosFiltradas = 0 Then
                fbCausa = "sin asignados tras filtro"
            ElseIf mPrestEjecLeidas = 0 Then
                fbCausa = "sin ejecuciones cargadas"
            Else
                fbCausa = "sin datos disponibles"
            End If
            modLogLite.LogStep "CP5", "Volcado", "FilasReporte=0 | Causa=" & fbCausa, LOG_WARN
        Else
            modLogLite.LogStep "CP5", "Volcado", "FilasReporte=" & CStr(fbRows), LOG_INFO
        End If
    End If

    modLogLite.LogClose
    LogAdd "FIN", "OK", "Duración=" & Format(Timer - t0, "0.00") & "s"
    Exit Sub

EH:
    MsgBox "Error en GenerarReportePrestaciones (" & Err.Number & "): " & Err.Description, vbExclamation
    LogAdd "ERROR", "GenerarReportePrestaciones", "N=" & Err.Number & " - " & Err.Description
    modLogLite.LogError "GenerarReportePrestaciones", "Err=" & Err.Number & " - " & Err.Description
    Resume FIN
End Sub

Private Sub Paso1_PrepararDatosBase_Prestaciones(ByRef wsValores As Worksheet)
    Set wsValores = Nothing

    mPrestAsignadosPath = ""
    mPrestEjecPath = ""
    mPrestCodigueraPath = ""

    Dim base As String: base = EnsureSlash(SP_Base())
    Dim localAsignados As String
    localAsignados = CombinePathsStrict(base, "DatosDescargados\Asignados\Gastos")
    Dim rutaAsignados As String
    rutaAsignados = GetPathConFallback(P_ASIG_GASTOS, localAsignados)
    mPrestAsignadosFolder = rutaAsignados
    If Len(rutaAsignados) > 0 Then mPrestAsignadosPath = UltimoExcelPorCreacion(rutaAsignados)
    If Len(mPrestAsignadosPath) = 0 Then
        LogAdd "PREST_ASIG", "SIN FUENTE", "Carpeta=" & rutaAsignados
    Else
        LogAdd "PREST_ASIG", "FUENTE", mPrestAsignadosPath
    End If

    Dim localEjec As String
    localEjec = CombinePathsStrict(base, "DatosDescargados\DetalleRegistros\Ejecuciones")
    Dim rutaEjec As String
    rutaEjec = GetPathConFallback(P_EJEC, localEjec)
    mPrestEjecFolder = rutaEjec
    LogAdd "PREST_EJEC", "CARPETA", NzS(rutaEjec)
    If Len(rutaEjec) > 0 Then mPrestEjecPath = UltimoExcelPorCreacion(rutaEjec)
    If Len(mPrestEjecPath) = 0 Then
        LogAdd "PREST_EJEC", "SIN FUENTE", "Carpeta=" & rutaEjec
    Else
        LogAdd "PREST_EJEC", "FUENTE", Prest_SourceWithCreation(mPrestEjecPath)
    End If

    Dim localCodiguera As String
    localCodiguera = CombinePathsStrict(base, "Codiguera\" & ARCH_CODIGUERA)
    If Len(Dir$(localCodiguera)) > 0 Then
        mPrestCodigueraPath = localCodiguera
    ElseIf Len(Dir$(P_CODIGUERA)) > 0 Then
        mPrestCodigueraPath = P_CODIGUERA
    ElseIf Len(Dir$(IO_P_CODIGUERA)) > 0 Then
        mPrestCodigueraPath = IO_P_CODIGUERA
    Else
        LogAdd "PREST_CODIG", "SIN FUENTE", "Intento=" & localCodiguera
    End If
    If Len(mPrestCodigueraPath) > 0 Then LogAdd "PREST_CODIG", "FUENTE", mPrestCodigueraPath
End Sub

Private Sub Paso2_CrearReportePrestaciones(wsValores As Worksheet, _
                                           ByRef wsRep As Worksheet, _
                                           ByRef firstRow As Long, _
                                           ByRef lastRow As Long, _
                                           ByVal wb As Workbook)

    Set wsRep = wb.Sheets(1)
    wsRep.name = NOMBRE_HOJA_REP
    wsRep.Cells.Clear

    firstRow = 2
    lastRow = firstRow - 1

    Set dicDatos = CreateObject("Scripting.Dictionary")
    dicDatos.CompareMode = vbTextCompare
    Set dicPrestInfo = CreateObject("Scripting.Dictionary")
    dicPrestInfo.CompareMode = vbTextCompare
    Set mPrestAsignadosKeys = CreateObject("Scripting.Dictionary")
    mPrestAsignadosKeys.CompareMode = vbTextCompare
    Set mPrestEjecKeys = CreateObject("Scripting.Dictionary")
    mPrestEjecKeys.CompareMode = vbTextCompare
    Set mPrestCodigueraKeys = CreateObject("Scripting.Dictionary")
    mPrestCodigueraKeys.CompareMode = vbTextCompare
    Set mPrestAsignadosRegistros = CreateObject("Scripting.Dictionary")
    mPrestAsignadosRegistros.CompareMode = vbTextCompare
    Set mPrestEjecRegistros = CreateObject("Scripting.Dictionary")
    mPrestEjecRegistros.CompareMode = vbTextCompare

    If Len(mPrestAsignadosPath) = 0 Then Exit Sub

    Dim mesCorte As Long, procesarInactivas As Boolean
    GetPanelParams_Prest mesCorte, procesarInactivas
    If mesCorte < 1 Or mesCorte > 12 Then mesCorte = Month(Date)
    gMesPrestaciones = mesCorte

    Dim incluirInactivas As Boolean
    If gTieneDecisionInactivas Then
        incluirInactivas = (gProcesarInactivas <> vbNo)
    Else
        incluirInactivas = procesarInactivas
        gProcesarInactivas = IIf(incluirInactivas, vbYes, vbNo)
    End If

    Dim ejercicio As Long
    ejercicio = Prest_GetEjercicio()

    Prest_CargarAsignados ejercicio, mesCorte, incluirInactivas

    lastRow = firstRow + dicDatos.count - 1
End Sub

Private Sub Paso3_CargarEjecucionesPrestaciones(ByRef fechaRecaud As Date)
    fechaRecaud = 0
    If Len(mPrestEjecPath) = 0 Then
        LogAdd "PREST_EJEC", "SIN FUENTE", "No se cargaron ejecuciones"
        Exit Sub
    End If

    Dim incluirInactivas As Boolean
    incluirInactivas = (gProcesarInactivas <> vbNo)

    Dim ejercicio As Long
    ejercicio = Prest_GetEjercicio()

    Prest_CargarEjecuciones ejercicio, gMesPrestaciones, incluirInactivas, fechaRecaud
End Sub

Private Sub PasoFinal_FinYGuardar_Prestaciones( _
    ByVal wsRep As Worksheet, _
    ByRef firstRow As Long, _
    ByRef lastRow As Long, _
    ByVal fechaReporte As Date)

    If wsRep Is Nothing Then Exit Sub

    Dim mesResumen As Long
    mesResumen = gMesPrestaciones
    If mesResumen < 1 Or mesResumen > 12 Then mesResumen = 12

    Dim dicCod As Object
    If Not UseCodiguera Then
        LogAdd "PREST_CODIG", "DESHABILITADA", "Codiguera deshabilitada por config"
    Else
        Set dicCod = Prest_CargarCodiguera()
        Prest_LogCodigueraInterseccion dicCod
    End If

    Dim dicSinCod As Object
    If Not dicCod Is Nothing Then
        Set dicSinCod = CreateObject("Scripting.Dictionary")
        dicSinCod.CompareMode = vbTextCompare
    End If

    Dim clave As Variant
    If Not dicDatos Is Nothing Then
        For Each clave In dicDatos.keys
            Dim key As String: key = CStr(clave)
            Dim meta As Object
            Set meta = Prest_GetInfo(key)

            If dicCod Is Nothing Then
                meta(PREST_INFO_INCLUIR) = True
            ElseIf dicCod.Exists(key) Then
                Dim infoArr As Variant
                infoArr = dicCod(key)
                meta(PREST_INFO_NIVEL1) = NzS(infoArr(0))
                meta(PREST_INFO_NIVEL2) = NzS(infoArr(1))
                meta(PREST_INFO_NIVEL3) = NzS(infoArr(2))
                meta(PREST_INFO_NIVEL4) = NzS(infoArr(3))
                meta(PREST_INFO_NIVEL5) = NzS(infoArr(4))
                If Len(NzS(meta(PREST_INFO_DESC_SERV))) = 0 Then meta(PREST_INFO_DESC_SERV) = NzS(infoArr(5))
                If Len(NzS(meta(PREST_INFO_DESC_RAUX))) = 0 Then meta(PREST_INFO_DESC_RAUX) = NzS(infoArr(6))
                meta(PREST_INFO_INCLUIR) = CBool(infoArr(7))
            Else
                meta(PREST_INFO_INCLUIR) = False
                If Not dicSinCod Is Nothing Then dicSinCod(key) = True
            End If
        Next clave
    End If

    If Not dicSinCod Is Nothing Then Prest_LogSinCodiguera dicSinCod
    Prest_LogMetricas dicCod

    Dim commonKeys As Object
    Set commonKeys = CreateObject("Scripting.Dictionary")
    commonKeys.CompareMode = vbTextCompare

    If Not mPrestAsignadosKeys Is Nothing Then
        For Each clave In mPrestAsignadosKeys.keys
            Dim keyTxt As String: keyTxt = CStr(clave)
            If Not mPrestEjecKeys Is Nothing Then
                If mPrestEjecKeys.Exists(keyTxt) Then
                    If dicCod Is Nothing Then
                        commonKeys(keyTxt) = True
                    ElseIf dicCod.Exists(keyTxt) Then
                        commonKeys(keyTxt) = True
                    End If
                End If
            End If
        Next clave
    End If

    mPrestAsignadosIncluidos = commonKeys.count
    LogAdd "PREST_METRICAS", "Asignados incluidos", CStr(mPrestAsignadosIncluidos)
    LogAdd "PREST_METRICAS", "Asignados sin clasificar", "0"

    Prest_WriteInterseccionSheet wsRep, commonKeys, dicCod

    Dim fechaFinal As Date
    If fechaReporte > 0 Then
        fechaFinal = fechaReporte
    ElseIf gMesPrestaciones >= 1 And gMesPrestaciones <= 12 Then
        On Error Resume Next
        fechaFinal = DateSerial(Prest_GetEjercicio(), gMesPrestaciones, 1)
        On Error GoTo 0
        If fechaFinal = 0 Then fechaFinal = Date
    Else
        fechaFinal = Date
    End If

    firstRow = 2
    If mPrestAsignadosIncluidos > 0 Then
        lastRow = firstRow + mPrestAsignadosIncluidos - 1
    Else
        lastRow = firstRow - 1
    End If

    GuardarReportePrestaciones wsRep, fechaFinal
End Sub

'*** CAMBIO PRESTACIONES: Resumen de claves por llave presupuestal'

Private Function Prest_GetEjercicio() As Long
    Dim v As Variant
    On Error Resume Next
    If dicParametros Is Nothing Then Set dicParametros = CreateObject("Scripting.Dictionary")
    v = dicParametros("Ejercicio")
    On Error GoTo 0
    If IsNumeric(v) Then
        Prest_GetEjercicio = CLng(v)
        If Prest_GetEjercicio = 0 Then Prest_GetEjercicio = Year(Date)
    Else
        Prest_GetEjercicio = Year(Date)
    End If
End Function

Private Function Prest_EsActiva(ByVal estado As Variant) As Boolean
    Dim t As String
    t = LCase$(TrimSafe(estado))
    t = Replace$(t, ChrW$(237), "i")
    t = Replace$(t, ChrW$(205), "i")
    t = Replace$(t, " ", "")
    Prest_EsActiva = (t = "activa")
End Function

'*** CAMBIO PRESTACIONES: Normalización de tokens sin descartes'
Private Function Prest_NormalizeUE(ByVal raw As Variant) As String
    Prest_NormalizeUE = UE_Normalizada(NzStr(raw))
End Function

Private Sub Prest_LogUENormalization(ByVal source As String, ByVal rawValue As Variant, ByVal normalizedValue As String)
    If mPrestUELogCounters Is Nothing Then Exit Sub

    Dim srcKey As String
    srcKey = NzS(source)
    If Len(srcKey) = 0 Then srcKey = "(fuente)"

    Dim count As Long
    If mPrestUELogCounters.Exists(srcKey) Then count = CLng(mPrestUELogCounters(srcKey))

    If count < 3 Then
        LogAdd "PREST_DEBUG", "UE_Normalizada", _
               "Fuente=" & srcKey & " | Raw='" & NzS(rawValue) & "' ? '" & normalizedValue & "'"
    End If

    mPrestUELogCounters(srcKey) = count + 1
End Sub

Private Function Prest_ReadComponent(ByVal raw As Variant, ByVal fieldName As String, ByVal rowIndex As Long, _
                                     ByVal logTag As String, ByRef rejectCounter As Long, _
                                     Optional ByVal useDigitos4 As Boolean = False, _
                                     Optional ByVal allowZeroWhenBlank As Boolean = False) As String
    Dim rawTxt As String
    rawTxt = TrimSafe(raw)
    If Len(rawTxt) = 0 Then
        If allowZeroWhenBlank Then
            Prest_ReadComponent = "0"
            Exit Function
        End If

        rejectCounter = rejectCounter + 1
        LogAdd logTag, "RECHAZO_" & fieldName, "Fila=" & CStr(rowIndex) & " sin valor"
        Exit Function
    End If

    Dim token As String
    token = Prest_NormalizeCode(raw, fieldName, rowIndex, logTag, useDigitos4)

    Dim wasFallback As Boolean
    Dim numericValue As Long
    numericValue = CLngFast(token, 0, wasFallback)
    If wasFallback Then
        rejectCounter = rejectCounter + 1
        LogAdd logTag, "RECHAZO_" & fieldName, _
               "Fila=" & CStr(rowIndex) & " valor='" & NzS(raw) & "' inválido"
        Exit Function
    End If

    Prest_ReadComponent = CStr(numericValue)
End Function

Private Function Prest_ReadUEComponent(ByVal raw As Variant, ByVal rowIndex As Long, _
                                       ByVal logTag As String, ByRef rejectCounter As Long) As String
    Dim rawTxt As String
    rawTxt = TrimSafe(raw)
    If Len(rawTxt) = 0 Then
        rejectCounter = rejectCounter + 1
        LogAdd logTag, "RECHAZO_UE", "Fila=" & CStr(rowIndex) & " sin valor"
        Exit Function
    End If

    Dim normalized As String
    normalized = Prest_NormalizeUE(raw)

    Dim wasFallback As Boolean
    Dim numericValue As Long
    numericValue = CLngFast(normalized, 0, wasFallback)
    If wasFallback Then
        rejectCounter = rejectCounter + 1
        LogAdd logTag, "RECHAZO_UE", "Fila=" & CStr(rowIndex) & " valor='" & NzS(raw) & "' inválido"
        Exit Function
    End If

    Prest_ReadUEComponent = CStr(numericValue)
End Function

Private Function Prest_RawText(ByVal value As Variant) As String
    If IsError(value) Then
        Prest_RawText = ""
        Exit Function
    End If

    If IsNull(value) Then
        Prest_RawText = ""
        Exit Function
    End If

    On Error Resume Next
    Prest_RawText = CStr(value)
    If Err.Number <> 0 Then
        Err.Clear
        Prest_RawText = ""
    End If
    On Error GoTo 0
End Function

Private Function Prest_NormalizeCode(ByVal raw As Variant, ByVal fieldName As String, ByVal rowIndex As Long, ByVal logTag As String, Optional ByVal useDigitos4 As Boolean = False, Optional ByVal isOptional As Boolean = False) As String
    Dim txt As String
    txt = Prest_RemoveAccents(TrimSafe(raw))

    Dim normalized As String
    If Len(txt) = 0 Then
        normalized = "0"
        LogAdd logTag, "Clave vacía normalizada", "Fila=" & rowIndex & " Campo=" & fieldName & " Valor=(vacío) -> '0'"
    Else
        normalized = NormalizeKeyTokenZero(txt, useDigitos4)
        If normalized = "0" Then
            LogAdd logTag, "Clave vacía normalizada", "Fila=" & rowIndex & " Campo=" & fieldName & " Valor='" & txt & "' -> '0'"
        End If
    End If

    Prest_NormalizeCode = normalized
End Function

Private Function Prest_NewRow13() As Variant
    Dim arr(0 To 12) As Double
    Prest_NewRow13 = arr
End Function

Private Function Prest_FillRowFromArray(ByRef dest() As Double, ByVal source As Variant) As Boolean
    Dim lb As Long, ub As Long

    If Not IsArray(source) Then Exit Function

    On Error Resume Next
    lb = LBound(source)
    ub = UBound(source)
    If Err.Number <> 0 Then
        Err.Clear
        On Error GoTo 0
        Exit Function
    End If
    On Error GoTo 0

    Dim i As Long, idx As Long
    For i = 0 To 12
        idx = lb + i
        If idx >= lb And idx <= ub Then dest(i) = NzD(source(idx))
    Next i

    Prest_FillRowFromArray = True
End Function

Private Function Prest_FillRowFromObject(ByRef dest() As Double, ByVal source As Object) As Boolean
    If source Is Nothing Then Exit Function

    Dim ok As Boolean
    Dim meses As Variant
    Dim lb As Long, ub As Long
    Dim mm As Long

    On Error Resume Next

    dest(0) = NzD(CallByName(source, "Asignado", VbGet))
    If Err.Number = 0 Then ok = True Else Err.Clear

    meses = CallByName(source, "Mes", VbGet)
    If Err.Number = 0 Then
        If IsArray(meses) Then
            lb = LBound(meses)
            ub = UBound(meses)
            For mm = 1 To 12
                If mm >= lb And mm <= ub Then dest(mm) = NzD(meses(mm))
            Next mm
            ok = True
        Else
            For mm = 1 To 12
                dest(mm) = NzD(CallByName(source, "Mes", VbGet, mm))
                If Err.Number <> 0 Then
                    Err.Clear
                    ok = False
                    Exit For
                End If
            Next mm
            If mm > 12 Then ok = True
        End If
    Else
        Err.Clear
    End If

    On Error GoTo 0
    Prest_FillRowFromObject = ok
End Function

Private Function Prest_ToRow13(ByVal value As Variant, ByVal key As Variant) As Variant
    Dim row(0 To 12) As Double

    If Not Prest_FillRowFromArray(row, value) Then
        If IsObject(value) Then
            Call Prest_FillRowFromObject(row, value)
        End If
    End If

    Prest_ToRow13 = row
End Function

Private Function Prest_GetRow13(ByVal dic As Object, ByVal key As String) As Variant
    Dim row13 As Variant
    If dic Is Nothing Then
        row13 = Prest_NewRow13()
    ElseIf dic.Exists(key) Then
        row13 = Prest_ToRow13(dic(key), key)
        dic(key) = row13
    Else
        row13 = Prest_NewRow13()
    End If
    Prest_GetRow13 = row13
End Function

Private Sub Prest_SaveRow13(ByVal dic As Object, ByVal key As String, ByVal row13 As Variant)
    If dic Is Nothing Then Exit Sub
    dic(key) = Prest_ToRow13(row13, key)
End Sub

Private Function Prest_GetRecord(ByVal key As String) As Variant
    Prest_GetRecord = Prest_GetRow13(dicDatos, key)
End Function

Private Function Prest_GetInfo(ByVal key As String) As Object
    If dicPrestInfo Is Nothing Then
        Set dicPrestInfo = CreateObject("Scripting.Dictionary")
        dicPrestInfo.CompareMode = vbTextCompare
    End If

    Dim info As Object
    If dicPrestInfo.Exists(key) Then
        Set info = dicPrestInfo(key)
    Else
        Set info = CreateObject("Scripting.Dictionary")
        info.CompareMode = vbTextCompare
        info(PREST_INFO_EJERCICIO) = ""
        info(PREST_INFO_DESC_SERV) = ""
        info(PREST_INFO_DESC_RAUX) = ""
        info(PREST_INFO_DESC_UE) = ""
        info(PREST_INFO_UE_TEXT) = ""
        info(PREST_INFO_NIVEL1) = ""
        info(PREST_INFO_NIVEL2) = ""
        info(PREST_INFO_NIVEL3) = ""
        info(PREST_INFO_NIVEL4) = ""
        info(PREST_INFO_NIVEL5) = ""
        info(PREST_INFO_INCLUIR) = False
        info(PREST_INFO_CLASIF_CAUSA) = ""
        dicPrestInfo.Add key, info
    End If

    Set Prest_GetInfo = info
End Function

Private Function Prest_SplitKey(ByVal key As String) As Variant
    Dim tokens() As String
    tokens = Split(CStr(key), "-")
    Dim parts(0 To 11) As String
    Dim i As Long
    For i = 0 To 11
        If i <= UBound(tokens) Then
            parts(i) = NzS(tokens(i))
        Else
            parts(i) = ""
        End If
    Next i
    Prest_SplitKey = parts
End Function

Private Function Prest_TryParseDouble(ByVal value As Variant, ByRef result As Double) As Boolean
    If IsError(value) Or IsNull(value) Then Exit Function

    If IsNumeric(value) Then
        result = CDbl(value)
        Prest_TryParseDouble = True
        Exit Function
    End If

    Dim txt As String
    txt = Trim$(CStr(value))
    If Len(txt) = 0 Then Exit Function

    If IsNumeric(txt) Then
        result = CDbl(txt)
        Prest_TryParseDouble = True
    Else
        result = CDbl(val(txt))
        Prest_TryParseDouble = True
    End If
End Function

Private Sub Prest_AssignMetaDouble(ByVal info As Object, ByVal fieldName As String, ByVal value As Variant)
    Dim parsed As Double
    If Prest_TryParseDouble(value, parsed) Then info(fieldName) = parsed
End Sub

Private Sub Prest_AssignMetaString(ByVal info As Object, ByVal fieldName As String, ByVal value As Variant)
    Dim textValue As String
    textValue = Trim$(NzS(value))
    If Len(textValue) = 0 Then Exit Sub
    If Len(NzS(info(fieldName))) = 0 Then info(fieldName) = textValue
End Sub

Private Function Prest_FindHeaderColumn(ByVal headerLookup As Object, ByVal aliases As Variant) As Long
    If headerLookup Is Nothing Then Exit Function

    Dim names As Variant
    If IsArray(aliases) Then
        names = aliases
    Else
        names = Array(CStr(aliases))
    End If

    Dim idx As Long, candidate As String
    For idx = LBound(names) To UBound(names)
        candidate = Trim$(CStr(names(idx)))
        If Len(candidate) > 0 Then
            If headerLookup.Exists(candidate) Then
                Prest_FindHeaderColumn = headerLookup(candidate)
                Exit Function
            End If
        End If
    Next idx
End Function

Private Sub Prest_CargarAsignados(ByVal ejercicio As Long, ByVal mesCorte As Long, ByVal incluirInactivas As Boolean)
    Dim wb As Workbook
    Dim wbAsig As Workbook
    Dim wsSrc As Worksheet, ws As Worksheet
    On Error GoTo FIN
    LogAdd "PREST_FUENTE", "AsignadosPath", Prest_SourceWithCreation(mPrestAsignadosPath)
    Set wb = Workbooks.Open(fileName:=mPrestAsignadosPath, readOnly:=True, UpdateLinks:=0, AddToMru:=False)
    Set wbAsig = wb

    Dim cFinac As Long, cDerF As Long, cPG As Long, cSpg As Long, cProy As Long
    Dim cRubro As Long, cRAux As Long, cUE As Long, cObra As Long, cDerObra As Long, cServ As Long, cSniip As Long, cAsig As Long
    Dim cDescRubro As Long, cDescServ As Long, cDescUE As Long
    Dim scannedSheets As String
    Dim headerScan As Variant
    Dim headerRowFound As Long
    Dim selectedHeaderRow As Long
    Dim h As Object
    Dim faltanReq As String
    Dim faltanOpt As String

    Const HEADER_SCAN_LIMIT As Long = 30

    Set wsSrc = Nothing
    scannedSheets = ""
    For Each ws In wbAsig.Worksheets
        If Len(scannedSheets) > 0 Then scannedSheets = scannedSheets & ", "
        scannedSheets = scannedSheets & ws.name

        headerScan = Array(Split(PREST_ALIAS_ASIG_PG, "|"), _
                           Split(PREST_ALIAS_ASIG_SPG, "|"), _
                           Split(PREST_ALIAS_ASIG_ASIGNADO, "|"))
        If Not FindHeaderRow_HMap(ws, headerScan, HEADER_SCAN_LIMIT, headerRowFound) Then
            LogAdd "PREST_ASIG_HDR_SCAN_FAIL", ws.name, "Requeridos=PG/Spg/Asignado"
            GoTo NextSheet
        End If

        Set h = HeaderMapCached(ws, headerRowFound)
        Call LogHeaderMap(ws, h, "PREST_HDRMAP_ASIG", _
                          "Finac", "Der-F", "PG", "Spg", "Proy", "Rubro", "R. Aux", "UE", _
                          "Obra", "Der. Obra", "Serv", "SNIIP", "Asignado", _
                          "Descripción R.Aux.", "Descripción Serv.", "Desc UE")

        cFinac = GetCol(h, Split(PREST_ALIAS_ASIG_FINAC, "|"))
        cDerF = GetCol(h, Split(PREST_ALIAS_ASIG_DERF, "|"))
        cPG = GetCol(h, Split(PREST_ALIAS_ASIG_PG, "|"))
        cSpg = GetCol(h, Split(PREST_ALIAS_ASIG_SPG, "|"))
        cProy = GetCol(h, Split(PREST_ALIAS_ASIG_PROY, "|"))
        cRubro = GetCol(h, Split(PREST_ALIAS_ASIG_RUBRO, "|"))
        cRAux = GetCol(h, Split(PREST_ALIAS_ASIG_RAUX, "|"))
        cUE = GetCol(h, Split(PREST_ALIAS_ASIG_UE, "|"))
        cObra = GetCol(h, Split(PREST_ALIAS_ASIG_OBRA, "|"))
        cDerObra = GetCol(h, Split(PREST_ALIAS_ASIG_DEROBRA, "|"))
        cServ = GetCol(h, Split(PREST_ALIAS_ASIG_SERV, "|"))
        cSniip = GetCol(h, Split(PREST_ALIAS_ASIG_SNIP, "|"))
        cAsig = GetCol(h, Split(PREST_ALIAS_ASIG_ASIGNADO, "|"))
        cDescRubro = GetCol(h, Split(PREST_ALIAS_ASIG_DESC_RAUX, "|"))
        cDescServ = GetCol(h, Split(PREST_ALIAS_ASIG_DESC_SERV, "|"))
        cDescUE = GetCol(h, Split(PREST_ALIAS_ASIG_DESC_UE, "|"))

        faltanReq = Join(Prest_HeadersFaltantes(Array( _
            "FINAC", cFinac, "DERF", cDerF, "PG", cPG, "SPG", cSpg, _
            "PROY", cProy, "RUBRO", cRubro, "RAUX", cRAux, "UE", cUE, _
            "OBRA", cObra, "DEROBRA", cDerObra, "SERV", cServ, "SNIP/SNIIP", cSniip, _
            "ASIGNADO", cAsig)), ", ")

        If cFinac * cDerF * cPG * cSpg * cProy * cRubro * cRAux * cUE * cObra * cDerObra * cServ * cSniip * cAsig = 0 Then
            modLogLite.LogStep "CP1a", "Asignados headers faltantes", _
                "Hoja=" & ws.name & " | faltan=" & faltanReq, LOG_WARN
            LogAdd "PREST_ASIG_HEADERS_FALTAN", ws.name, faltanReq
            GoTo NextSheet
        End If

        faltanOpt = Join(Prest_HeadersFaltantes(Array( _
            "DESC_R.AUX", cDescRubro, "DESC_SERV", cDescServ, "DESC_UE", cDescUE)), ", ")
        If Len(faltanOpt) > 0 Then LogAdd "PREST_ASIG_HEADER_OPCIONAL_FALTA", ws.name, faltanOpt

        Set wsSrc = ws
        selectedHeaderRow = headerRowFound
        LogAdd "PREST_ASIG_HDR", "Seleccionada", wsSrc.name & _
              " | headerRow=" & selectedHeaderRow & _
              " | Finac=" & cFinac & " Der-F=" & cDerF & " PG=" & cPG & " Spg=" & cSpg & _
              " Proy=" & cProy & " Rubro=" & cRubro & " R.Aux=" & cRAux & " UE=" & cUE & _
              " Obra=" & cObra & " Der.Obra=" & cDerObra & " Serv=" & cServ & " SNIIP=" & cSniip & _
              " Asignado=" & cAsig
        Exit For

NextSheet:
        Set h = Nothing
    Next ws

    If wsSrc Is Nothing Then
        LogAdd "PREST_ASIG_NO_SHEET", "Escaneadas", scannedSheets
        GoTo FIN
    End If

    Dim lastRow As Long
    Dim hdrRow As Long
    Dim colsBase() As Long
    Dim lastRowMeta As Long
    Dim lastAsig As Long

    hdrRow = selectedHeaderRow
    If hdrRow <= 0 Then hdrRow = headerRow()
    colsBase = Array(cPG, cSpg, cUE, cRubro, cRAux, cFinac, cDerF, cProy, cObra, cDerObra, cServ, cSniip, cAsig)
    lastRowMeta = LastRowFromCols(wsSrc, hdrRow, colsBase)
    lastAsig = wsSrc.Cells(wsSrc.Rows.count, cAsig).End(xlUp).row
    lastRow = IIf(lastRowMeta > lastAsig, lastRowMeta, lastAsig)
    LogAdd "PREST_ASIG_LASTROW_META", "Hoja", wsSrc.name & " | headerRow=" & hdrRow & " | lastRow(meta)=" & lastRowMeta
    LogAdd "PREST_ASIG_LASTROW_ASIG", "Hoja", wsSrc.name & " | lastRow(Asignado)=" & lastAsig
    On Error Resume Next
    LogAdd "PREST_ASIG_LASTROW", "Hoja", wsSrc.name & " | lastRow=" & lastRow
    On Error GoTo FIN

    Dim seenSPG As Object
    Set seenSPG = CreateObject("Scripting.Dictionary")
    seenSPG.CompareMode = vbTextCompare

    Dim sampleKeys As Collection
    Set sampleKeys = New Collection

    Dim rech_inactiva As Long
    Dim rech_norm_finac As Long, rech_norm_derf As Long, rech_norm_pg As Long
    Dim rech_norm_spg As Long, rech_norm_proy As Long, rech_norm_rubro As Long
    Dim rech_norm_raux As Long, rech_norm_ue As Long
    Dim rech_norm_obra As Long, rech_norm_derobra As Long, rech_norm_serv As Long, rech_norm_sniip As Long

    mPrestAsignadosFiltradas = 0
    mPrestAsignadosConClave = 0
    mPrestAsignadosLeidas = 0
    If lastRow >= hdrRow + 1 Then
        mPrestAsignadosLeidas = lastRow - hdrRow
    End If

    modLogLite.LogStep "CP1b", "Asignados lastRow", "header=" & hdrRow & " | lastRow=" & lastRow & " | filas=" & (lastRow - hdrRow), LOG_DEBUG

    Dim r As Long
    Dim pgValue As Variant, spgValue As Variant
    Dim pgNum As Double
    Dim spgVal As Double, key As String, CanonKey As String, asigVal As Double
    Dim p As Long, codUE As String

    Dim pgTxt As String, spgTxt As String
    Dim finacTxt As String, derFTxt As String, proyTxt As String
    Dim rubroTxt As String, rauxTxt As String, obraTxt As String
    Dim derObraTxt As String, servTxt As String, sniipTxt As String
    Dim cellValue As Variant, ueValue As Variant, asignadoValue As Variant
    Dim asignadoTxt As String
    Dim row13 As Variant
    Dim ueTextOriginal As String, ueDesc As String
    Dim meta As Object
    Dim descUEValue As String

    For r = hdrRow + 1 To lastRow
        pgTxt = ""
        spgTxt = ""
        pgValue = wsSrc.Cells(r, cPG).Value2
        pgNum = 0#
        If Not IsError(pgValue) Then
            If Not IsNull(pgValue) Then
                pgTxt = CStr(pgValue)
                pgNum = val(wsSrc.Cells(r, cPG).Value2)
            Else
                pgNum = 0#
            End If
        End If

        If pgNum = PREST_PG Then
            spgValue = wsSrc.Cells(r, cSpg).Value2
            spgVal = 0#
            If Not IsError(spgValue) Then
                If Not IsNull(spgValue) Then
                    spgTxt = CStr(spgValue)
                    spgVal = val(wsSrc.Cells(r, cSpg).Value2)
                Else
                    spgVal = 0#
                End If
            End If

            If spgVal = 51 Or spgVal = 55 Or spgVal = 57 Or spgVal = 59 Then
                Prest_AddSeenSPG seenSPG, spgTxt

                ueValue = wsSrc.Cells(r, cUE).Value2
                ueTextOriginal = ""
                ueDesc = ""
                If Not IsError(ueValue) And Not IsNull(ueValue) Then
                    ueTextOriginal = CStr(ueValue)
                    p = InStr(1, ueTextOriginal, "-")
                    If p > 0 Then ueDesc = Trim$(Mid$(ueTextOriginal, p + 1))
                End If

                codUE = Prest_NormalizeUE(ueValue)
                If codUE = "0" Then
                    rech_norm_ue = rech_norm_ue + 1
                    LogAdd "PREST_ASIG", "RECHAZO_UE", _
                           "Fila=" & CStr(r) & " valor='" & NzS(ueValue) & "' inválido"
                    GoTo NextAsignado
                End If
                Prest_LogUENormalization "Asignados", ueTextOriginal, codUE

                finacTxt = ""
                derFTxt = ""
                proyTxt = ""
                rubroTxt = ""
                rauxTxt = ""
                obraTxt = ""
                derObraTxt = ""
                servTxt = ""
                sniipTxt = ""

                cellValue = wsSrc.Cells(r, cFinac).Value2
                If Not IsError(cellValue) And Not IsNull(cellValue) Then finacTxt = CStr(cellValue)
                cellValue = wsSrc.Cells(r, cDerF).Value2
                If Not IsError(cellValue) And Not IsNull(cellValue) Then derFTxt = CStr(cellValue)
                cellValue = wsSrc.Cells(r, cProy).Value2
                If Not IsError(cellValue) And Not IsNull(cellValue) Then proyTxt = CStr(cellValue)
                cellValue = wsSrc.Cells(r, cRubro).Value2
                If Not IsError(cellValue) And Not IsNull(cellValue) Then rubroTxt = CStr(cellValue)
                cellValue = wsSrc.Cells(r, cRAux).Value2
                If Not IsError(cellValue) And Not IsNull(cellValue) Then rauxTxt = CStr(cellValue)
                cellValue = wsSrc.Cells(r, cObra).Value2
                If Not IsError(cellValue) And Not IsNull(cellValue) Then obraTxt = CStr(cellValue)
                cellValue = wsSrc.Cells(r, cDerObra).Value2
                If Not IsError(cellValue) And Not IsNull(cellValue) Then derObraTxt = CStr(cellValue)
                cellValue = wsSrc.Cells(r, cServ).Value2
                If Not IsError(cellValue) And Not IsNull(cellValue) Then servTxt = CStr(cellValue)
                cellValue = wsSrc.Cells(r, cSniip).Value2
                If Not IsError(cellValue) And Not IsNull(cellValue) Then sniipTxt = CStr(cellValue)

                key = finacTxt & "-" & _
                      derFTxt & "-" & _
                      pgTxt & "-" & _
                      spgTxt & "-" & _
                      proyTxt & "-" & _
                      rubroTxt & "-" & _
                      rauxTxt & "-" & _
                      codUE & "-" & _
                      obraTxt & "-" & _
                      derObraTxt & "-" & _
                      servTxt & "-" & _
                      sniipTxt

                CanonKey = Prest_CanonizeKeyString(key)
                If Len(CanonKey) = 0 Then GoTo NextAsignado

                asigVal = 0#
                asignadoTxt = ""
                asignadoValue = wsSrc.Cells(r, cAsig).Value2
                If Not IsError(asignadoValue) Then
                    If Not IsNull(asignadoValue) Then
                        asignadoTxt = CStr(asignadoValue)
                        asigVal = val(wsSrc.Cells(r, cAsig).Value2)
                    End If
                End If

                mPrestAsignadosFiltradas = mPrestAsignadosFiltradas + 1
                mPrestAsignadosConClave = mPrestAsignadosConClave + 1
                If Not mPrestAsignadosSample Is Nothing Then
                    If mPrestAsignadosSample.count < 5 Then mPrestAsignadosSample.Add CanonKey
                End If

                Set meta = Prest_GetInfo(CanonKey)
                If Len(ueTextOriginal) > 0 Then
                    If Len(NzS(meta(PREST_INFO_UE_TEXT))) = 0 Then meta(PREST_INFO_UE_TEXT) = ueTextOriginal
                End If
                descUEValue = ""
                If cDescUE > 0 Then descUEValue = Trim$(NzS(wsSrc.Cells(r, cDescUE).Value2))
                If Len(descUEValue) = 0 Then descUEValue = ueDesc
                Prest_AssignMetaString meta, PREST_INFO_DESC_UE, descUEValue
                If cDescServ > 0 Then Prest_AssignMetaString meta, PREST_INFO_DESC_SERV, wsSrc.Cells(r, cDescServ).Value2
                If cDescRubro > 0 Then Prest_AssignMetaString meta, PREST_INFO_DESC_RAUX, wsSrc.Cells(r, cDescRubro).Value2

                row13 = Prest_GetRow13(dicDatos, CanonKey)
                row13(0) = NzD(row13(0)) + asigVal
                If Not mPrestAsignadosRegistros Is Nothing Then
                    Dim asignadosRegs As Long
                    If mPrestAsignadosRegistros.Exists(CanonKey) Then asignadosRegs = CLng(mPrestAsignadosRegistros(CanonKey))
                    mPrestAsignadosRegistros(CanonKey) = asignadosRegs + 1
                End If
                Prest_SaveRow13 dicDatos, CanonKey, row13
                mPrestAsignadosKeys(CanonKey) = True

                If sampleKeys.count < 3 Then sampleKeys.Add CanonKey
NextAsignado:
            End If
        End If
    Next r
    Dim spgList As Variant
    Dim spgLog As String
    spgList = seenSPG.keys
    If IsArray(spgList) Then
        Prest_SortVariantArray spgList
        spgLog = Prest_JoinValues(spgList)
    Else
        spgLog = ""
    End If
    LogAdd "PREST_DEBUG", "SPG_Vistos_Asignados", spgLog

    Dim sampleLog As String
    If sampleKeys.count > 0 Then
        Dim sampleParts() As String
        ReDim sampleParts(0 To sampleKeys.count - 1)
        Dim sampleIdx As Long
        For sampleIdx = 1 To sampleKeys.count
            sampleParts(sampleIdx - 1) = CStr(sampleKeys(sampleIdx))
        Next sampleIdx
        sampleLog = Join(sampleParts, " | ")
    Else
        sampleLog = ""
    End If
    LogAdd "PREST_DEBUG", "Claves_Asignados", sampleLog

    Dim wsOut As Worksheet
    Dim k As Variant, parts As Variant
    Dim arr() As Variant
    Dim outRow As Variant
    Dim idx As Long

    On Error Resume Next
    Set wsOut = ThisWorkbook.Worksheets("Valores asignados")
    On Error GoTo 0
    If wsOut Is Nothing Then
        Set wsOut = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Sheets(ThisWorkbook.Sheets.count))
        wsOut.name = "Valores asignados"
    End If
    wsOut.Cells.Clear

    wsOut.Range("A1").Resize(1, 13).value = Array("Finac", "Der-F", "PG", "Spg", "Proy", "Rubro", "R. Aux", "cod UE", "Obra", "Der. Obra", "Serv", "SNIIP", "Asignado")

    If Not dicDatos Is Nothing Then
        If dicDatos.count > 0 Then
            ReDim arr(1 To dicDatos.count, 1 To 13)
            idx = 0
            For Each k In dicDatos.keys
                idx = idx + 1
                parts = Split(CStr(k), "-")
                If UBound(parts) >= 11 Then
                    arr(idx, 1) = parts(0)
                    arr(idx, 2) = parts(1)
                    arr(idx, 3) = parts(2)
                    arr(idx, 4) = parts(3)
                    arr(idx, 5) = parts(4)
                    arr(idx, 6) = parts(5)
                    arr(idx, 7) = parts(6)
                    arr(idx, 8) = parts(7)
                    arr(idx, 9) = parts(8)
                    arr(idx, 10) = parts(9)
                    arr(idx, 11) = parts(10)
                    arr(idx, 12) = parts(11)
                End If
                outRow = Prest_GetRow13(dicDatos, CStr(k))
                arr(idx, 13) = NzD(outRow(0))
            Next k
            wsOut.Range("A2").Resize(dicDatos.count, 13).value = arr
        Else
            wsOut.Range("A2").value = "Sin datos"
        End If
    Else
        wsOut.Range("A2").value = "Sin datos"
    End If

    LogAdd "PREST_METRICAS", "Asignados", CStr(dicDatos.count)
    LogAdd "PREST_DESCARTES", "Asignados.rech_inactiva", CStr(rech_inactiva)
    LogAdd "PREST_DESCARTES", "Asignados.rech_norm_finac", CStr(rech_norm_finac)
    LogAdd "PREST_DESCARTES", "Asignados.rech_norm_derf", CStr(rech_norm_derf)
    LogAdd "PREST_DESCARTES", "Asignados.rech_norm_pg", CStr(rech_norm_pg)
    LogAdd "PREST_DESCARTES", "Asignados.rech_norm_spg", CStr(rech_norm_spg)
    LogAdd "PREST_DESCARTES", "Asignados.rech_norm_proy", CStr(rech_norm_proy)
    LogAdd "PREST_DESCARTES", "Asignados.rech_norm_rubro", CStr(rech_norm_rubro)
    LogAdd "PREST_DESCARTES", "Asignados.rech_norm_raux", CStr(rech_norm_raux)
    LogAdd "PREST_DESCARTES", "Asignados.rech_norm_ue", CStr(rech_norm_ue)
    LogAdd "PREST_DESCARTES", "Asignados.rech_norm_obra", CStr(rech_norm_obra)
    LogAdd "PREST_DESCARTES", "Asignados.rech_norm_derobra", CStr(rech_norm_derobra)
    LogAdd "PREST_DESCARTES", "Asignados.rech_norm_serv", CStr(rech_norm_serv)
    LogAdd "PREST_DESCARTES", "Asignados.rech_norm_sniip", CStr(rech_norm_sniip)

FIN:
    On Error Resume Next
    If Not wb Is Nothing Then wb.Close saveChanges:=False
    On Error GoTo 0
End Sub


Private Sub Prest_CargarEjecuciones(ByVal ejercicio As Long, ByVal mesCorte As Long, ByVal incluirInactivas As Boolean, ByRef fechaMax As Date)
    Dim wb As Workbook, ws As Worksheet
    On Error GoTo FIN
    LogAdd "PREST_FUENTE", "EjecPath", Prest_SourceWithCreation(mPrestEjecPath)
    Set wb = Workbooks.Open(fileName:=mPrestEjecPath, readOnly:=True, UpdateLinks:=0, AddToMru:=False)
    Set ws = SelectSheetByHeader(wb, Array("PG", "Spg", "Importe"))
    If ws Is Nothing Then Set ws = wb.Worksheets(1)
    If Not ws Is Nothing Then LogAdd "PREST_EJEC", "HOJA", ws.name

    Dim headerRow As Long
    Dim headerScan As Variant
    Const HEADER_SCAN_LIMIT As Long = 20

    headerScan = Array(Split(PREST_ALIAS_EJEC_PG, "|"), _
                       Split(PREST_ALIAS_EJEC_SPG, "|"), _
                       Split(PREST_ALIAS_EJEC_UE, "|"))
    If Not FindHeaderRow_HMap(ws, headerScan, HEADER_SCAN_LIMIT, headerRow) Then
        Dim headerMsg As String
        headerMsg = "Hoja=" & ws.name & " | scan=" & HEADER_SCAN_LIMIT & " | Requeridos=PG/Spg/UE"
        modLogLite.LogStep "CP3", "Ejec headers", _
            "No se encontró fila de encabezados con PG/Spg/UE (primeras " & HEADER_SCAN_LIMIT & " filas)", LOG_WARN
        LogAdd "PREST_EJEC", "HEADER_ROW_NO_ENCONTRADO", headerMsg
        mPrestEjecLeidas = 0
        mPrestEjecValidas = 0
        GoTo FIN
    End If

    Dim h As Object: Set h = HeaderMapCached(ws, headerRow)
    ' DIAGNOSTICO: trazar columnas clave de Prest ejecuciones
    Call LogHeaderMap(ws, h, "PREST_HDRMAP_EJEC", _
                      "PG", "Spg", "UE", "Importe", "Fecha valor")
    If h Is Nothing Then GoTo FIN
    Dim cFinac As Long, cDerF As Long, cPG As Long, cSpg As Long, cProy As Long
    Dim cRubro As Long, cRAux As Long, cUE As Long, cObra As Long
    Dim cDerObra As Long, cServ As Long, cSNIP As Long, cEjercicio As Long
    Dim cFechaValor As Long, cImporte As Long, cEstado As Long
    Dim cRegistro As Long, cIdentUnico As Long, cIdLinea As Long, cDep As Long

    cFinac = GetCol(h, Split(PREST_ALIAS_EJEC_FINAC, "|"))
    cDerF = GetCol(h, Split(PREST_ALIAS_EJEC_DERF, "|"))
    cPG = GetCol(h, Split(PREST_ALIAS_EJEC_PG, "|"))
    cSpg = GetCol(h, Split(PREST_ALIAS_EJEC_SPG, "|"))
    cProy = GetCol(h, Split(PREST_ALIAS_EJEC_PROY, "|"))
    cRubro = GetCol(h, Split(PREST_ALIAS_EJEC_RUBRO, "|"))
    cRAux = GetCol(h, Split(PREST_ALIAS_EJEC_RAUX, "|"))
    cUE = GetCol(h, Split(PREST_ALIAS_EJEC_UE, "|"))
    cObra = GetCol(h, Split(PREST_ALIAS_EJEC_OBRA, "|"))
    cDerObra = GetCol(h, Split(PREST_ALIAS_EJEC_DEROBRA, "|"))
    cServ = GetCol(h, Split(PREST_ALIAS_EJEC_SERV, "|"))
    cSNIP = GetCol(h, Split(PREST_ALIAS_EJEC_SNIP, "|"))
    cEjercicio = GetCol(h, Split(PREST_ALIAS_EJEC_EJERCICIO, "|"))
    cFechaValor = GetCol(h, Split(PREST_ALIAS_EJEC_FECHA_VALOR, "|"))
    cImporte = GetCol(h, Split(PREST_ALIAS_EJEC_IMPORTE, "|"))
    cEstado = GetCol(h, Split(PREST_ALIAS_EJEC_ESTADO, "|"))

    Dim rech_inactiva As Long
    Dim rech_norm_finac As Long, rech_norm_derf As Long, rech_norm_pg As Long
    Dim rech_norm_spg As Long, rech_norm_proy As Long, rech_norm_rubro As Long
    Dim rech_norm_raux As Long, rech_norm_ue As Long
    Dim rech_norm_obra As Long, rech_norm_derobra As Long, rech_norm_serv As Long, rech_norm_sniip As Long
    Dim rech_fecha As Long, rech_importe As Long

    Dim seenSPG As Object
    Set seenSPG = CreateObject("Scripting.Dictionary")
    seenSPG.CompareMode = vbTextCompare

    Dim sampleKeys As Collection
    Set sampleKeys = New Collection

    Dim faltan As String
    faltan = Join(Prest_HeadersFaltantes(Array( _
        "FINAC", cFinac, "DERF", cDerF, "PG", cPG, "SPG", cSpg, _
        "PROY", cProy, "RUBRO", cRubro, "RAUX", cRAux, "UE", cUE, _
        "OBRA", cObra, "DEROBRA", cDerObra, "SERV", cServ, "SNIP/SNIIP", cSNIP, _
        "FECHA VALOR", cFechaValor, "IMPORTE", cImporte)), ", ")
    If (cPG = 0 Or cSpg = 0 Or cUE = 0) Then
        modLogLite.LogStep "CP3a", "Ejec guard FALLA", "Headers faltantes=" & faltan, LOG_WARN
        LogAdd "PREST_EJEC", "HEADERS_CRITICOS_FALTAN", faltan
        GoTo FIN
    End If

    If cFinac = 0 Then LogAdd "PREST_EJEC", "HEADER_OPCIONAL_FALTA", "Finac?0"
    If cDerF = 0 Then LogAdd "PREST_EJEC", "HEADER_OPCIONAL_FALTA", "Der-F?0"
    If cProy = 0 Then LogAdd "PREST_EJEC", "HEADER_OPCIONAL_FALTA", "Proy?0"
    If cRubro = 0 Then LogAdd "PREST_EJEC", "HEADER_OPCIONAL_FALTA", "Rubro?0"
    If cRAux = 0 Then LogAdd "PREST_EJEC", "HEADER_OPCIONAL_FALTA", "R.Aux?0"
    If cObra = 0 Then LogAdd "PREST_EJEC", "HEADER_OPCIONAL_FALTA", "Obra?0"
    If cDerObra = 0 Then LogAdd "PREST_EJEC", "HEADER_OPCIONAL_FALTA", "Der.Obra?0"
    If cServ = 0 Then LogAdd "PREST_EJEC", "HEADER_OPCIONAL_FALTA", "Serv?0"
    If cSNIP = 0 Then LogAdd "PREST_EJEC", "HEADER_OPCIONAL_FALTA", "SNIP?0"
    If cImporte = 0 Then LogAdd "PREST_EJEC", "HEADER_OPCIONAL_FALTA", "Importe?0"
    If cFechaValor = 0 Then LogAdd "PREST_EJEC", "HEADER_OPCIONAL_FALTA", "Fecha valor?(vacío)"

    modLogLite.LogStep "CP3a", "EJEC idx", "PG=" & cPG & " SPG=" & cSpg & " UE=" & cUE & " Fecha=" & cFechaValor & " Importe=" & cImporte, LOG_DEBUG

    Dim colsEj() As Long
    colsEj = Array(cPG, cSpg, cUE, cFechaValor, cRegistro, cIdentUnico, cIdLinea, cDep, cServ)

    Dim lastRow As Long
    lastRow = LastRowFromCols(ws, headerRow, colsEj)

    Dim used As Range: Set used = ws.UsedRange
    Dim data As Variant: data = used.Value2
    If Not IsArray(data) Then GoTo FIN
    Dim rowOffset As Long: rowOffset = used.row - 1
    Dim colOffset As Long: colOffset = used.Column - 1

    If lastRow >= headerRow + 1 Then
        mPrestEjecLeidas = lastRow - headerRow
    Else
        mPrestEjecLeidas = 0
    End If

    modLogLite.LogStep "CP3b", "Ejec lastRow", "header=" & headerRow & " | lastRow=" & lastRow & " | filas=" & (lastRow - headerRow), LOG_DEBUG

    Dim r As Long
    For r = headerRow + 1 To lastRow
        Dim rIdx As Long: rIdx = r - rowOffset
        Dim pgTxt As String
        If cPG > 0 Then pgTxt = Prest_RawText(data(rIdx, cPG - colOffset))
        If Len(pgTxt) = 0 Then
            rech_norm_pg = rech_norm_pg + 1
            GoTo NextR
        End If

        Dim spgTxt As String
        If cSpg > 0 Then spgTxt = Prest_RawText(data(rIdx, cSpg - colOffset))
        If Len(spgTxt) = 0 Then
            rech_norm_spg = rech_norm_spg + 1
            GoTo NextR
        End If
        Prest_AddSeenSPG seenSPG, spgTxt

        If Not incluirInactivas And cEstado > 0 Then
            If Not Prest_EsActiva(data(rIdx, cEstado - colOffset)) Then
                rech_inactiva = rech_inactiva + 1
                GoTo NextR
            End If
        End If

        Dim fecha As Date
        Dim mm As Long
        If cFechaValor > 0 Then
            fecha = TryGetDate(data(rIdx, cFechaValor - colOffset))
            If fecha <= 0 Then
                LogAdd "PREST_EJEC", "FECHA", "Fila=" & r & " sin fecha válida"
                rech_fecha = rech_fecha + 1
                GoTo NextR
            End If
            If Year(fecha) <> ejercicio Then
                rech_fecha = rech_fecha + 1
                GoTo NextR
            End If
            mm = Month(fecha)
            If mm < 1 Or mm > mesCorte Then
                rech_fecha = rech_fecha + 1
                GoTo NextR
            End If
        Else
            fecha = 0
            mm = 0
        End If

        Dim finacTxt As String
        If cFinac > 0 Then finacTxt = Prest_RawText(data(rIdx, cFinac - colOffset))

        Dim derFTxt As String
        If cDerF > 0 Then derFTxt = Prest_RawText(data(rIdx, cDerF - colOffset))

        Dim proyTxt As String
        If cProy > 0 Then proyTxt = Prest_RawText(data(rIdx, cProy - colOffset))

        Dim rubroTxt As String
        If cRubro > 0 Then rubroTxt = Prest_RawText(data(rIdx, cRubro - colOffset))

        Dim rauxTxt As String
        If cRAux > 0 Then rauxTxt = Prest_RawText(data(rIdx, cRAux - colOffset))

        Dim ueTxt As String
        Dim ueCanon As String
        If cUE > 0 Then ueTxt = Prest_RawText(data(rIdx, cUE - colOffset))
        If Len(ueTxt) = 0 Then
            rech_norm_ue = rech_norm_ue + 1
            LogAdd "PREST_EJEC", "RECHAZO_UE", "Fila=" & CStr(r) & " sin valor"
            GoTo NextR
        End If

        ueCanon = Prest_NormalizeUE(ueTxt)
        If ueCanon = "0" Then
            rech_norm_ue = rech_norm_ue + 1
            LogAdd "PREST_EJEC", "RECHAZO_UE", _
                   "Fila=" & CStr(r) & " valor='" & ueTxt & "' inválido"
            GoTo NextR
        End If
        Prest_LogUENormalization "Ejecuciones", ueTxt, ueCanon

        Dim obraTxt As String
        If cObra > 0 Then obraTxt = Prest_RawText(data(rIdx, cObra - colOffset))

        Dim derObraTxt As String
        If cDerObra > 0 Then derObraTxt = Prest_RawText(data(rIdx, cDerObra - colOffset))

        Dim servTxt As String
        If cServ > 0 Then servTxt = Prest_RawText(data(rIdx, cServ - colOffset))

        Dim snipTxt As String
        If cSNIP > 0 Then snipTxt = Prest_RawText(data(rIdx, cSNIP - colOffset))

        If cFechaValor > 0 Then
            If Not mPrestEjecMeses Is Nothing Then
                If mm >= 1 And mm <= 12 Then mPrestEjecMeses(CStr(mm)) = True
            End If
        End If

        Dim key As String
        key = Join(Array(finacTxt, derFTxt, pgTxt, spgTxt, proyTxt, rubroTxt, rauxTxt, ueCanon, obraTxt, derObraTxt, servTxt, snipTxt), "-")

        Dim CanonKey As String
        CanonKey = Prest_CanonizeKeyString(key)
        If Len(CanonKey) = 0 Then GoTo NextR

        If Not mPrestEjecSample Is Nothing Then
            If mPrestEjecSample.count < 5 Then mPrestEjecSample.Add CanonKey
        End If

        Dim row13 As Variant
        row13 = Prest_GetRow13(dicDatos, CanonKey)
        Dim info As Object
        Set info = Prest_GetInfo(CanonKey)
        If Len(NzS(info(PREST_INFO_EJERCICIO))) = 0 And cEjercicio > 0 Then
            info(PREST_INFO_EJERCICIO) = TrimSafe(data(rIdx, cEjercicio - colOffset))
        End If

        Dim wasFallback As Boolean
        Dim importe As Double
        If cImporte > 0 Then
            importe = CDblFast(data(rIdx, cImporte - colOffset), 0#, wasFallback)
            If wasFallback Then rech_importe = rech_importe + 1
        Else
            importe = 0#
            wasFallback = False
        End If

        If mm >= 1 And mm <= 12 Then
            row13(mm) = NzD(row13(mm)) + importe
            If cFechaValor > 0 Then
                If fecha > fechaMax Then fechaMax = fecha
            End If
        End If

        Prest_SaveRow13 dicDatos, CanonKey, row13
        If Not mPrestEjecRegistros Is Nothing Then
            Dim ejecRegs As Long
            If mPrestEjecRegistros.Exists(CanonKey) Then ejecRegs = CLng(mPrestEjecRegistros(CanonKey))
            mPrestEjecRegistros(CanonKey) = ejecRegs + 1
        End If
        mPrestEjecKeys(CanonKey) = True
        mPrestEjecValidas = mPrestEjecValidas + 1

        If sampleKeys.count < 3 Then sampleKeys.Add CanonKey
NextR:
    Next r

    Dim ejecSpgList As Variant
    Dim ejecSpgLog As String
    ejecSpgList = seenSPG.keys
    If IsArray(ejecSpgList) Then
        Prest_SortVariantArray ejecSpgList
        ejecSpgLog = Prest_JoinValues(ejecSpgList)
    Else
        ejecSpgLog = ""
    End If
    LogAdd "PREST_DEBUG", "SPG_Vistos_Ejecuciones", ejecSpgLog

    Dim sampleEjecLog As String
    If sampleKeys.count > 0 Then
        Dim sampleEjecParts() As String
        ReDim sampleEjecParts(0 To sampleKeys.count - 1)
        Dim idxEjec As Long
        For idxEjec = 1 To sampleKeys.count
            sampleEjecParts(idxEjec - 1) = CStr(sampleKeys(idxEjec))
        Next idxEjec
        sampleEjecLog = Join(sampleEjecParts, " | ")
    Else
        sampleEjecLog = ""
    End If
    LogAdd "PREST_DEBUG", "Claves_Ejecuciones", sampleEjecLog

    Dim totalEjec As Long
    If Not mPrestEjecKeys Is Nothing Then totalEjec = mPrestEjecKeys.count
    LogAdd "PREST_METRICAS", "Ejecuciones", CStr(totalEjec)
    LogAdd "PREST_DESCARTES", "Ejecuciones.rech_inactiva", CStr(rech_inactiva)
    LogAdd "PREST_DESCARTES", "Ejecuciones.rech_norm_finac", CStr(rech_norm_finac)
    LogAdd "PREST_DESCARTES", "Ejecuciones.rech_norm_derf", CStr(rech_norm_derf)
    LogAdd "PREST_DESCARTES", "Ejecuciones.rech_norm_pg", CStr(rech_norm_pg)
    LogAdd "PREST_DESCARTES", "Ejecuciones.rech_norm_spg", CStr(rech_norm_spg)
    LogAdd "PREST_DESCARTES", "Ejecuciones.rech_norm_proy", CStr(rech_norm_proy)
    LogAdd "PREST_DESCARTES", "Ejecuciones.rech_norm_rubro", CStr(rech_norm_rubro)
    LogAdd "PREST_DESCARTES", "Ejecuciones.rech_norm_raux", CStr(rech_norm_raux)
    LogAdd "PREST_DESCARTES", "Ejecuciones.rech_norm_ue", CStr(rech_norm_ue)
    LogAdd "PREST_DESCARTES", "Ejecuciones.rech_norm_obra", CStr(rech_norm_obra)
    LogAdd "PREST_DESCARTES", "Ejecuciones.rech_norm_derobra", CStr(rech_norm_derobra)
    LogAdd "PREST_DESCARTES", "Ejecuciones.rech_norm_serv", CStr(rech_norm_serv)
    LogAdd "PREST_DESCARTES", "Ejecuciones.rech_norm_sniip", CStr(rech_norm_sniip)
    LogAdd "PREST_DESCARTES", "Ejecuciones.rech_fecha", CStr(rech_fecha)
    LogAdd "PREST_DESCARTES", "Ejecuciones.rech_importe", CStr(rech_importe)

FIN:
    On Error Resume Next
    If Not wb Is Nothing Then wb.Close saveChanges:=False
    On Error GoTo 0
End Sub

Private Function Prest_CargarCodiguera() As Object
    If Len(mPrestCodigueraPath) = 0 Then Exit Function
    On Error GoTo FIN
    Dim wb As Workbook, ws As Worksheet
    LogAdd "PREST_FUENTE", "CodigueraPath", Prest_SourceWithCreation(mPrestCodigueraPath)
    Set wb = Workbooks.Open(fileName:=mPrestCodigueraPath, readOnly:=True, UpdateLinks:=0, AddToMru:=False)
    On Error Resume Next
    Set ws = wb.Worksheets(NOMBRE_HOJA_CODI)
    On Error GoTo FIN
    If ws Is Nothing Then Set ws = wb.Worksheets(1)

    Const HEADER_SCAN_LIMIT As Long = 30
    Dim headerScan As Variant
    Dim headerRow As Long

    headerScan = Array(Split(PREST_ALIAS_CODI_PG, "|"), _
                       Split(PREST_ALIAS_CODI_SPG, "|"), _
                       Split(PREST_ALIAS_CODI_CLAVE, "|"))
    If Not FindHeaderRow_HMap(ws, headerScan, HEADER_SCAN_LIMIT, headerRow) Then
        LogAdd "PREST_CODIG_HDR_SCAN_FAIL", ws.name, "Requeridos=PG/Spg/Clave"
        GoTo FIN
    End If

    Dim h As Object: Set h = HeaderMapCached(ws, headerRow)
    ' DIAGNOSTICO: trazar columnas clave de Prest codiguera
    Call LogHeaderMap(ws, h, "PREST_HDRMAP_CODIG", _
                      "PG", "Spg", "UE", "Clave", "Nivel_1", "Nivel_2", "Nivel_3", "Nivel_4", "Nivel_5", "Incluir")
    Dim cFinac As Long, cDerF As Long, cPG As Long, cSpg As Long, cProy As Long
    Dim cRubro As Long, cRAux As Long, cUE As Long, cObra As Long
    Dim cDerObra As Long, cServ As Long, cSNIP As Long, cClave As Long
    Dim cDescServ As Long, cDescRAux As Long
    Dim cN1 As Long, cN2 As Long, cN3 As Long, cN4 As Long, cN5 As Long
    Dim cIncluir As Long

    cFinac = GetCol(h, Split(PREST_ALIAS_CODI_FINAC, "|"))
    cDerF = GetCol(h, Split(PREST_ALIAS_CODI_DERF, "|"))
    cPG = GetCol(h, Split(PREST_ALIAS_CODI_PG, "|"))
    cSpg = GetCol(h, Split(PREST_ALIAS_CODI_SPG, "|"))
    cProy = GetCol(h, Split(PREST_ALIAS_CODI_PROY, "|"))
    cRubro = GetCol(h, Split(PREST_ALIAS_CODI_RUBRO, "|"))
    cRAux = GetCol(h, Split(PREST_ALIAS_CODI_RAUX, "|"))
    cUE = GetCol(h, Split(PREST_ALIAS_CODI_UE, "|"))
    cObra = GetCol(h, Split(PREST_ALIAS_CODI_OBRA, "|"))
    cDerObra = GetCol(h, Split(PREST_ALIAS_CODI_DEROBRA, "|"))
    cServ = GetCol(h, Split(PREST_ALIAS_CODI_SERV, "|"))
    cSNIP = GetCol(h, Split(PREST_ALIAS_CODI_SNIP, "|"))
    cClave = GetCol(h, Split(PREST_ALIAS_CODI_CLAVE, "|"))
    cDescServ = GetCol(h, Split(PREST_ALIAS_CODI_DESC_SERV, "|"))
    cDescRAux = GetCol(h, Split(PREST_ALIAS_CODI_DESC_RAUX, "|"))
    cN1 = GetCol(h, Split(PREST_ALIAS_CODI_N1, "|"))
    cN2 = GetCol(h, Split(PREST_ALIAS_CODI_N2, "|"))
    cN3 = GetCol(h, Split(PREST_ALIAS_CODI_N3, "|"))
    cN4 = GetCol(h, Split(PREST_ALIAS_CODI_N4, "|"))
    cN5 = GetCol(h, Split(PREST_ALIAS_CODI_N5, "|"))
    cIncluir = GetCol(h, Split(PREST_ALIAS_CODI_INCLUIR, "|"))

    Dim faltanReq As String
    faltanReq = Join(Prest_HeadersFaltantes(Array( _
        "FINAC", cFinac, "DERF", cDerF, "PG", cPG, "SPG", cSpg, _
        "PROY", cProy, "RUBRO", cRubro, "RAUX", cRAux, "UE", cUE, _
        "OBRA", cObra, "DEROBRA", cDerObra, "SERV", cServ, "SNIP", cSNIP, _
        "CLAVE", cClave)), ", ")
    If (cFinac = 0 Or cDerF = 0 Or cPG = 0 Or cSpg = 0 Or cProy = 0 Or cRubro = 0 Or _
        cRAux = 0 Or cUE = 0 Or cObra = 0 Or cDerObra = 0 Or cServ = 0 Or cSNIP = 0 Or _
        cClave = 0) Then
        LogAdd "PREST_CODIG_HEADERS_FALTAN", ws.name, faltanReq
        GoTo FIN
    End If

    Dim used As Range: Set used = ws.UsedRange
    Dim data As Variant: data = used.Value2
    If Not IsArray(data) Then GoTo FIN
    Dim rowOffset As Long: rowOffset = used.row - 1
    Dim colOffset As Long: colOffset = used.Column - 1
    Dim lastRow As Long: lastRow = ws.Cells(ws.Rows.count, 1).End(xlUp).row

    Dim rowsRead As Long
    If lastRow >= headerRow + 1 Then
        rowsRead = lastRow - headerRow
    Else
        rowsRead = 0
    End If
    Dim keyHeaderName As String
    If cClave > 0 Then keyHeaderName = Trim$(NzS(ws.Cells(headerRow, cClave).value))
    LogAdd "PREST_CODIG", "INFO FILAS", "Leídas=" & CStr(rowsRead) & " | Columna=" & IIf(Len(keyHeaderName) > 0, keyHeaderName, "(sin columna)")

    Dim dic As Object: Set dic = CreateObject("Scripting.Dictionary")
    dic.CompareMode = vbTextCompare

    Dim duplicatesSample As Collection: Set duplicatesSample = New Collection
    Dim duplicatesCount As Long
    Dim rech_norm_ue As Long

    Dim r As Long
    For r = headerRow + 1 To lastRow
        Dim rIdx As Long: rIdx = r - rowOffset
        Dim incluirFlag As Boolean: incluirFlag = True
        Dim incluirTexto As String: incluirTexto = ""
        If cIncluir > 0 Then
            Dim rawIncl As String
            incluirTexto = Trim$(NzS(data(rIdx, cIncluir - colOffset)))
            rawIncl = UCase$(incluirTexto)
            rawIncl = Replace$(rawIncl, ChrW$(205), "I")
            rawIncl = Replace$(rawIncl, ChrW$(237), "I")
            rawIncl = Replace$(rawIncl, " ", "")
            incluirFlag = (rawIncl = "SI")
        End If

        Dim finacTxt As String
        Dim derFTxt As String
        Dim pgTxt As String
        Dim spgTxt As String
        Dim proyTxt As String
        Dim rubroTxt As String
        Dim rauxTxt As String
        Dim ueTxt As String
        Dim ueCanon As String
        Dim obraTxt As String
        Dim derObraTxt As String
        Dim servTxt As String
        Dim snipTxt As String

        If cFinac > 0 Then finacTxt = Prest_RawText(data(rIdx, cFinac - colOffset))
        If cDerF > 0 Then derFTxt = Prest_RawText(data(rIdx, cDerF - colOffset))
        If cPG > 0 Then pgTxt = Prest_RawText(data(rIdx, cPG - colOffset))
        If cSpg > 0 Then spgTxt = Prest_RawText(data(rIdx, cSpg - colOffset))
        If cProy > 0 Then proyTxt = Prest_RawText(data(rIdx, cProy - colOffset))
        If cRubro > 0 Then rubroTxt = Prest_RawText(data(rIdx, cRubro - colOffset))
        If cRAux > 0 Then rauxTxt = Prest_RawText(data(rIdx, cRAux - colOffset))
        If cUE > 0 Then ueTxt = Prest_RawText(data(rIdx, cUE - colOffset))
        If Len(ueTxt) = 0 Then
            rech_norm_ue = rech_norm_ue + 1
            LogAdd "PREST_CODIG", "RECHAZO_UE", "Fila=" & CStr(r) & " sin valor"
            GoTo NextR
        End If
        ueCanon = Prest_NormalizeUE(ueTxt)
        If ueCanon = "0" Then
            rech_norm_ue = rech_norm_ue + 1
            LogAdd "PREST_CODIG", "RECHAZO_UE", _
                   "Fila=" & CStr(r) & " valor='" & ueTxt & "' inválido"
            GoTo NextR
        End If
        Prest_LogUENormalization "Codiguera", ueTxt, ueCanon
        If cObra > 0 Then obraTxt = Prest_RawText(data(rIdx, cObra - colOffset))
        If cDerObra > 0 Then derObraTxt = Prest_RawText(data(rIdx, cDerObra - colOffset))
        If cServ > 0 Then servTxt = Prest_RawText(data(rIdx, cServ - colOffset))
        If cSNIP > 0 Then snipTxt = Prest_RawText(data(rIdx, cSNIP - colOffset))

        Dim rawKey As String
        rawKey = Join(Array(finacTxt, derFTxt, pgTxt, spgTxt, proyTxt, rubroTxt, rauxTxt, ueCanon, obraTxt, derObraTxt, servTxt, snipTxt), "-")
        If Len(rawKey) = 0 Then GoTo NextR

        Dim CanonKey As String
        CanonKey = Prest_CanonizeKeyString(rawKey)
        If Len(CanonKey) = 0 Then GoTo NextR

        Dim rawKeyDisplay As String
        rawKeyDisplay = rawKey
        If cClave > 0 Then
            Dim claveTxt As String
            claveTxt = Prest_RawText(data(rIdx, cClave - colOffset))
            If Len(claveTxt) > 0 Then rawKeyDisplay = claveTxt
        End If

        Dim info(0 To 10) As Variant
        info(0) = NzS(data(rIdx, cN1 - colOffset))
        info(1) = NzS(data(rIdx, cN2 - colOffset))
        info(2) = NzS(data(rIdx, cN3 - colOffset))
        info(3) = NzS(data(rIdx, cN4 - colOffset))
        info(4) = NzS(data(rIdx, cN5 - colOffset))
        info(5) = NzS(IIf(cDescServ > 0, data(rIdx, cDescServ - colOffset), ""))
        info(6) = NzS(IIf(cDescRAux > 0, data(rIdx, cDescRAux - colOffset), ""))
        info(7) = incluirFlag
        info(8) = NzS(rawKeyDisplay)
        info(9) = r
        info(10) = incluirTexto

        If dic.Exists(CanonKey) Then
            duplicatesCount = duplicatesCount + 1
            Dim existing As Variant
            existing = dic(CanonKey)
            Dim existingInclude As Boolean: existingInclude = CBool(existing(7))
            Dim replaceExisting As Boolean
            replaceExisting = incluirFlag And Not existingInclude

            If replaceExisting Then
                If duplicatesSample.count < 5 Then
                    duplicatesSample.Add Array(existing(8), CanonKey, NzS(existing(0)), NzS(existing(1)), NzS(existing(5)), NzS(existing(6)), IIf(existingInclude, "1", "0"), existing(9), "reemplazado")
                End If
                dic(CanonKey) = info
            Else
                If duplicatesSample.count < 5 Then
                    duplicatesSample.Add Array(rawKeyDisplay, CanonKey, NzS(info(0)), NzS(info(1)), NzS(info(5)), NzS(info(6)), IIf(incluirFlag, "1", "0"), r, "descartado")
                End If
            End If
        Else
            dic(CanonKey) = info
            If Not mPrestCodigueraKeys Is Nothing Then mPrestCodigueraKeys(CanonKey) = True
        End If
NextR:
    Next r

    LogAdd "PREST_CODIG", "INFO CLAVES", "Duplicados=" & CStr(duplicatesCount)
    If duplicatesCount > 0 Then
        Dim dup As Variant
        For Each dup In duplicatesSample
            Dim msg As String
            msg = "Fila=" & CStr(dup(7)) & " '" & NzS(dup(0)) & "' ? " & CStr(dup(1)) & _
                  " | N1=" & NzS(dup(2)) & " | N2=" & NzS(dup(3)) & _
                  " | DescServ=" & NzS(dup(4)) & " | DescRAux=" & NzS(dup(5)) & _
                  " | Incluir=" & CStr(dup(6)) & " | Acción=" & CStr(dup(8))
            LogAdd "PREST_CODIG", "WARN DUPLICADO", msg, "WARN"
        Next dup
    End If

FIN:
    Set Prest_CargarCodiguera = dic
    LogAdd "PREST_DESCARTES", "Codiguera.rech_norm_ue", CStr(rech_norm_ue)
    On Error Resume Next
    If Not wb Is Nothing Then wb.Close saveChanges:=False
    On Error GoTo 0
End Function

Private Sub Prest_LogCodigueraInterseccion(ByVal dicCod As Object)
    Dim totalDatos As Long
    Dim totalCod As Long
    Dim inter As Long
    Dim key As Variant
    Dim sampleCount As Long

    If Not dicDatos Is Nothing Then totalDatos = dicDatos.count
    If Not dicCod Is Nothing Then totalCod = dicCod.count

    If totalDatos = 0 Then
        LogAdd "PREST_CODIG", "INTER", "Datos=0 | Codiguera=" & CStr(totalCod) & " | Inter=0"
        If totalCod > 0 Then
            sampleCount = 0
            For Each key In dicCod.keys
                LogAdd "PREST_CODIG", "SIN INTER CODIG", CStr(key)
                sampleCount = sampleCount + 1
                If sampleCount >= 5 Then Exit For
            Next key
        End If
        Exit Sub
    End If

    If dicCod Is Nothing Then
        LogAdd "PREST_CODIG", "INTER", "Datos=" & CStr(totalDatos) & " | Codiguera=0 | Inter=0"
        sampleCount = 0
        For Each key In dicDatos.keys
            LogAdd "PREST_CODIG", "SIN INTER DATOS", CStr(key)
            sampleCount = sampleCount + 1
            If sampleCount >= 5 Then Exit For
        Next key
        Exit Sub
    End If

    For Each key In dicDatos.keys
        If dicCod.Exists(CStr(key)) Then inter = inter + 1
    Next key

    LogAdd "PREST_CODIG", "INTER", _
        "Datos=" & CStr(totalDatos) & " | Codiguera=" & CStr(totalCod) & " | Inter=" & CStr(inter)

    If inter = 0 Then
        sampleCount = 0
        For Each key In dicDatos.keys
            LogAdd "PREST_CODIG", "SIN INTER DATOS", CStr(key)
            sampleCount = sampleCount + 1
            If sampleCount >= 5 Then Exit For
        Next key

        sampleCount = 0
        For Each key In dicCod.keys
            LogAdd "PREST_CODIG", "SIN INTER CODIG", CStr(key)
            sampleCount = sampleCount + 1
            If sampleCount >= 5 Then Exit For
        Next key
    End If
End Sub

Private Sub Prest_LogMetricas(ByVal dicCod As Object)
    Dim totalAsig As Long, totalEjec As Long, totalCod As Long
    If Not mPrestAsignadosKeys Is Nothing Then totalAsig = mPrestAsignadosKeys.count
    If Not mPrestEjecKeys Is Nothing Then totalEjec = mPrestEjecKeys.count
    If Not dicCod Is Nothing Then totalCod = dicCod.count

    Dim interAE As Long, interAC As Long, interEC As Long, triple As Long
    Dim key As Variant
    If Not mPrestAsignadosKeys Is Nothing Then
        For Each key In mPrestAsignadosKeys.keys
            If Not mPrestEjecKeys Is Nothing Then If mPrestEjecKeys.Exists(key) Then interAE = interAE + 1
            If Not dicCod Is Nothing Then
                If dicCod.Exists(key) Then
                    interAC = interAC + 1
                    If Not mPrestEjecKeys Is Nothing Then If mPrestEjecKeys.Exists(key) Then triple = triple + 1
                End If
            End If
        Next key
    End If
    If Not mPrestEjecKeys Is Nothing Then
        For Each key In mPrestEjecKeys.keys
            If Not dicCod Is Nothing Then If dicCod.Exists(key) Then interEC = interEC + 1
        Next key
    End If

    LogAdd "PREST_METRICAS", "Asignados", CStr(totalAsig)
    LogAdd "PREST_METRICAS", "Ejecuciones", CStr(totalEjec)
    If Not dicCod Is Nothing Then LogAdd "PREST_METRICAS", "Codiguera", CStr(totalCod)
    LogAdd "PREST_METRICAS", "AsignadosnEjecuciones", CStr(interAE)
    LogAdd "PREST_METRICAS", "AsignadosnCodiguera", CStr(interAC)
    LogAdd "PREST_METRICAS", "EjecucionesnCodiguera", CStr(interEC)
    LogAdd "PREST_METRICAS", "Triple intersección", CStr(triple)
End Sub

Private Function Prest_NormalizeLevelToken(ByVal raw As Variant, ByVal Fallback As String) As String
    Dim txt As String
    txt = Trim$(NzS(raw))
    If Len(txt) = 0 Then txt = Fallback
    If InStr(txt, LEVEL_KEY_SEP) > 0 Then txt = Replace$(txt, LEVEL_KEY_SEP, " ")
    Prest_NormalizeLevelToken = txt
End Function

Private Sub Prest_AddToLevelAgg(ByVal agg As Object, ByVal key As String, ByVal source As Variant)
    If agg Is Nothing Then Exit Sub
    Dim sumRow As Variant
    If agg.Exists(key) Then
        sumRow = agg(key)
    Else
        sumRow = Prest_NewRow13()
    End If

    Dim mm As Long
    sumRow(0) = NzD(sumRow(0)) + NzD(source(0))
    For mm = 1 To 12
        sumRow(mm) = NzD(sumRow(mm)) + NzD(source(mm))
    Next mm

    agg(key) = sumRow
End Sub

Private Function Prest_MonthNames() As Variant
    Prest_MonthNames = Array("Ene", "Feb", "Mar", "Abr", "May", "Jun", "Jul", "Ago", "Set", "Oct", "Nov", "Dic")
End Function

Private Function Prest_EnsureSheet(ByVal wb As Workbook, ByVal sheetName As String) As Worksheet
    If wb Is Nothing Then Exit Function
    On Error Resume Next
    Set Prest_EnsureSheet = wb.Worksheets(sheetName)
    On Error GoTo 0
    If Prest_EnsureSheet Is Nothing Then
        Set Prest_EnsureSheet = wb.Worksheets.Add(After:=wb.Worksheets(wb.Worksheets.count))
        Prest_EnsureSheet.name = sheetName
    Else
        Prest_EnsureSheet.Cells.Clear
    End If
End Function

Private Sub Prest_WriteInterseccionSheet(ByVal ws As Worksheet, ByVal commonKeys As Object, ByVal dicCod As Object)
    If ws Is Nothing Then Exit Sub

    ws.Cells.Clear
    ws.name = NOMBRE_HOJA_REP

    Dim headers As Variant
    headers = Array("CanonKey", "Finac", "DerF", "PG", "SPG", "Proy", "Rubro", "R_Aux", "UE", "Obra", _
                    "Der_Obra", "Serv", "SNIIP", "Asignado_MN", "Asignado_Registros", "Ejecucion_MN", _
                    "Ejecucion_Registros", "Codiguera_Incluir", "Codiguera_Desc_Serv", "Codiguera_Desc_RAux", _
                    "Codiguera_Nivel_1", "Codiguera_Nivel_2", "Codiguera_Nivel_3", "Codiguera_Nivel_4", "Codiguera_Nivel_5")

    Dim headerCount As Long
    headerCount = UBound(headers) + 1

    ws.Range("A1").Resize(1, headerCount).value = headers
    With ws.Range("A1").Resize(1, headerCount)
        .Font.Bold = True
    End With

    Dim rowCount As Long
    If Not commonKeys Is Nothing Then rowCount = commonKeys.count
    If rowCount <= 0 Then Exit Sub

    Dim keys As Variant
    keys = commonKeys.keys
    Prest_SortVariantArray keys

    Dim data() As Variant
    ReDim data(1 To rowCount, 1 To headerCount)

    Dim idx As Long
    For idx = 0 To UBound(keys)
        Dim rowIdx As Long
        rowIdx = idx + 1

        Dim key As String
        key = CStr(keys(idx))

        Dim tokens As Variant
        tokens = Prest_SplitKey(key)

        Dim row13 As Variant
        row13 = Prest_GetRow13(dicDatos, key)

        Dim asignadoTotal As Double
        asignadoTotal = NzD(row13(0))

        Dim ejecTotal As Double
        Dim mm As Long
        For mm = 1 To 12
            ejecTotal = ejecTotal + NzD(row13(mm))
        Next mm

        Dim asignadosRegs As Long
        If Not mPrestAsignadosRegistros Is Nothing Then
            If mPrestAsignadosRegistros.Exists(key) Then asignadosRegs = CLng(mPrestAsignadosRegistros(key))
        End If

        Dim ejecRegs As Long
        If Not mPrestEjecRegistros Is Nothing Then
            If mPrestEjecRegistros.Exists(key) Then ejecRegs = CLng(mPrestEjecRegistros(key))
        End If

        Dim codIncluir As String
        Dim codDescServ As String
        Dim codDescRAux As String
        Dim codNivel1 As String
        Dim codNivel2 As String
        Dim codNivel3 As String
        Dim codNivel4 As String
        Dim codNivel5 As String
        Dim includeMeta As Variant

        If Not dicCod Is Nothing Then
            If dicCod.Exists(key) Then
                Dim codInfo As Variant
                codInfo = dicCod(key)
                codNivel1 = NzS(codInfo(0))
                codNivel2 = NzS(codInfo(1))
                codNivel3 = NzS(codInfo(2))
                codNivel4 = NzS(codInfo(3))
                codNivel5 = NzS(codInfo(4))
                codDescServ = NzS(codInfo(5))
                codDescRAux = NzS(codInfo(6))
                codIncluir = Trim$(NzS(codInfo(10)))
                If Len(codIncluir) = 0 Then
                    If CBool(codInfo(7)) Then codIncluir = "SI"
                End If
            End If
        End If

        Dim meta As Object
        Set meta = Prest_GetInfo(key)

        If Len(codDescServ) = 0 Then codDescServ = NzS(meta(PREST_INFO_DESC_SERV))
        If Len(codDescRAux) = 0 Then codDescRAux = NzS(meta(PREST_INFO_DESC_RAUX))
        If Len(codNivel1) = 0 Then codNivel1 = NzS(meta(PREST_INFO_NIVEL1))
        If Len(codNivel2) = 0 Then codNivel2 = NzS(meta(PREST_INFO_NIVEL2))
        If Len(codNivel3) = 0 Then codNivel3 = NzS(meta(PREST_INFO_NIVEL3))
        If Len(codNivel4) = 0 Then codNivel4 = NzS(meta(PREST_INFO_NIVEL4))
        If Len(codNivel5) = 0 Then codNivel5 = NzS(meta(PREST_INFO_NIVEL5))

        If Len(codIncluir) = 0 Then
            includeMeta = False
            On Error Resume Next
            includeMeta = meta(PREST_INFO_INCLUIR)
            On Error GoTo 0
            If VarType(includeMeta) = vbBoolean Then
                If includeMeta Then codIncluir = "SI"
            ElseIf IsNumeric(includeMeta) Then
                If CLng(includeMeta) <> 0 Then codIncluir = "SI"
            ElseIf VarType(includeMeta) = vbString Then
                Dim includeText As String
                includeText = UCase$(Trim$(CStr(includeMeta)))
                If includeText = "SI" Or includeText = "TRUE" Then codIncluir = "SI"
            End If
        End If

        Dim col As Long
        col = 1
        data(rowIdx, col) = key: col = col + 1
        data(rowIdx, col) = tokens(0): col = col + 1
        data(rowIdx, col) = tokens(1): col = col + 1
        data(rowIdx, col) = tokens(2): col = col + 1
        data(rowIdx, col) = tokens(3): col = col + 1
        data(rowIdx, col) = tokens(4): col = col + 1
        data(rowIdx, col) = tokens(5): col = col + 1
        data(rowIdx, col) = tokens(6): col = col + 1
        data(rowIdx, col) = tokens(7): col = col + 1
        data(rowIdx, col) = tokens(8): col = col + 1
        data(rowIdx, col) = tokens(9): col = col + 1
        data(rowIdx, col) = tokens(10): col = col + 1
        data(rowIdx, col) = tokens(11): col = col + 1
        data(rowIdx, col) = asignadoTotal: col = col + 1
        data(rowIdx, col) = asignadosRegs: col = col + 1
        data(rowIdx, col) = ejecTotal: col = col + 1
        data(rowIdx, col) = ejecRegs: col = col + 1
        data(rowIdx, col) = codIncluir: col = col + 1
        data(rowIdx, col) = codDescServ: col = col + 1
        data(rowIdx, col) = codDescRAux: col = col + 1
        data(rowIdx, col) = codNivel1: col = col + 1
        data(rowIdx, col) = codNivel2: col = col + 1
        data(rowIdx, col) = codNivel3: col = col + 1
        data(rowIdx, col) = codNivel4: col = col + 1
        data(rowIdx, col) = codNivel5
    Next idx

    ws.Range("A2").Resize(rowCount, headerCount).value = data

    With ws.Range(ws.Cells(2, 14), ws.Cells(rowCount + 1, 14))
        .NumberFormat = "#,##0.00"
    End With
    With ws.Range(ws.Cells(2, 16), ws.Cells(rowCount + 1, 16))
        .NumberFormat = "#,##0.00"
    End With
    With ws.Range(ws.Cells(2, 15), ws.Cells(rowCount + 1, 15))
        .NumberFormat = "#,##0"
    End With
    With ws.Range(ws.Cells(2, 17), ws.Cells(rowCount + 1, 17))
        .NumberFormat = "#,##0"
    End With
End Sub

Private Sub Prest_WriteAsignadosSheet(ByVal ws As Worksheet, ByVal included As Object, ByVal mesSel As Long)
    If ws Is Nothing Then Exit Sub

    ws.Cells.Clear
    ws.name = "Valores asignados"

    ws.Range("A1").value = "Valores asignados (Prestaciones)"
    ws.Range("A1").Font.Bold = True

    Dim headers As Variant
    headers = Array("Finac", "Der-F", "PG", "SPG", "Proy", "Rubro", "Desc Rubro", "R. Aux", _
                    "UE", "Cod UE", "Desc UE", "Obra", "Der. Obra", "Serv", "Desc Serv", "SNIIP", _
                    "Nivel_1", "Nivel_2", "Nivel_3", "Nivel_4", "Nivel_5", "Asignado")

    Dim headerRow As Long: headerRow = 3
    ws.Cells(headerRow, 1).Resize(1, UBound(headers) + 1).value = headers
    With ws.Cells(headerRow, 1).Resize(1, UBound(headers) + 1)
        .Font.Bold = True
        .Interior.Color = RGB(218, 238, 243)
        .Borders.Weight = xlThin
    End With

    Dim startRow As Long: startRow = headerRow + 1
    Dim currentRow As Long: currentRow = startRow

    If Not included Is Nothing Then
        If included.count > 0 Then
            Dim keys As Variant
            keys = included.keys
            Prest_SortVariantArray keys

            Dim idx As Long
            For idx = LBound(keys) To UBound(keys)
                Dim key As String: key = CStr(keys(idx))
                Dim row13 As Variant: row13 = Prest_GetRow13(dicDatos, key)
                Dim meta As Object: Set meta = Prest_GetInfo(key)
                Dim tokens As Variant: tokens = Prest_SplitKey(key)

                Dim descRubro As String
                descRubro = NzS(meta(PREST_INFO_DESC_RAUX))
                Dim ueText As String
                ueText = NzS(meta(PREST_INFO_UE_TEXT))
                If Len(ueText) = 0 Then ueText = tokens(7)
                Dim descUE As String
                descUE = NzS(meta(PREST_INFO_DESC_UE))
                If Len(descUE) = 0 Then
                    Dim ueHyphen As Long
                    ueHyphen = InStr(1, ueText, "-")
                    If ueHyphen > 0 Then descUE = Trim$(Mid$(ueText, ueHyphen + 1))
                End If
                Dim descServ As String
                descServ = NzS(meta(PREST_INFO_DESC_SERV))
                Dim asignado As Double
                asignado = NzD(row13(0))

                Dim outArr() As Variant
                ReDim outArr(1 To UBound(headers) + 1)
                Dim col As Long: col = 1
                outArr(col) = tokens(0): col = col + 1
                outArr(col) = tokens(1): col = col + 1
                outArr(col) = tokens(2): col = col + 1
                outArr(col) = tokens(3): col = col + 1
                outArr(col) = tokens(4): col = col + 1
                outArr(col) = tokens(5): col = col + 1
                outArr(col) = descRubro: col = col + 1
                outArr(col) = tokens(6): col = col + 1
                outArr(col) = ueText: col = col + 1
                outArr(col) = tokens(7): col = col + 1
                outArr(col) = descUE: col = col + 1
                outArr(col) = tokens(8): col = col + 1
                outArr(col) = tokens(9): col = col + 1
                outArr(col) = tokens(10): col = col + 1
                outArr(col) = descServ: col = col + 1
                outArr(col) = tokens(11): col = col + 1
                outArr(col) = NzS(meta(PREST_INFO_NIVEL1)): col = col + 1
                outArr(col) = NzS(meta(PREST_INFO_NIVEL2)): col = col + 1
                outArr(col) = NzS(meta(PREST_INFO_NIVEL3)): col = col + 1
                outArr(col) = NzS(meta(PREST_INFO_NIVEL4)): col = col + 1
                outArr(col) = NzS(meta(PREST_INFO_NIVEL5)): col = col + 1
                outArr(col) = asignado

                ws.Cells(currentRow, 1).Resize(1, UBound(outArr)).value = outArr
                currentRow = currentRow + 1
            Next idx
        End If
    End If

    If currentRow = startRow Then
        ws.Cells(startRow, 1).value = "Sin datos"
        currentRow = currentRow + 1
    Else
        With ws.Range(ws.Cells(startRow, UBound(headers) + 1), ws.Cells(currentRow - 1, UBound(headers) + 1))
            .NumberFormat = "#,##0.00"
        End With
    End If

    Prest_AutoFit ws, UBound(headers) + 1
End Sub

Private Sub Prest_WriteEjecucionesSheet(ByVal ws As Worksheet, ByVal included As Object, ByVal mesSel As Long)
    If ws Is Nothing Then Exit Sub
    ws.Cells.Clear
    ws.name = "Ejecuciones mensuales"

    ws.Range("A1").value = "Ejecuciones mensuales (Prestaciones)"
    ws.Range("A1").Font.Bold = True

    Dim monthNames As Variant
    monthNames = Prest_MonthNames()
    If mesSel < 1 Or mesSel > 12 Then mesSel = 12

    Dim colCount As Long
    colCount = 13 + mesSel + 1

    Dim headers() As Variant
    ReDim headers(1 To colCount)
    headers(1) = "Finac"
    headers(2) = "Der-F"
    headers(3) = "PG"
    headers(4) = "SPG"
    headers(5) = "Proy"
    headers(6) = "Rubro"
    headers(7) = "R. Aux"
    headers(8) = "Cod UE"
    headers(9) = "Obra"
    headers(10) = "Der. Obra"
    headers(11) = "Serv"
    headers(12) = "SNIIP"
    headers(13) = "Clave"

    Dim idx As Long
    For idx = 1 To mesSel
        headers(13 + idx) = monthNames(idx - 1)
    Next idx
    headers(13 + mesSel + 1) = "Total ejecuciones"

    Dim headerRow As Long: headerRow = 2
    ws.Cells(headerRow, 1).Resize(1, colCount).value = headers
    With ws.Cells(headerRow, 1).Resize(1, colCount)
        .Font.Bold = True
        .Interior.Color = RGB(218, 238, 243)
        .Borders.Weight = xlThin
    End With

    Dim startRow As Long: startRow = headerRow + 1
    Dim currentRow As Long: currentRow = startRow

    If Not included Is Nothing Then
        If included.count > 0 Then
            Dim keys As Variant
            keys = included.keys
            Prest_SortVariantArray keys

            Dim id As Long
            For id = LBound(keys) To UBound(keys)
                Dim key As String: key = CStr(keys(id))
                Dim row13 As Variant: row13 = Prest_GetRow13(dicDatos, key)
                Dim tokens As Variant: tokens = Prest_SplitKey(key)

                Dim outArr() As Variant
                ReDim outArr(1 To colCount)
                Dim c As Long: c = 1
                For idx = 0 To 11
                    outArr(c) = tokens(idx)
                    c = c + 1
                Next idx
                outArr(c) = key: c = c + 1

                Dim acum As Double
                For idx = 1 To mesSel
                    Dim valMes As Double
                    valMes = NzD(row13(idx))
                    outArr(c) = valMes
                    acum = acum + valMes
                    c = c + 1
                Next idx
                outArr(c) = acum

                ws.Cells(currentRow, 1).Resize(1, colCount).value = outArr
                currentRow = currentRow + 1
            Next id
        End If
    End If

    If currentRow = startRow Then
        ws.Cells(startRow, 1).value = "Sin datos"
        currentRow = currentRow + 1
    Else
        With ws.Range(ws.Cells(startRow, 14), ws.Cells(currentRow - 1, colCount))
            .NumberFormat = "#,##0.00"
        End With
    End If

    Prest_AutoFit ws, colCount
End Sub

Private Sub Prest_WriteNivelesSheet(ByVal ws As Worksheet, _
                                    ByVal aggNivel1 As Object, _
                                    ByVal aggNivel2 As Object, _
                                    ByVal aggNivel3 As Object, _
                                    ByVal aggNivel4 As Object, _
                                    ByVal aggNivel5 As Object, _
                                    ByVal mesSel As Long)
    If ws Is Nothing Then Exit Sub
    ws.Cells.Clear
    ws.name = "Valores por niveles"

    Dim NextRow As Long
    NextRow = Prest_WriteLevelSummary(ws, 1, "Nivel 1", aggNivel1, 1, mesSel)
    NextRow = Prest_WriteLevelSummary(ws, NextRow, "Nivel 2", aggNivel2, 2, mesSel)
    NextRow = Prest_WriteLevelSummary(ws, NextRow, "Nivel 3", aggNivel3, 3, mesSel)
    NextRow = Prest_WriteLevelSummary(ws, NextRow, "Nivel 4", aggNivel4, 4, mesSel)
    Call Prest_WriteLevelSummary(ws, NextRow, "Nivel 5", aggNivel5, 5, mesSel)

    Prest_AutoFit ws, ws.Cells(2, ws.Columns.count).End(xlToLeft).Column
End Sub

Private Sub Prest_WriteSinClasificarSheet(ByVal ws As Worksheet, ByVal sinClasificar As Object, ByVal mesSel As Long)
    If ws Is Nothing Then Exit Sub
    ws.Cells.Clear
    ws.name = "Claves sin clasificar"

    ws.Range("A1").value = "Claves sin clasificar"
    ws.Range("A1").Font.Bold = True

    Dim headers As Variant
    headers = Array("Finac", "Der-F", "PG", "SPG", "Proy", "Rubro", "Desc Rubro", "R. Aux", _
                    "UE", "Cod UE", "Desc UE", "Obra", "Der. Obra", "Serv", "Desc Serv", "SNIIP", _
                    "Nivel_1", "Nivel_2", "Nivel_3", "Nivel_4", "Nivel_5", "Asignado", "Motivo")

    Dim headerRow As Long: headerRow = 2
    ws.Cells(headerRow, 1).Resize(1, UBound(headers) + 1).value = headers
    With ws.Cells(headerRow, 1).Resize(1, UBound(headers) + 1)
        .Font.Bold = True
        .Interior.Color = RGB(242, 220, 219)
        .Borders.Weight = xlThin
    End With

    Dim startRow As Long: startRow = headerRow + 1
    Dim currentRow As Long: currentRow = startRow

    If Not sinClasificar Is Nothing Then
        If sinClasificar.count > 0 Then
            Dim keys As Variant
            keys = sinClasificar.keys
            Prest_SortVariantArray keys

            Dim idx As Long
                For idx = LBound(keys) To UBound(keys)
                    Dim key As String: key = CStr(keys(idx))
                    Dim motivo As String: motivo = CStr(sinClasificar(key))
                    Dim tokens As Variant: tokens = Prest_SplitKey(key)
                    Dim row13 As Variant: row13 = Prest_GetRow13(dicDatos, key)
                    Dim meta As Object
                    Set meta = Prest_GetInfo(key)

                    Dim descRubro As String
                    descRubro = NzS(meta(PREST_INFO_DESC_RAUX))
                Dim ueText As String
                ueText = NzS(meta(PREST_INFO_UE_TEXT))
                If Len(ueText) = 0 Then ueText = tokens(7)
                Dim descUE As String
                descUE = NzS(meta(PREST_INFO_DESC_UE))
                If Len(descUE) = 0 Then
                    Dim ueHyphen As Long
                    ueHyphen = InStr(1, ueText, "-")
                    If ueHyphen > 0 Then descUE = Trim$(Mid$(ueText, ueHyphen + 1))
                End If
                Dim descServ As String
                descServ = NzS(meta(PREST_INFO_DESC_SERV))
                Dim asignado As Double
                asignado = NzD(row13(0))

                Dim outArr() As Variant
                ReDim outArr(1 To UBound(headers) + 1)
                Dim c As Long: c = 1
                outArr(c) = tokens(0): c = c + 1
                outArr(c) = tokens(1): c = c + 1
                outArr(c) = tokens(2): c = c + 1
                outArr(c) = tokens(3): c = c + 1
                outArr(c) = tokens(4): c = c + 1
                outArr(c) = tokens(5): c = c + 1
                outArr(c) = descRubro: c = c + 1
                outArr(c) = tokens(6): c = c + 1
                outArr(c) = ueText: c = c + 1
                outArr(c) = tokens(7): c = c + 1
                outArr(c) = descUE: c = c + 1
                outArr(c) = tokens(8): c = c + 1
                outArr(c) = tokens(9): c = c + 1
                outArr(c) = tokens(10): c = c + 1
                outArr(c) = descServ: c = c + 1
                outArr(c) = tokens(11): c = c + 1
                outArr(c) = NzS(meta(PREST_INFO_NIVEL1)): c = c + 1
                outArr(c) = NzS(meta(PREST_INFO_NIVEL2)): c = c + 1
                outArr(c) = NzS(meta(PREST_INFO_NIVEL3)): c = c + 1
                outArr(c) = NzS(meta(PREST_INFO_NIVEL4)): c = c + 1
                outArr(c) = NzS(meta(PREST_INFO_NIVEL5)): c = c + 1
                outArr(c) = asignado: c = c + 1
                outArr(c) = motivo

                ws.Cells(currentRow, 1).Resize(1, UBound(headers) + 1).value = outArr
                currentRow = currentRow + 1
            Next idx
        End If
    End If

    If currentRow = startRow Then
        ws.Cells(startRow, 1).value = "Sin datos"
        currentRow = currentRow + 1
    Else
        ws.Range(ws.Cells(startRow, UBound(headers)), ws.Cells(currentRow - 1, UBound(headers))).NumberFormat = "#,##0.00"
    End If

    Prest_AutoFit ws, UBound(headers) + 1
End Sub

Private Function Prest_WriteLevelSummary(ByVal ws As Worksheet, _
                                        ByVal startRow As Long, _
                                        ByVal Titulo As String, _
                                        ByVal agg As Object, _
                                        ByVal levelCount As Long, _
                                        ByVal mesSel As Long) As Long

    If ws Is Nothing Then
        Prest_WriteLevelSummary = startRow
        Exit Function
    End If

    If levelCount < 1 Then levelCount = 1
    If levelCount > 5 Then levelCount = 5
    If mesSel < 1 Or mesSel > 12 Then mesSel = 12

    Dim currentRow As Long
    currentRow = startRow

    ws.Cells(currentRow, 1).value = Titulo
    With ws.Cells(currentRow, 1)
        .Font.Bold = True
        .Font.Size = 11
    End With

    Dim headerCount As Long
    headerCount = levelCount + mesSel + 2
    Dim header() As Variant
    ReDim header(0 To headerCount - 1)

    Dim idx As Long
    For idx = 0 To levelCount - 1
        header(idx) = "Nivel_" & CStr(idx + 1)
    Next idx
    header(levelCount) = "Asignado"

    Dim monthNames As Variant
    monthNames = Array("Ene", "Feb", "Mar", "Abr", "May", "Jun", "Jul", "Ago", "Set", "Oct", "Nov", "Dic")
    For idx = 1 To mesSel
        header(levelCount + idx) = monthNames(idx - 1)
    Next idx
    header(levelCount + mesSel + 1) = "Total ejecuciones"

    currentRow = currentRow + 1
    ws.Cells(currentRow, 1).Resize(1, headerCount).value = header
    With ws.Cells(currentRow, 1).Resize(1, headerCount)
        .Font.Bold = True
        .Interior.Color = RGB(218, 238, 243)
        .Borders.Weight = xlThin
    End With

    Dim dataStart As Long
    dataStart = currentRow + 1
    Dim lastDataRow As Long
    lastDataRow = dataStart - 1

    If Not agg Is Nothing Then
        If agg.count > 0 Then
            Dim keys As Variant
            keys = agg.keys
            QuickSort keys
            Dim key As Variant
            Dim r As Long: r = dataStart
            For Each key In keys
                Dim resumen As Variant
                resumen = agg(key)
                Dim parts() As String
                parts = Split(CStr(key), LEVEL_KEY_SEP)
                Dim outArr() As Variant
                ReDim outArr(0 To headerCount - 1)

                For idx = 0 To levelCount - 1
                    If idx <= UBound(parts) Then
                        outArr(idx) = NzS(parts(idx))
                    Else
                        outArr(idx) = ""
                    End If
                Next idx

                outArr(levelCount) = NzD(resumen(0))

                Dim acum As Double
                Dim mesIdx As Long
                For mesIdx = 1 To mesSel
                    Dim mesVal As Double
                    mesVal = NzD(resumen(mesIdx))
                    outArr(levelCount + mesIdx) = mesVal
                    acum = acum + mesVal
                Next mesIdx

                outArr(levelCount + mesSel + 1) = acum

                ws.Cells(r, 1).Resize(1, headerCount).value = outArr
                r = r + 1
            Next key

            lastDataRow = r - 1
            If lastDataRow >= dataStart Then
                ws.Range(ws.Cells(dataStart, levelCount + 1), ws.Cells(lastDataRow, headerCount)).NumberFormat = "#,##0.00"
            End If
        End If
    End If

    If lastDataRow < dataStart Then
        ws.Cells(dataStart, 1).value = "Sin datos"
        lastDataRow = dataStart
    End If

    Prest_WriteLevelSummary = lastDataRow + 2
End Function

Private Sub Prest_LogSinCodiguera(ByVal dicMissing As Object)
    If dicMissing Is Nothing Then Exit Sub
    If dicMissing.count = 0 Then Exit Sub

    LogAdd "PREST_CODIG", "SIN CODIGUERA", "Claves=" & CStr(dicMissing.count)

    Dim key As Variant
    Dim mostradas As Long
    For Each key In dicMissing.keys
        If mostradas >= 25 Then
            LogAdd "PREST_CODIG", "SIN CODIGUERA", "Se omiten " & CStr(dicMissing.count - mostradas) & " claves adicionales"
            Exit For
        End If
        LogAdd "PREST_CODIG", "SIN CODIGUERA DETALLE", CStr(key)
        mostradas = mostradas + 1
    Next key
End Sub

Private Sub Prest_EscribirFila_13(ByVal ws As Worksheet, ByVal rowIndex As Long, ByVal headers As Variant, ByVal key As String, ByVal row13 As Variant, ByVal mPrest As Long)
    Dim headerCount As Long: headerCount = UBound(headers) + 1
    Dim outArr() As Variant
    ReDim outArr(1 To headerCount)

    If mPrest < 1 Or mPrest > 12 Then mPrest = 12

    Dim meta As Object
    Set meta = Prest_GetInfo(key)
    Dim parts As Variant
    parts = Prest_SplitKey(key)

    Dim asignado As Double
    asignado = NzD(row13(0))

    Dim descRubro As String
    descRubro = NzS(meta(PREST_INFO_DESC_RAUX))
    Dim ueText As String
    ueText = NzS(meta(PREST_INFO_UE_TEXT))
    If Len(ueText) = 0 Then ueText = parts(7)
    Dim descUE As String
    descUE = NzS(meta(PREST_INFO_DESC_UE))
    If Len(descUE) = 0 Then
        Dim ueHyphen As Long
        ueHyphen = InStr(1, ueText, "-")
        If ueHyphen > 0 Then descUE = Trim$(Mid$(ueText, ueHyphen + 1))
    End If
    Dim descServ As String
    descServ = NzS(meta(PREST_INFO_DESC_SERV))

    Dim col As Long: col = 1
    outArr(col) = key: col = col + 1
    Dim ejercicioTxt As String
    ejercicioTxt = NzS(meta(PREST_INFO_EJERCICIO))
    If Len(ejercicioTxt) = 0 Then ejercicioTxt = CStr(Prest_GetEjercicio())
    outArr(col) = ejercicioTxt: col = col + 1
    outArr(col) = parts(0): col = col + 1
    outArr(col) = parts(1): col = col + 1
    outArr(col) = parts(2): col = col + 1
    outArr(col) = parts(3): col = col + 1
    outArr(col) = parts(4): col = col + 1
    outArr(col) = parts(5): col = col + 1
    outArr(col) = descRubro: col = col + 1
    outArr(col) = parts(6): col = col + 1
    outArr(col) = ueText: col = col + 1
    outArr(col) = parts(7): col = col + 1
    outArr(col) = descUE: col = col + 1
    outArr(col) = parts(8): col = col + 1
    outArr(col) = parts(9): col = col + 1
    outArr(col) = parts(10): col = col + 1
    outArr(col) = descServ: col = col + 1
    outArr(col) = parts(11): col = col + 1
    outArr(col) = NzS(meta(PREST_INFO_NIVEL1)): col = col + 1
    outArr(col) = NzS(meta(PREST_INFO_NIVEL2)): col = col + 1
    outArr(col) = NzS(meta(PREST_INFO_NIVEL3)): col = col + 1
    outArr(col) = NzS(meta(PREST_INFO_NIVEL4)): col = col + 1
    outArr(col) = NzS(meta(PREST_INFO_NIVEL5)): col = col + 1
    outArr(col) = asignado: col = col + 1

    Dim mm As Long
    For mm = 1 To mPrest
        outArr(col) = NzD(row13(mm))
        col = col + 1
    Next mm

    ws.Cells(rowIndex, 1).Resize(1, headerCount).value = outArr
End Sub

Private Sub Prest_WriteResumenRow(ByVal ws As Worksheet, _
                                  ByVal rowIndex As Long, _
                                  ByVal nivel1 As String, _
                                  ByVal nivel2 As String, _
                                  ByVal nivel3 As String, _
                                  ByVal nivel4 As String, _
                                  ByVal nivel5 As String, _
                                  ByVal resumen As Variant, _
                                  ByVal mesSel As Long)

    If ws Is Nothing Then Exit Sub
    If rowIndex <= 0 Then Exit Sub
    If mesSel < 1 Or mesSel > 12 Then mesSel = 12

    Dim totalCols As Long
    totalCols = 6 + mesSel + 1

    Dim rowData As Variant
    rowData = Prest_ToRow13(resumen, Empty)

    Dim outArr() As Variant
    ReDim outArr(1 To totalCols)

    outArr(1) = nivel1
    outArr(2) = nivel2
    outArr(3) = nivel3
    outArr(4) = nivel4
    outArr(5) = nivel5
    outArr(6) = NzD(rowData(0))

    Dim acum As Double
    Dim mm As Long
    For mm = 1 To mesSel
        Dim mesVal As Double
        mesVal = NzD(rowData(mm))
        outArr(6 + mm) = mesVal
        acum = acum + mesVal
    Next mm

    outArr(6 + mesSel + 1) = acum

    ws.Cells(rowIndex, 1).Resize(1, totalCols).value = outArr
End Sub

Private Sub Prest_AutoFit(ByVal ws As Worksheet, ByVal headerCount As Long)
    If ws Is Nothing Then Exit Sub

    Dim lastRow As Long
    lastRow = ws.Cells(ws.Rows.count, 1).End(xlUp).row
    If lastRow < 2 Then Exit Sub

    Dim hadTitulo As Boolean
    Dim txtTitulo As String
    Dim rngTitulo As Range

    Set rngTitulo = ws.Range("A1:B1")

    If rngTitulo.MergeCells Then
        hadTitulo = True
        txtTitulo = NzS(rngTitulo(1, 1).Value2)
        rngTitulo.UnMerge
    End If

    With ws.Range(ws.Cells(2, 1), ws.Cells(lastRow, headerCount))
        .WrapText = False
        .Columns.AutoFit
    End With

    Dim firstHeader As String
    firstHeader = NzS(ws.Cells(2, 1).Value2)
    If Len(firstHeader) > 0 Then
        If ws.Columns(1).ColumnWidth < Len(firstHeader) + 2 Then
            ws.Columns(1).ColumnWidth = Len(firstHeader) + 2
        End If
    End If

    If hadTitulo Then
        With ws.Range("A1:B1")
            .Merge
            .Value2 = txtTitulo
            .HorizontalAlignment = xlLeft
            .VerticalAlignment = xlCenter
            .Font.Size = 11
        End With
        On Error Resume Next
        ws.Range("A1").Characters(1, 18).Font.Bold = True
        On Error GoTo 0
    End If
End Sub

Private Sub GuardarReportePrestaciones(wsRep As Worksheet, ByVal fechaReporte As Date)
    If wsRep Is Nothing Then Exit Sub
    Dim t0 As Double: t0 = Timer

    Dim wb As Workbook: Set wb = wsRep.parent
    Dim base As String: base = PathReportesGenerados()
    Dim rutaMes As String: rutaMes = base & Format(fechaReporte, "mm-yyyy") & "\"
    EnsureFolder base
    EnsureFolder rutaMes

    Dim lastCol As Long
    lastCol = wsRep.Cells(1, wsRep.Columns.count).End(xlToLeft).Column

    Prest_AutoFit wsRep, lastCol

    Dim wsLog As Worksheet
    On Error Resume Next
    Set wsLog = wb.Sheets("Log")
    On Error GoTo 0
    If Not wsLog Is Nothing Then FormatearHojaLog wsLog

    On Error Resume Next
    If wsRep.Index <> 1 Then wsRep.Move Before:=wb.Sheets(1)
    On Error GoTo 0
    wsRep.Activate

    Dim lastRow As Long
    lastRow = wsRep.Cells(wsRep.Rows.count, 1).End(xlUp).row
    If lastRow >= 2 Then
        On Error Resume Next
        wsRep.Range("A2").Select
        With wsRep.parent.Windows(1)
            .FreezePanes = False
            .SplitRow = 1: .SplitColumn = 0
            .FreezePanes = True
        End With
        On Error GoTo 0
    End If

    Dim nombre As String
    nombre = NombreArchivoReporteSeguimiento("Reporte_Prestaciones", fechaReporte, ".xlsx")

    Application.DisplayAlerts = False
    SaveReportWorkbook wb, rutaMes & nombre, "Prestaciones", "Prestaciones"
    Application.DisplayAlerts = True

    wb.Close saveChanges:=False
    LogAdd "GUARDAR", "Prestaciones", rutaMes & nombre & " | Tiempo=" & DuracionTexto(Timer - t0)
    Set gLogBook = Nothing
End Sub

Private Function TimestampNombreReporte() As String
    TimestampNombreReporte = Format$(Now, "yyyymmdd_hhnn")
End Function

Private Function NombreArchivoReporteSeguimiento(ByVal prefijo As String, ByVal fechaReporte As Date, ByVal extension As String, Optional ByVal sufijo As String = "") As String
    Dim nombre As String
    nombre = prefijo & "_" & Year(fechaReporte) & "_" & Format$(Month(fechaReporte), "00")
    If Len(Trim$(sufijo)) > 0 Then nombre = nombre & "_" & Trim$(sufijo)
    NombreArchivoReporteSeguimiento = nombre & "_" & TimestampNombreReporte() & extension
End Function

Private Function NombreConTimestampPreciso(ByVal base As String) As String
    Dim stampPreciso As String
    stampPreciso = Format$(Now, "yyyymmdd_hhnnss")

    If Len(base) >= 14 Then
        If Mid$(base, Len(base) - 13, 1) = "_" _
           And Mid$(base, Len(base) - 4, 1) = "_" _
           And IsNumeric(Mid$(base, Len(base) - 12, 8)) _
           And IsNumeric(Right$(base, 4)) Then
            NombreConTimestampPreciso = Left$(base, Len(base) - 13) & stampPreciso
            Exit Function
        End If
    End If

    NombreConTimestampPreciso = base & "_" & stampPreciso
End Function

Private Function UniqueFullPath(ByVal fullPath As String) As String
    If Len(Trim$(fullPath)) = 0 Then Exit Function
    If Len(Dir$(fullPath)) = 0 Then
        UniqueFullPath = fullPath
        Exit Function
    End If

    Dim slashPos As Long, dotPos As Long
    Dim carpeta As String, fileName As String, base As String, ext As String
    Dim candidatoBase As String, candidato As String, intento As Long

    slashPos = InStrRev(fullPath, "\")
    If slashPos = 0 Then slashPos = InStrRev(fullPath, "/")
    If slashPos > 0 Then
        carpeta = Left$(fullPath, slashPos)
        fileName = Mid$(fullPath, slashPos + 1)
    Else
        carpeta = ""
        fileName = fullPath
    End If

    dotPos = InStrRev(fileName, ".")
    If dotPos > 0 Then
        base = Left$(fileName, dotPos - 1)
        ext = Mid$(fileName, dotPos)
    Else
        base = fileName
        ext = ""
    End If

    candidatoBase = NombreConTimestampPreciso(base)
    candidato = carpeta & candidatoBase & ext
    If Len(Dir$(candidato)) = 0 Then
        UniqueFullPath = candidato
        Exit Function
    End If

    For intento = 1 To 999
        candidato = carpeta & candidatoBase & "_" & Format$(CLng((Timer - Fix(Timer)) * 1000), "000") & Format$(intento, "000") & ext
        If Len(Dir$(candidato)) = 0 Then
            UniqueFullPath = candidato
            Exit Function
        End If
    Next intento

    UniqueFullPath = carpeta & candidatoBase & "_" & Format$(CLng(Timer * 1000), "0") & ext
End Function

' =========================
'  ETAPA 1: ENTRADAS (IO)
'  - Ubica y abre:
'       * ASIGNADOS (ltimo archivo en ...\Asignados\Gastos\)
'       * EJECUCIONES (ltimo archivo en ...\Ejecuciones\)
'       * EJECUCIONES (mismo mes ao anterior) en ...\Ejecuciones\YYYY-1\
'  - Expone helpers para leer encabezados y devolver Rangos/Arrays
' =========================

' --- PANEL (selector de mes) ---
Private Sub CrearPanelPrestaciones_SiNoExiste()
    Dim ws As Worksheet
    On Error Resume Next: Set ws = ThisWorkbook.Worksheets("Panel"): On Error GoTo 0
    If ws Is Nothing Then
        Set ws = ThisWorkbook.Worksheets.Add(Before:=ThisWorkbook.Sheets(1))
        ws.name = "Panel"
        ws.Range("A1").value = "Seleccione mes del reporte:"
        ws.Range("A2").value = "Mes (ene..dic):"
        ws.Range("B2").value = "ago"  ' valor por defecto
        With ws.Range("B2").Validation
            .Delete
            .Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, _
                 Operator:=xlBetween, Formula1:="ene,feb,mar,abr,may,jun,jul,ago,set,oct,nov,dic"
        End With
        ThisWorkbook.names.Add name:="MES_REPORTE", RefersTo:=ws.Range("B2")
    Else
        On Error Resume Next
        If ThisWorkbook.names("MES_REPORTE") Is Nothing Then _
            ThisWorkbook.names.Add name:="MES_REPORTE", RefersTo:=ws.Range("B2")
        On Error GoTo 0
    End If
End Sub

Public Function MesDesdePanel(ByVal ao As Long) As Long
    On Error Resume Next
    Dim s$: s = LCase$(CStr([MES_REPORTE].value))
    On Error GoTo 0
    Dim a: a = Array("ene", "feb", "mar", "abr", "may", "jun", "jul", "ago", "set", "oct", "nov", "dic")
    Dim i&: For i = 0 To 11: If s = a(i) Then MesDesdePanel = i + 1: Exit Function
    Next
    MesDesdePanel = Month(Date) ' fallback
End Function

Private Function AbrirRO(path$) As Workbook
    If Len(path) = 0 Or Len(Dir$(path)) = 0 Then Exit Function
    Application.DisplayAlerts = False
    Application.AskToUpdateLinks = False
    On Error Resume Next
    Set AbrirRO = Workbooks.Open(fileName:=path, readOnly:=True, UpdateLinks:=0, AddToMru:=False)
    On Error GoTo 0
    Application.DisplayAlerts = True
End Function

Public Function col(h As Object, ParamArray names()) As Long
    Dim i As Long, k As String
    For i = LBound(names) To UBound(names)
        k = NormalizeHeaderKey(names(i))
        If h.Exists(k) Then
            col = h(k)
            Exit Function
        End If
    Next i
    col = 0
End Function

Private Function MissingHeaders(h As Object, names As Variant) As String
    Dim i As Long, k As String, faltan As String
    For i = LBound(names) To UBound(names)
        k = NormalizeHeaderKey(names(i))
        If Not h.Exists(k) Then faltan = faltan & IIf(Len(faltan) > 0, ", ", "") & CStr(names(i))
    Next i
    MissingHeaders = IIf(Len(faltan) = 0, "(ninguno)", faltan)
End Function

Private Function Prest_HeadersFaltantes(pairs As Variant) As Variant
    Dim i As Long, res As Collection: Set res = New Collection
    For i = LBound(pairs) To UBound(pairs) Step 2
        If CLng(pairs(i + 1)) = 0 Then res.Add CStr(pairs(i))
    Next i
    If res.count = 0 Then
        Prest_HeadersFaltantes = Array()
    Else
        Dim arr() As String: ReDim arr(0 To res.count - 1)
        For i = 1 To res.count
            arr(i - 1) = res(i)
        Next i
        Prest_HeadersFaltantes = arr
    End If
End Function

' ================== ETAPA 1: LOCALIZAR Y CARGAR FUENTES ==================

Private Function CargarEntradasPrest() As TEntradasPrest
    Dim e As TEntradasPrest
    e.anio = Year(Date)
    CrearPanelPrestaciones_SiNoExiste
    e.mes = MesDesdePanel(e.anio)
    Dim wbAsig As Workbook, wsAsig As Worksheet
    Dim wbEjec As Workbook, wsEjec As Worksheet
    Dim wbEjecPrev As Workbook, wsEjecPrev As Worksheet
    Dim prevPath As String


    ' 1) Asignados (archivo ms reciente)
    e.rutaAsignados = UltimoExcelPorCreacion(P_ASIG_GASTOS)
    If Len(e.rutaAsignados) = 0 Then Err.Raise 1001, , "No se encontr archivo de Asignados en: " & P_ASIG_GASTOS
    Set wbAsig = AbrirRO(e.rutaAsignados)
    If wbAsig Is Nothing Then Err.Raise 1002, , "No se pudo abrir Asignados: " & e.rutaAsignados
    Set wsAsig = wbAsig.Sheets(1)

    ' 2) Ejecuciones (ao actual)  ltimo archivo suelto en la carpeta raz
    e.rutaEjecuciones = UltimoExcelPorCreacion(P_EJEC)
    If Len(e.rutaEjecuciones) = 0 Then Err.Raise 1003, , "No hay ejecuciones (ao actual) en: " & P_EJEC
    Set wbEjec = AbrirRO(e.rutaEjecuciones)
    If wbEjec Is Nothing Then Err.Raise 1004, , "No se pudo abrir Ejecuciones actual: " & e.rutaEjecuciones
    Set wsEjec = wbEjec.Sheets(1)

    ' 3) Ejecuciones (ao anterior)  ltimo archivo dentro de carpeta \YYYY-1\
    Dim pPrevCarp$: pPrevCarp = Replace(P_EJEC_PREV_FMT, "{YYYY}", CStr(e.anio - 1))
    prevPath = UltimoExcelPorCreacion(pPrevCarp)
    If Len(prevPath) = 0 Then
        ' no abortamos: se puede seguir sin variacin ni proyeccin basada en ao anterior
    Else
        Set wbEjecPrev = AbrirRO(prevPath)
        If Not wbEjecPrev Is Nothing Then Set wsEjecPrev = wbEjecPrev.Sheets(1)
    End If

    CargarEntradasPrest = e
End Function

' ================ TEST RPIDO (verifica deteccin sin clculos) ================
Public Sub Test_EntradasPrest()
    On Error GoTo EH
    Dim e As TEntradasPrest: e = CargarEntradasPrest()

    Debug.Print "Mes seleccionado:", e.mes, "A" & ChrW(241) & "o:", e.anio
    Debug.Print "Asignados:", e.rutaAsignados
    Debug.Print "Ejec actual:", e.rutaEjecuciones
    Debug.Print "Ejec prev:", IIf(Len("") = 0, "(no encontrado)", "")

    Dim wbAsig As Workbook
    InitReportContext True
    e = IO_CargarEntradas()
    Set wbAsig = OpenAsignadosWB()

    ' Chequeos de encabezados mnimos para continuar en Etapa 2
    Dim wsAsig As Worksheet
    Set wsAsig = wbAsig.Worksheets(1)
    Dim hA As Object: Set hA = HeaderMap(wsAsig, 1)
    Dim okA As Boolean
    okA = (col(hA, "PG", "PG Código numérico") > 0) And _
          (col(hA, "Spg", "Spg Código numérico") > 0) And _
          (col(hA, "Asignado", "Asignado Moneda Nacional", "Asignado moneda nacional") > 0)
    Debug.Print "Asignados: headers OK? "; okA

    Dim wbEjec As Workbook
    Dim wsEjec As Worksheet

    InitReportContext True
    e = IO_CargarEntradas()
    Set wbEjec = OpenEjecucionesWB()
    Set wsEjec = wbEjec.Worksheets(1)

    Dim hE As Object: Set hE = HeaderMap(wsEjec, 1)
    Dim okE As Boolean
    okE = (col(hE, "PG", "PG Código numérico") > 0) And _
          (col(hE, "Spg", "Spg Código numérico") > 0) And _
          (col(hE, "Importe Moneda Nacional", "Importe moneda nacional", "Importe MN", "Importe") > 0) And _
          (col(hE, "Fecha Valor", "Fecha valor", "Fecha de valor", "Fecha") > 0)
    Debug.Print "Ejecuciones actual: headers OK? "; okE

    MsgBox "ETAPA 1 OK." & vbCrLf & _
           "Mes=" & e.mes & " / A" & ChrW(241) & "o=" & e.anio & vbCrLf & _
           "Asignados=" & e.rutaAsignados & vbCrLf & _
           "Ejec actual=" & e.rutaEjecuciones & vbCrLf & _
           "Ejec prev=" & IIf(Len("") = 0, "(no encontrado)", ""), _
           vbInformation, "Prestaciones - Entradas"

Dim wbEjecPrev As Workbook

FIN:
    On Error Resume Next
    If Not wbAsig Is Nothing Then wbAsig.Close False
    If Not wbEjec Is Nothing Then wbEjec.Close False
    If Not wbEjecPrev Is Nothing Then wbEjecPrev.Close False
    Exit Sub
EH:
    MsgBox "Error ETAPA 1: " & Err.Number & " - " & Err.Description, vbCritical
    Resume FIN
End Sub

'==============================
' Helpers compactos
'==============================
Private Function BuildKey(ByVal rubro As Variant, ByVal raux As Variant, ByVal ue As Variant, _
                          ByVal obra As Variant, ByVal titular As Variant) As String
    BuildKey = Trim$(CStr(rubro)) & "-" & _
               Trim$(CStr(raux)) & "-" & _
               Digitos4(ue) & "-" & _
               Trim$(CStr(obra)) & "-" & _
               Trim$(CStr(titular))
End Function

' Combina clasif. y los niveles 1 a 5 en una sola cadena, separada por "|"
Private Function JoinClasifExt(ByVal clasif As Variant, _
                               ByVal n1 As Variant, ByVal n2 As Variant, _
                               ByVal n3 As Variant, ByVal n4 As Variant, _
                               ByVal n5 As Variant) As String
    JoinClasifExt = Trim$(CStr(clasif)) & "|" & _
                    Trim$(CStr(n1)) & "|" & _
                    Trim$(CStr(n2)) & "|" & _
                    Trim$(CStr(n3)) & "|" & _
                    Trim$(CStr(n4)) & "|" & _
                    Trim$(CStr(n5))
End Function

' Devuelve la primera columna que coincida con un nombre o con cualquiera de los sinnimos.
Private Function GetCol(ByVal h As Object, ByVal headerOrList As Variant) As Long
    If IsArray(headerOrList) Then
        GetCol = FirstHdr(h, headerOrList)
    Else
        GetCol = FirstHdr(h, Array(CStr(headerOrList)))
    End If
End Function
Private Sub DumpHeaders(ByVal ws As Worksheet, ByVal headerRow As Long)
    On Error Resume Next
    Dim lastCol As Long, c As Long, s As String
    lastCol = ws.Cells(headerRow, ws.Columns.count).End(xlToLeft).Column
    s = "Encabezados en fila " & headerRow & ": "
    For c = 1 To lastCol
        s = s & "[" & c & "=" & Trim$(CStr(ws.Cells(headerRow, c).value)) & "] "
    Next c
    Debug.Print s
End Sub
' === Keys ===
Private Function BuildKey4(ByVal rubro As Variant, ByVal raux As Variant, _
                           ByVal ue As Variant, ByVal obra As Variant) As String
    BuildKey4 = Trim$(CStr(rubro)) & "-" & _
                Trim$(CStr(raux)) & "-" & _
                Digitos4(ue) & "-" & _
                Trim$(CStr(obra))
End Function

Private Function BuildKey5(ByVal rubro As Variant, ByVal raux As Variant, ByVal ue As Variant, _
                           ByVal obra As Variant, ByVal titular As Variant) As String
    BuildKey5 = BuildKey4(rubro, raux, ue, obra) & "-" & Trim$(CStr(titular))
End Function

' --- Valores base para PRESTACIONES (PG=2; SPG={51,55,57,59}) ---
Private Function IsSPG_Prest(ByVal v As Variant) As Boolean
    Dim x As Long
    x = CLngFast(v)
    Select Case x
        Case 51, 55, 57, 59
            IsSPG_Prest = True
        Case Else
            IsSPG_Prest = False
    End Select
End Function

Private Function CrearValoresPrest_SinPivot(ByVal wsSrc As Worksheet) As Worksheet
    Set CrearValoresPrest_SinPivot = wsSrc
End Function

' === Crea/actualiza la hoja de panel con controles, validaciones y botones
Public Sub CrearPanelReportes()
    Dim ws As Worksheet
    Dim mesProyeccionPrevio As Variant

    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets("Panel de Reportes")
    On Error GoTo 0
    If ws Is Nothing Then
        Set ws = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Sheets(ThisWorkbook.Sheets.count))
        ws.name = "Panel de Reportes"
    End If

    mesProyeccionPrevio = ws.Range("B16").Value2
    ClearPanelReportShapes ws
    ResetValidationListCache ws
    ws.Cells.Clear
    ws.Tab.Color = RGB(0, 102, 204)

    On Error Resume Next
    ThisWorkbook.names("ui_ProcesarInactivas").Delete
    ThisWorkbook.names("UI_ProcesarInactivas").Delete
    ThisWorkbook.names("ui_MesPrestaciones").Delete
    ThisWorkbook.names("UI_MesPrestaciones_Num").Delete
    On Error GoTo 0

    With ws
        .Cells.Font.name = "Segoe UI"
        .Cells.Font.Size = 11
        .Columns("A:B").ColumnWidth = 30
        .Columns("D:D").ColumnWidth = 72
        .Rows("1:42").RowHeight = 21
        .Rows("1:1").RowHeight = 28

        .Range("A1").value = "Panel de Reportes"
        With .Range("A1")
            .Font.Size = 18
            .Font.Bold = True
        End With

        .Range("A3").value = "Reporte Gerencia General"
        With .Range("A3")
            .Font.Size = 13
            .Font.Bold = True
        End With

        .Range("A5").value = "A" & ChrW(241) & "o GG"
        With .Range("B5")
            .Clear
            .Font.name = "Segoe UI"
            .Font.Size = 11
            .Interior.Color = RGB(242, 242, 242)
            .HorizontalAlignment = xlLeft
            .Value2 = Year(Date)
            AssignPanelName target:=ws.Range("B5"), nameText:=NM_GG_ANIO_REPORTE
        End With

        .Range("A6").value = "Mes GG"
        With .Range("B6")
            .Clear
            .Font.name = "Segoe UI"
            .Font.Size = 11
            .Interior.Color = RGB(242, 242, 242)
            .HorizontalAlignment = xlLeft
            .value = MesesES()(Month(Date) - 1)
            AddValidationList ws.Range("B6"), MesesES()
            AssignPanelName target:=ws.Range("B6"), nameText:=NM_GG_MES_REPORTE
        End With

        .Range("A13").value = "Reportes de seguimiento presupuestal"
        With .Range("A13")
            .Font.Size = 13
            .Font.Bold = True
        End With

        .Range("A15").value = "A" & ChrW(241) & "o reporte"
        With .Range("B15")
            .Clear
            .Font.name = "Segoe UI"
            .Font.Size = 11
            .Interior.Color = RGB(242, 242, 242)
            .HorizontalAlignment = xlLeft
            .Value2 = Year(Date)
            AssignPanelName target:=ws.Range("B15"), nameText:=NM_ANIO_REPORTE
        End With

        .Range("D15").value = "Se usa para buscar fuentes en carpetas anuales bajo DatosDescargados."
        With .Range("D15")
            .Font.name = "Segoe UI"
            .Font.Size = 10
        End With
    End With

    MakeButton ws, "Generar Reporte GG", 8, MACRO_GG, Big:=True
    MakeButton ws, "Generar TD detallada GG", 10, MACRO_GG_TD_DET, Big:=True

    MakeButton ws, "Generar TODOS los reportes", 17, MACRO_TODOS, Big:=True
    MakeButton ws, "Reporte: Destajos", 20, MACRO_DEST
    MakeButton ws, "Reporte: Transferencias", 22, MACRO_TRANS
    MakeButton ws, "Reporte: Recursos", 24, MACRO_RECURSOS
    MakeButton ws, "Reporte: Cajas Chicas", 26, MACRO_CAJAS
    MakeButton ws, "Reporte: Sueldos", 28, MACRO_SUELDOS
    MakeButton ws, "Reporte: Loc Sueldos", 30, MACRO_LOC_SUELDOS
    MakeButton ws, "Reporte: Vi" & ChrW(225) & "ticos", 32, MACRO_VIA
    MakeButton ws, "Reporte: Inversiones", 34, MACRO_INV
    MakeButton ws, "Reporte: Gastos Operativos", 36, MACRO_GO
    MakeButton ws, "Reporte: Gastos Estrat" & ChrW(233) & "gicos", 38, MACRO_GE
    MakeButton ws, "Reporte: Control Programa Rubro", 40, MACRO_CTRL_PROG_RUBRO
    MakeButton ws, "Abrir panel de gr" & ChrW(225) & "ficos de tendencias", 42, MACRO_GRAFICOS_TENDENCIAS

    ws.Range("B16").Value2 = mesProyeccionPrevio
    Proy_PrepararPanel ws
    DejarSoloPanelPrincipalVisible ws
    OcultarPanelTecnicoGG
End Sub

Private Sub DejarSoloPanelPrincipalVisible(ByVal wsPanel As Worksheet)
    Dim ws As Worksheet

    If wsPanel Is Nothing Then Exit Sub

    On Error Resume Next
    wsPanel.Visible = xlSheetVisible
    wsPanel.Activate
    For Each ws In ThisWorkbook.Worksheets
        If StrComp(ws.name, wsPanel.name, vbTextCompare) <> 0 Then
            ws.Visible = xlSheetVeryHidden
        End If
    Next ws
    On Error GoTo 0
End Sub

Private Sub OcultarPanelTecnicoGG()
    Dim ws As Worksheet

    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets("Panel Reportes")
    On Error GoTo 0

    If ws Is Nothing Then Exit Sub

    On Error Resume Next
    If ActiveSheet.name = ws.name Then
        ThisWorkbook.Worksheets("Panel de Reportes").Activate
    End If
    ws.Visible = xlSheetVeryHidden
    On Error GoTo 0
End Sub

Public Sub Boton_GenerarDestajos_Click()
    On Error GoTo EH
    UI_Run_Destajos
    Exit Sub
EH: MsgBox "No se pudo generar reporte de destajos." & vbCrLf & _
           "Detalle (" & Err.Number & "): " & Err.Description, vbCritical
End Sub

Public Sub Boton_GenerarTransferencias_Click()
    On Error GoTo EH
    SP_EnsureCWD
    UI_Run_Transferencias
    Exit Sub
EH: MsgBox "No se pudo generar reporte de transferencias." & vbCrLf & _
           "Detalle (" & Err.Number & "): " & Err.Description, vbCritical
End Sub

Public Sub Boton_GenerarCajasChicas_Click()
    On Error GoTo EH
    UI_Run_CajasChicas
    Exit Sub
EH: MsgBox "No se pudo generar reporte de cajas chicas." & vbCrLf & _
           "Detalle (" & Err.Number & "): " & Err.Description, vbCritical
End Sub

Public Sub Boton_GenerarLocSueldos_Click()
    On Error GoTo EH
    UI_Run_LocSueldos
    Exit Sub
EH: MsgBox "No se pudo generar reporte de LOC sueldos." & vbCrLf & _
           "Detalle (" & Err.Number & "): " & Err.Description, vbCritical
End Sub

Public Sub Boton_GenerarGastosEstrategicos_Click()
    On Error GoTo EH
    UI_Run_GastosEstrategicos
    Exit Sub
EH:
    MsgBox "No se pudo generar reporte de gastos estratgicos." & vbCrLf & _
           "Detalle (" & Err.Number & "): " & Err.Description, vbCritical
End Sub

Public Sub Boton_GenerarViaticos_Click()
    On Error GoTo EH
    UI_Run_Viaticos
    Exit Sub
EH:
    MsgBox "No se pudo generar reporte de viticos." & vbCrLf & _
           "Detalle (" & Err.Number & "): " & Err.Description, vbCritical
End Sub

Public Sub Boton_GenerarGastosOperativos_Click()
On Error GoTo EH
    UI_Run_GastosOperativos
Exit Sub
EH:
MsgBox "No se pudo generar reporte de gastos operativos." & vbCrLf & _
"Detalle (" & Err.Number & "): " & Err.Description, vbCritical
End Sub

Public Sub Boton_GenerarInversiones_Click()
    On Error GoTo EH
    UI_Run_Inversiones
    Exit Sub
EH:
    MsgBox "No se pudo generar reporte de inversiones." & vbCrLf & _
           "Detalle (" & Err.Number & "): " & Err.Description, vbCritical
End Sub

Public Sub Boton_GenerarTodos_Click()
    On Error GoTo EH
    SP_EnsureCWD
    UI_Run_Todos
    Exit Sub
EH:
    MsgBox "No se pudieron generar todos los reportes." & vbCrLf & _
           "Detalle (" & Err.Number & "): " & Err.Description, vbCritical
End Sub

' ==== 3) Helpers para enganchar .OnAction aunque MakeButton no lo haga ====
Public Sub AttachAction(ByVal ws As Worksheet, ByVal caption As String, _
                        ByVal macroName As String, Optional ByVal shapeName As String = "")
    Dim sh As Shape
    If Len(shapeName) > 0 Then
        On Error Resume Next
        Set sh = ws.Shapes(shapeName)
        On Error GoTo 0
    End If
    If sh Is Nothing Then Set sh = FindShapeByCaption(ws, caption)
    If Not sh Is Nothing Then
        sh.OnAction = macroName
        If Len(shapeName) > 0 Then On Error Resume Next: sh.name = shapeName: On Error GoTo 0
    End If
End Sub

Private Function FindShapeByCaption(ByVal ws As Worksheet, ByVal caption As String) As Shape
    Dim sh As Shape
    For Each sh In ws.Shapes
        If HasText_(sh) Then
            If Trim$(GetText_(sh)) = caption Then
                Set FindShapeByCaption = sh
                Exit Function
            End If
        End If
    Next
End Function

Private Function HasText_(ByVal sh As Shape) As Boolean
    On Error Resume Next
    HasText_ = (sh.TextFrame2.HasText Or sh.TextFrame.Characters.count > 0)
End Function

Private Function GetText_(ByVal sh As Shape) As String
    On Error Resume Next
    If sh.TextFrame2.HasText Then
        GetText_ = sh.TextFrame2.TextRange.text
    Else
        GetText_ = sh.TextFrame.Characters.text
    End If
End Function

' === Nombres definidos del panel ===
Private Sub AssignPanelName(ByVal target As Range, ByVal nameText As String)
    If target Is Nothing Then Exit Sub
    If Len(nameText) = 0 Then Exit Sub

    On Error Resume Next
    ThisWorkbook.names(nameText).Delete
    On Error GoTo 0

    On Error Resume Next
    ThisWorkbook.names.Add name:=nameText, RefersTo:=target, Visible:=True
    If Err.Number <> 0 Then
        Err.Clear
        target.name = nameText
    End If
    On Error GoTo 0
End Sub

' === Helpers de construccin de UI ===
Private Sub ClearPanelReportShapes(ByVal ws As Worksheet)
    Dim idx As Long

    If ws Is Nothing Then Exit Sub

    On Error Resume Next
    For idx = ws.Shapes.count To 1 Step -1
        ws.Shapes(idx).Delete
    Next idx
    On Error GoTo 0
End Sub

Private Function PanelReportMacroAction(ByVal actionName As String) As Boolean
    Select Case actionName
        Case MACRO_TODOS, MACRO_DEST, MACRO_TRANS, _
             MACRO_CAJAS, MACRO_SUELDOS, MACRO_RECURSOS, MACRO_VIA, _
             MACRO_GO, MACRO_GE, MACRO_INV, MACRO_LOC_SUELDOS, _
             MACRO_CTRL_PROG_RUBRO, MACRO_GG, MACRO_GG_TD_DET
            PanelReportMacroAction = True
        Case Else
            PanelReportMacroAction = False
    End Select
End Function

Private Sub AddValidationList(ByVal target As Range, ByVal Items As Variant)
    Dim listItems As Variant
    Dim parts() As String
    Dim i As Long
    Dim baseIdx As Long
    Dim formula As String

    If target Is Nothing Then Exit Sub

    If IsArray(Items) Then
        listItems = Items
    Else
        listItems = Split(CStr(Items), ",")
    End If

    On Error GoTo SafeExit

    ReDim parts(0 To UBound(listItems) - LBound(listItems))
    baseIdx = LBound(listItems)

    For i = LBound(listItems) To UBound(listItems)
        parts(i - baseIdx) = Trim$(CStr(listItems(i)))
    Next i

    formula = Join(parts, ",")

    If Len(formula) = 0 Then Exit Sub
    If Len(formula) > 255 Then Exit Sub

    On Error Resume Next
    target.Validation.Delete
    Err.Clear

    target.Validation.Add Type:=xlValidateList, _
                          AlertStyle:=xlValidAlertStop, _
                          Operator:=xlBetween, _
                          Formula1:=formula

    If Err.Number <> 0 Then
        Err.Clear
        target.Validation.Delete
        Exit Sub
    End If

    With target.Validation
        .IgnoreBlank = True
        .InCellDropdown = True
        .InputTitle = ""
        .ErrorTitle = "Valor no v" & ChrW(225) & "lido"
        .InputMessage = ""
        .ErrorMessage = "Elige un valor de la lista."
        .ShowInput = True
        .ShowError = True
    End With

SafeExit:
End Sub

Private Function ValidationHelperSheet(Optional ByVal fallbackParent As Worksheet = Nothing) As Worksheet
    Dim ws As Worksheet

    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(VALIDATION_SHEET_NAME)
    On Error GoTo 0

    If ws Is Nothing Then
        On Error Resume Next
        Set ws = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Sheets(ThisWorkbook.Sheets.count))
        If Err.Number <> 0 Then
            Err.Clear
            On Error GoTo 0
            If Not fallbackParent Is Nothing Then
                mValidationUseFallback = True
                Set ValidationHelperSheet = fallbackParent
                Exit Function
            Else
                Set ValidationHelperSheet = Nothing
                Exit Function
            End If
        End If
        On Error GoTo 0
        ws.name = VALIDATION_SHEET_NAME
    End If

    mValidationUseFallback = False
    If ws.Visible <> xlSheetVeryHidden Then
        On Error Resume Next
        ws.Visible = xlSheetVeryHidden
        On Error GoTo 0
    End If

    Set ValidationHelperSheet = ws
End Function

Private Sub ResetValidationListCache(ByVal panelSheet As Worksheet)
    Dim helper As Worksheet

    Set helper = ValidationHelperSheet(panelSheet)
    If helper Is Nothing Then Exit Sub

    If Not mValidationUseFallback Then
        helper.Cells.Clear
    End If

    mValidationListNextCol = 1

    If helper.Visible <> xlSheetVeryHidden Then
        On Error Resume Next
        helper.Visible = xlSheetVeryHidden
        On Error GoTo 0
    End If
End Sub

Private Function MesesES() As Variant
    MesesES = Array("Enero", "Febrero", "Marzo", "Abril", "Mayo", "Junio", _
                    "Julio", "Agosto", "Setiembre", "Octubre", "Noviembre", "Diciembre")
End Function

Private Function MesTextoANumero(ByVal mesTxt As String) As Long
    Dim meses As Variant
    Dim i As Long
    Dim normalizado As String

    meses = MesesES()
    normalizado = LCase$(Trim$(mesTxt))

    For i = LBound(meses) To UBound(meses)
        If LCase$(CStr(meses(i))) = normalizado Then
            MesTextoANumero = i - LBound(meses) + 1
            Exit Function
        End If
    Next i

    If IsNumeric(normalizado) Then
        MesTextoANumero = CLng(normalizado)
    End If
End Function

Private Function SplitListItems(ByVal raw As String) As Variant
    Dim delimiter As String

    If InStr(raw, ";") > 0 And InStr(raw, ",") = 0 Then
        delimiter = ";"
    Else
        delimiter = ","
    End If

    SplitListItems = Split(raw, delimiter)
End Function

Private Sub MakeButton(ByVal ws As Worksheet, ByVal Titulo As String, ByVal fila As Long, ByVal macroName As String, Optional ByVal Big As Boolean = False)
    Dim sh As Shape
    Dim leftPos As Double, topPos As Double, ancho As Double, alto As Double

    leftPos = ws.Range("A" & fila).Left
    topPos = ws.Range("A" & fila).top
    ancho = IIf(Big, ws.Range("A" & fila & ":C" & fila).Width + 40, ws.Range("A" & fila & ":B" & fila).Width + 20)
    alto = 28
    Set sh = ws.Shapes.AddShape(Type:=msoShapeRoundedRectangle, _
                                Left:=leftPos, top:=topPos, Width:=ancho, Height:=alto)
    With sh
        On Error Resume Next
        .name = "btnPanel_" & Format$(fila, "00")
        On Error GoTo 0
        .TextFrame2.TextRange.text = Titulo
        .TextFrame2.TextRange.Font.name = "Segoe UI"
        .TextFrame2.TextRange.Font.Size = IIf(Big, 12, 11)
        .TextFrame2.TextRange.Font.Bold = msoTrue
        .Fill.ForeColor.RGB = IIf(Big, RGB(0, 120, 215), RGB(77, 153, 219)) ' azules suaves
        .Line.Visible = msoFalse
        .Shadow.Type = msoShadow6
        .Shadow.ForeColor.RGB = RGB(200, 200, 200)
        .OnAction = macroName
    End With
End Sub

' === Lectura de parmetros del panel ===
Private Function UI_ProcesarInactivas() As VbMsgBoxResult
    UI_ProcesarInactivas = vbYes
End Function

Private Function UI_MesPrestaciones_Num() As Long
    UI_MesPrestaciones_Num = Month(Date)
End Function

' === Lanzadores  adaptan parmetros globales y llaman a los reportes ===

Private Sub UI_PropagarProcesarInactivas()
    gProcesarInactivas = vbYes
    gDefaultInactivas = vbYes
    gTieneDecisionInactivas = True
    gProcesarInactivasFromPanel = False
End Sub



' =========================
'  REPORTE CONTROL PROGRAMA+RUBRO (Gastos/Ingresos)
' =========================
Public Sub GenerarReporteControlProgramaRubro()
    Dim wsG As Worksheet, wsI As Worksheet, wbOut As Workbook
    Dim fechaRep As Date
    Dim fechaNombre As Date
    Dim base As String, rutaMes As String, nombre As String, fullPath As String

    InitReportContext True
    Integridad_IniciarReporte "Control Programa Rubro"
    Set wbOut = Application.Workbooks.Add(xlWBATWorksheet)
    Set wsG = wbOut.Sheets(1)
    wsG.name = "Gastos"
    Set wsI = wbOut.Worksheets.Add(After:=wsG)
    wsI.name = "Ingresos"

    fechaRep = Date
    CargarControlProgramaRubro_Gastos wsG, fechaRep
    CargarControlProgramaRubro_Ingresos wsI, fechaRep
    InmovilizarEncabezado wsG
    InmovilizarEncabezado wsI

    fechaNombre = FechaNombreControlProgramaRubro()

    base = PathReportesGenerados()
    rutaMes = base & Format(fechaNombre, "mm-yyyy") & "\"
    EnsureFolder base
    EnsureFolder rutaMes

    nombre = NombreArchivoReporteSeguimiento("Reporte_Control_ProgramaRubro", fechaNombre, ".xlsx")
    fullPath = rutaMes & nombre

    Application.DisplayAlerts = False
    SaveReportWorkbook wbOut, fullPath, "Control Programa Rubro", "CONTROL"
    Application.DisplayAlerts = True
    wbOut.Close saveChanges:=False
    LogAdd "GUARDAR", "ControlProgramaRubro", fullPath
End Sub

Private Function FechaNombreControlProgramaRubro() As Date
    Dim fechaGastos As Date, fechaRecursos As Date

    fechaGastos = FechaDesdeUltimoAsignados(False)
    fechaRecursos = FechaDesdeUltimoAsignados(True)

    If fechaGastos > 0 Then
        FechaNombreControlProgramaRubro = fechaGastos
    ElseIf fechaRecursos > 0 Then
        FechaNombreControlProgramaRubro = fechaRecursos
    Else
        FechaNombreControlProgramaRubro = Date
    End If
End Function

Private Function FechaDesdeUltimoAsignados(ByVal esRecursos As Boolean) As Date
    Dim pathAsig As String

    If esRecursos Then
        pathAsig = UltimoExcelPorCreacion(PathAsignadosRecursos())
    Else
        pathAsig = ResolveLatestSource("Control Programa Rubro", "AsignadosGastos", "*.xls*", reportYear())
    End If

    If Len(pathAsig) = 0 Then Exit Function

    On Error Resume Next
    FechaDesdeUltimoAsignados = FileDateTime(pathAsig)
    If Err.Number <> 0 Then
        Err.Clear
        FechaDesdeUltimoAsignados = FileCreationDate(pathAsig)
    End If
    On Error GoTo 0
End Function

Private Sub InmovilizarEncabezado(ByVal ws As Worksheet)
    If ws Is Nothing Then Exit Sub

    ws.Activate
    With ActiveWindow
        .FreezePanes = False
        .SplitColumn = 0
        .SplitRow = 2
        .FreezePanes = True
    End With
End Sub

Private Sub CargarControlProgramaRubro_Gastos(ByVal ws As Worksheet, ByVal fechaRep As Date)
    Dim dicBase As Object, dicEjec As Object, dicComp As Object
    Set dicBase = CargarBaseGastosProgramaRubro()
    Set dicEjec = CargarEjecucionesGastosProgramaRubro()
    Set dicComp = CargarCompromisosGastosProgramaRubro()
    EscribirControlProgramaRubro_Gastos ws, dicBase, dicEjec, dicComp, fechaRep
End Sub

Private Sub CargarControlProgramaRubro_Ingresos(ByVal ws As Worksheet, ByVal fechaRep As Date)
    Dim dicBase As Object, dicRec As Object
    Set dicBase = CargarBaseIngresosProgramaRubro()
    Set dicRec = CargarRecaudacionesIngresosProgramaRubro()
    EscribirControlProgramaRubro_Ingresos ws, dicBase, dicRec, fechaRep
End Sub

Private Function NormalizarProgRubroKey(ByVal prog As Variant, ByVal rubro As Variant) As String
    Dim sProg As String, sRubro As String
    sProg = Trim$(SafeStr(prog))
    sRubro = NormalizarCodigo6(rubro)
    If Len(sProg) = 0 Or Len(sRubro) = 0 Then Exit Function
    NormalizarProgRubroKey = sProg & "|" & sRubro
End Function

Private Function NormalizarProgAuxKey(ByVal prog As Variant, ByVal raux As Variant) As String
    Dim sProg As String, sAux As String
    sProg = Trim$(SafeStr(prog))
    sAux = NormalizarCodigo6(raux)
    If Len(sProg) = 0 Or Len(sAux) = 0 Then Exit Function
    NormalizarProgAuxKey = sProg & "|" & sAux
End Function

Private Function AliasesDescripcionPG() As Variant
    ' Incluye encabezado real usado por fuentes ("Descripcin PG.")
    ' y variantes razonables para tolerar diferencias de tilde/punto/case/espacios.
    AliasesDescripcionPG = Array( _
        "Descripcin PG.", "Descripcion PG.", _
        "Descripcin PG", "Descripcion PG", "Desc PG", _
        "Descripcin Programa", "Descripcion Programa", _
        "Descripcin PG.", "Descripcin PG", "Descripcin Programa")
End Function

Private Function CargarBaseGastosProgramaRubro() As Object
    Dim dict As Object
    Set dict = CreateObject("Scripting.Dictionary")
    dict.CompareMode = vbTextCompare

    Dim pathAsig As String
    pathAsig = ResolveLatestSource("Control Programa Rubro", "AsignadosGastos", "*.xls*", reportYear())
    If Len(pathAsig) = 0 Then
        Set CargarBaseGastosProgramaRubro = dict
        Exit Function
    End If

    Dim wb As Workbook, ws As Worksheet, rng As Range, h As Object
    Set wb = AbrirLigero(pathAsig, True)
    Set ws = wb.Sheets(1)
    Set rng = RangoDatosTight(ws, 1, 1)
    If rng Is Nothing Then GoTo FIN
    Set h = HeaderMapCached(ws, 1)

    Dim cPG As Long, cRubro As Long, cDescProg As Long, cDescRubro As Long
    Dim cAsig As Long, cAfec As Long, cEjecCons As Long, cCompCons As Long
    cPG = FirstHdr(h, Array("PG", "PG Cdigo numrico", "PG CODIGO NUMERICO"))
    cRubro = FirstHdr(h, Array("Rubro", "Rubro Cdigo numrico"))
    cDescProg = FirstHdr(h, AliasesDescripcionPG())
    cDescRubro = FirstHdr(h, Array( _
        "Descripción Rubro", "Descripcion Rubro", "Descripcin Rubro"))
    cAsig = FirstHdr(h, Array("Asignado", "Suma de Asignado", "Asignado Moneda Nacional"))
    cAfec = FirstHdr(h, Array("Afectado", "Suma de Afectado"))
    cEjecCons = FirstHdr(h, Array("Ejecutado", "Suma de Ejecutado"))
    cCompCons = FirstHdr(h, Array("Comprometido", "Suma de Comprometido"))
    If cPG * cRubro = 0 Then GoTo FIN
    Integridad_MarcarFuente "AsignadosGastos"

    Dim aPG, aR, aDP, aDR, aAsig, aAfec, aE, aC, n As Long, i As Long
    aPG = rng.Columns(cPG - rng.Column + 1).Value2
    aR = rng.Columns(cRubro - rng.Column + 1).Value2
    If cDescProg > 0 Then aDP = rng.Columns(cDescProg - rng.Column + 1).Value2
    If cDescRubro > 0 Then aDR = rng.Columns(cDescRubro - rng.Column + 1).Value2
    If cAsig > 0 Then aAsig = rng.Columns(cAsig - rng.Column + 1).Value2
    If cAfec > 0 Then aAfec = rng.Columns(cAfec - rng.Column + 1).Value2
    If cEjecCons > 0 Then aE = rng.Columns(cEjecCons - rng.Column + 1).Value2
    If cCompCons > 0 Then aC = rng.Columns(cCompCons - rng.Column + 1).Value2
    n = rng.Rows.count

    Dim key As String, vals As Variant
    Dim sourceMapped As Boolean
    Dim asigOk As Boolean, afecOk As Boolean, ejecOk As Boolean, compOk As Boolean
    For i = 2 To n
        key = NormalizarProgRubroKey(SafeArrVal(aPG, i, 1), SafeArrVal(aR, i, 1))
        sourceMapped = (Len(key) > 0)
        asigOk = False: afecOk = False: ejecOk = False: compOk = False
        If cAsig > 0 Then
            asigOk = Integridad_RegistrarFuenteSegura( _
                "Gastos", "AsignadosGastos", "Asignado", SafeArrVal(aAsig, i, 1), _
                sourceMapped, IIf(sourceMapped, key, "CLAVE_VACIA"), _
                "Control Gastos/Asignados fila " & CStr(rng.row + i - 1))
        End If
        If cAfec > 0 Then
            afecOk = Integridad_RegistrarFuenteSegura( _
                "Gastos", "AsignadosGastos", "Afectado", SafeArrVal(aAfec, i, 1), _
                sourceMapped, IIf(sourceMapped, key, "CLAVE_VACIA"), _
                "Control Gastos/Asignados fila " & CStr(rng.row + i - 1))
        End If
        If cEjecCons > 0 Then
            ejecOk = Integridad_RegistrarFuenteSegura( _
                "Gastos", "AsignadosGastos", "Ejecutado consulta", SafeArrVal(aE, i, 1), _
                sourceMapped, IIf(sourceMapped, key, "CLAVE_VACIA"), _
                "Control Gastos/Asignados fila " & CStr(rng.row + i - 1))
        End If
        If cCompCons > 0 Then
            compOk = Integridad_RegistrarFuenteSegura( _
                "Gastos", "AsignadosGastos", "Comprometido consulta", SafeArrVal(aC, i, 1), _
                sourceMapped, IIf(sourceMapped, key, "CLAVE_VACIA"), _
                "Control Gastos/Asignados fila " & CStr(rng.row + i - 1))
        End If
        If Not sourceMapped Then GoTo NextRow
        If Not dict.Exists(key) Then dict.Add key, Array(Trim$(SafeStr(SafeArrVal(aPG, i, 1))), "", NormalizarCodigo6(SafeArrVal(aR, i, 1)), "", 0#, 0#, 0#, 0#)
        vals = dict(key)
        If cDescProg > 0 And Len(Trim$(SafeArrStr(aDP, i, 1))) > 0 Then vals(1) = SafeArrStr(aDP, i, 1)
        If cDescRubro > 0 And Len(Trim$(SafeArrStr(aDR, i, 1))) > 0 Then vals(3) = SafeArrStr(aDR, i, 1)
        If cAsig > 0 And asigOk Then vals(4) = CDbl(vals(4)) + CDblFast(SafeArrVal(aAsig, i, 1))
        If cAfec > 0 And afecOk Then vals(5) = CDbl(vals(5)) + CDblFast(SafeArrVal(aAfec, i, 1))
        If cEjecCons > 0 And ejecOk Then vals(6) = CDbl(vals(6)) + CDblFast(SafeArrVal(aE, i, 1))
        If cCompCons > 0 And compOk Then vals(7) = CDbl(vals(7)) + CDblFast(SafeArrVal(aC, i, 1))
        dict(key) = vals
NextRow:
    Next i

FIN:
    If Not wb Is Nothing Then wb.Close False
    Set CargarBaseGastosProgramaRubro = dict
End Function

Private Function CargarEjecucionesGastosProgramaRubro() As Object
    Dim dict As Object: Set dict = CreateObject("Scripting.Dictionary")
    dict.CompareMode = vbTextCompare

    Dim ult As String: ult = UltimoExcelPorCreacion(PathEjecuciones())
    If Len(ult) = 0 Then Set CargarEjecucionesGastosProgramaRubro = dict: Exit Function

    Dim wb As Workbook, ws As Worksheet, rng As Range, h As Object
    Set wb = AbrirLigero(ult, True): Set ws = wb.Sheets(1)
    Set rng = RangoDatosTight(ws, 1, 1): If rng Is Nothing Then GoTo FIN
    Set h = HeaderMapCached(ws, 1)

    Dim cPG As Long, cR As Long, cF As Long, cI As Long, cE As Long
    cPG = FirstHdr(h, Array("PG Cdigo numrico", "PG CODIGO NUMERICO", "PG"))
    cR = FirstHdr(h, Array("Rubro Cdigo numrico", "RUBRO CODIGO NUMERICO", "Rubro"))
    cF = FirstHdr(h, Array("Fecha valor", "FECHA VALOR", "FECHA"))
    cI = FirstHdr(h, Array("Importe moneda nacional", "IMPORTE MONEDA NACIONAL", "IMPORTE", "MONTO"))
    cE = FirstHdr(h, Array("Estado", "ESTADO"))
    If cPG * cR * cF * cI = 0 Then GoTo FIN
    Integridad_MarcarFuente "Ejecuciones"

    Dim aPG, aR, aF, aI, aE, n As Long, i As Long, mm As Long, key As String
    aPG = rng.Columns(cPG - rng.Column + 1).Value2
    aR = rng.Columns(cR - rng.Column + 1).Value2
    aF = rng.Columns(cF - rng.Column + 1).Value2
    aI = rng.Columns(cI - rng.Column + 1).Value2
    If cE > 0 Then aE = rng.Columns(cE - rng.Column + 1).Value2
    n = rng.Rows.count

    Dim vals As Variant, importe As Double, sourceMapped As Boolean
    For i = 2 To n
        If cE > 0 Then If gProcesarInactivas <> vbYes And SafeArrStr(aE, i, 1) <> ITEM_ACTIVA Then GoTo NextRow
        mm = TryGetMonth(SafeArrVal(aF, i, 1))
        If mm < 1 Or mm > 12 Then
            Integridad_RegistrarProblema "Control Gastos/Ejecuciones fila " & _
                CStr(rng.row + i - 1) & ": fecha o mes invalido [" & _
                SafeShow(SafeArrVal(aF, i, 1)) & "]"
            GoTo NextRow
        End If
        key = NormalizarProgRubroKey(SafeArrVal(aPG, i, 1), SafeArrVal(aR, i, 1))
        sourceMapped = (Len(key) > 0)
        If Not Integridad_RegistrarFuenteSegura( _
            "Gastos", "Ejecuciones", Integridad_MesHeader(mm), SafeArrVal(aI, i, 1), _
            sourceMapped, IIf(sourceMapped, key, "CLAVE_VACIA"), _
            "Control Gastos/Ejecuciones fila " & CStr(rng.row + i - 1)) Then
            GoTo NextRow
        End If
        If Not sourceMapped Then GoTo NextRow
        If Not dict.Exists(key) Then dict.Add key, Array(0#, 0#, 0#, 0#, 0#, 0#, 0#, 0#, 0#, 0#, 0#, 0#, 0#)
        vals = dict(key)
        importe = CDblFast(SafeArrVal(aI, i, 1))
        vals(mm - 1) = CDbl(vals(mm - 1)) + importe
        vals(12) = CDbl(vals(12)) + importe
        dict(key) = vals
NextRow:
    Next i

FIN:
    If Not wb Is Nothing Then wb.Close False
    Set CargarEjecucionesGastosProgramaRubro = dict
End Function

Private Function CargarCompromisosGastosProgramaRubro() As Object
    Dim dict As Object: Set dict = CreateObject("Scripting.Dictionary")
    dict.CompareMode = vbTextCompare

    Dim ult As String: ult = UltimoExcelPorCreacion(PathCompromisos())
    If Len(ult) = 0 Then Set CargarCompromisosGastosProgramaRubro = dict: Exit Function

    Dim wb As Workbook, ws As Worksheet, rng As Range, h As Object
    Set wb = AbrirLigero(ult, True): Set ws = wb.Sheets(1)
    Set rng = RangoDatosTight(ws, 1, 1): If rng Is Nothing Then GoTo FIN
    Set h = HeaderMapCached(ws, 1)

    Dim cPG As Long, cR As Long, cI As Long, cE As Long
    cPG = FirstHdr(h, Array("PG Cdigo numrico", "PG CODIGO NUMERICO", "PG"))
    cR = FirstHdr(h, Array("Rubro Cdigo numrico", "RUBRO CODIGO NUMERICO", "Rubro"))
    cI = FirstHdr(h, Array("Importe moneda nacional", "IMPORTE MONEDA NACIONAL", "IMPORTE", "MONTO"))
    cE = FirstHdr(h, Array("Estado", "ESTADO"))
    If cPG * cR * cI = 0 Then GoTo FIN
    Integridad_MarcarFuente "Compromisos"

    Dim aPG, aR, aI, aE, n As Long, i As Long, key As String
    aPG = rng.Columns(cPG - rng.Column + 1).Value2
    aR = rng.Columns(cR - rng.Column + 1).Value2
    aI = rng.Columns(cI - rng.Column + 1).Value2
    If cE > 0 Then aE = rng.Columns(cE - rng.Column + 1).Value2
    n = rng.Rows.count

    Dim importe As Double, sourceMapped As Boolean
    For i = 2 To n
        If cE > 0 Then If gProcesarInactivas <> vbYes And SafeArrStr(aE, i, 1) <> ITEM_ACTIVA Then GoTo NextRow
        key = NormalizarProgRubroKey(SafeArrVal(aPG, i, 1), SafeArrVal(aR, i, 1))
        sourceMapped = (Len(key) > 0)
        If Not Integridad_RegistrarFuenteSegura( _
            "Gastos", "Compromisos", "Comprometido", SafeArrVal(aI, i, 1), _
            sourceMapped, IIf(sourceMapped, key, "CLAVE_VACIA"), _
            "Control Gastos/Compromisos fila " & CStr(rng.row + i - 1)) Then
            GoTo NextRow
        End If
        If Not sourceMapped Then GoTo NextRow
        importe = CDblFast(SafeArrVal(aI, i, 1))
        dict(key) = NzD(dict(key)) + importe
NextRow:
    Next i

FIN:
    If Not wb Is Nothing Then wb.Close False
    Set CargarCompromisosGastosProgramaRubro = dict
End Function

Private Sub EscribirControlProgramaRubro_Gastos(ByVal ws As Worksheet, ByVal dicBase As Object, ByVal dicEjec As Object, ByVal dicComp As Object, ByVal fechaRep As Date)
    Dim headers As Variant
    headers = Array("Programa", "Descripción Programa", "Rubro", "Descripción Rubro", "Asignado", _
                    "Ene", "Feb", "Mar", "Abr", "May", "Jun", "Jul", "Ago", "Set", "Oct", "Nov", "Dic", _
                    "Acumulado", "Ejecutado consulta", "Dif. ejecutado", "Afectado", _
                    "Comprometido", "Comprometido consulta", "Dif. comprometido", "Comp. no liq.", "Saldo", "% Ejecutado")

    ws.Cells.Clear
    ws.Range("A1:B1").Merge
    ws.Range("A1").Value2 = "Fecha de reporte: " & Format(fechaRep, "dd/mm/yyyy")
    ws.Range("A2").Resize(1, UBound(headers) + 1).Value2 = headers
    ws.Range("A2").Resize(1, UBound(headers) + 1).Font.Bold = True
    ws.Range("A2").Resize(1, UBound(headers) + 1).Interior.Color = RGB(184, 204, 228)

    Dim keys As Object: Set keys = CreateObject("Scripting.Dictionary"): keys.CompareMode = vbTextCompare
    Dim k As Variant
    If Not dicBase Is Nothing Then For Each k In dicBase.keys: keys(CStr(k)) = True: Next k
    If Not dicEjec Is Nothing Then For Each k In dicEjec.keys: keys(CStr(k)) = True: Next k
    If Not dicComp Is Nothing Then For Each k In dicComp.keys: keys(CStr(k)) = True: Next k
    If keys.count = 0 Then Exit Sub

    Dim arrKeys As Variant, i As Long, rowOut As Long
    arrKeys = keys.keys
    QuickSort arrKeys
    rowOut = 3
    For i = LBound(arrKeys) To UBound(arrKeys)
        k = CStr(arrKeys(i))
        Dim baseVals As Variant, ejecVals As Variant
        Dim prog As String, dprog As String, rubro As String, drubro As String
        Dim asig As Double, afec As Double, ejecCons As Double, compCons As Double
        Dim acum As Double, comp As Double, compNoLiq As Double, saldo As Double, pEj As Double
        Dim m As Long

        ' Reiniciar SIEMPRE por fila para evitar arrastre de la iteracin anterior
        prog = "": dprog = "": rubro = "": drubro = ""
        asig = 0#: afec = 0#: ejecCons = 0#: compCons = 0#
        acum = 0#: comp = 0#: compNoLiq = 0#: saldo = 0#: pEj = 0#
        baseVals = Empty
        ejecVals = Empty

        If Not dicBase Is Nothing Then If dicBase.Exists(k) Then baseVals = dicBase(k)
        If Not IsEmpty(baseVals) Then
            prog = CStr(baseVals(0)): dprog = CStr(baseVals(1)): rubro = CStr(baseVals(2)): drubro = CStr(baseVals(3))
            asig = CDbl(baseVals(4)): afec = CDbl(baseVals(5)): ejecCons = CDbl(baseVals(6)): compCons = CDbl(baseVals(7))
        Else
            prog = Split(k, "|")(0): rubro = Split(k, "|")(1)
        End If
        ws.Cells(rowOut, 1).Value2 = prog
        ws.Cells(rowOut, 2).Value2 = dprog
        ws.Cells(rowOut, 3).Value2 = rubro
        ws.Cells(rowOut, 4).Value2 = drubro
        ws.Cells(rowOut, 5).Value2 = asig
        For m = 0 To 11
            ws.Cells(rowOut, 6 + m).Value2 = 0#
        Next m
        If Not dicEjec Is Nothing Then
            If dicEjec.Exists(k) Then
                ejecVals = dicEjec(k)
                For m = 0 To 11
                    ws.Cells(rowOut, 6 + m).Value2 = CDbl(ejecVals(m))
                Next m
                acum = CDbl(ejecVals(12))
            End If
        End If
        ws.Cells(rowOut, 18).Value2 = acum
        ws.Cells(rowOut, 19).Value2 = ejecCons
        ws.Cells(rowOut, 20).Value2 = acum - ejecCons
        ws.Cells(rowOut, 21).Value2 = afec
        If Not dicComp Is Nothing Then If dicComp.Exists(k) Then comp = NzD(dicComp(k))
        ws.Cells(rowOut, 22).Value2 = comp
        ws.Cells(rowOut, 23).Value2 = compCons
        ws.Cells(rowOut, 24).Value2 = comp - compCons
        compNoLiq = comp - acum
        saldo = asig - comp
        If asig <> 0 Then pEj = acum / asig
        ws.Cells(rowOut, 25).Value2 = compNoLiq
        ws.Cells(rowOut, 26).Value2 = saldo
        ws.Cells(rowOut, 27).Value2 = pEj
        rowOut = rowOut + 1
    Next i

    Dim lastRow As Long, filaTot As Long
    lastRow = rowOut - 1
    filaTot = AgregarFilaTotalesControlProgramaRubro( _
                ws:=ws, _
                filaHeader:=2, _
                filaInicioDatos:=3, _
                filaFinDatos:=lastRow, _
                colEtiqueta:=1, _
                encabezadosTotales:=Array("Asignado", "Ene", "Feb", "Mar", "Abr", "May", "Jun", "Jul", "Ago", "Set", "Oct", "Nov", "Dic", "Acumulado", "Ejecutado consulta", "Dif. ejecutado", "Afectado", "Comprometido", "Comprometido consulta", "Dif. comprometido", "Comp. no liq.", "Saldo"))

    If lastRow >= 3 Then
        ws.Range(ws.Cells(3, 5), ws.Cells(lastRow, 26)).NumberFormat = "#,##0"
        ws.Range(ws.Cells(3, 27), ws.Cells(lastRow, 27)).NumberFormat = "0.00%"
    End If
    If filaTot > 0 Then
        ws.Cells(filaTot, 27).formulaR1C1 = "=IFERROR(RC[-9]/RC[-22],0)"
        ws.Cells(filaTot, 27).NumberFormat = "0.00%"
        AgregarCuadroPorcentajesControlProgramaRubro ws, 3, lastRow, filaTot, 27, fechaRep, "Ejec. lineal", "Ejec. real"
    End If

    Dim lastVisual As Long
    lastVisual = IIf(filaTot > 0, filaTot, Application.Max(2, lastRow))
    ws.Range(ws.Cells(2, 1), ws.Cells(lastVisual, 27)).Borders.Weight = xlThin
    ws.Columns("A:AA").AutoFit
End Sub

Private Function CargarBaseIngresosProgramaRubro() As Object
    Dim dict As Object: Set dict = CreateObject("Scripting.Dictionary")
    dict.CompareMode = vbTextCompare

    Dim pathAsig As String: pathAsig = UltimoExcelPorCreacion(PathAsignadosRecursos())
    If Len(pathAsig) = 0 Then Set CargarBaseIngresosProgramaRubro = dict: Exit Function

    Dim wb As Workbook, ws As Worksheet, rng As Range, h As Object
    Set wb = AbrirLigero(pathAsig, True): Set ws = wb.Sheets(1)
    Set rng = RangoDatosTight(ws, 1, 1): If rng Is Nothing Then GoTo FIN
    Set h = HeaderMapCached(ws, 1)

    Dim cPG As Long, cRAux As Long, cDescProg As Long, cDescAux As Long, cAsig As Long, cRecCons As Long
    cPG = FirstHdr(h, Array("PG", "PG Cdigo numrico", "PG CODIGO NUMERICO"))
    cRAux = FirstHdr(h, Array("R. Aux", "R.Aux", "R.AUX", "R. Aux Código numérico", "R. Aux Codigo numerico", "RUBRO AUXILIAR", "RUBRO AUX CODIGO NUMERICO"))
    cDescProg = FirstHdr(h, AliasesDescripcionPG())
    cDescAux = FirstHdr(h, Array( _
        "Descripción R.Aux.", "Descripcion R.Aux.", "Descripcin R.Aux.", _
        "Descripción Rubro Auxiliar", "Descripcion Rubro Auxiliar", "Descripcin Rubro Auxiliar"))
    cAsig = FirstHdr(h, Array("Asignado", "Suma de Asignado", "Asignado Moneda Nacional"))
    cRecCons = FirstHdr(h, Array("Recaudado", "Suma de Recaudado"))
    If cPG * cRAux = 0 Then GoTo FIN
    Integridad_MarcarFuente "AsignadosRecursos"

    Dim aPG, aAux, aDP, aDA, aAs, aRc, n As Long, i As Long, key As String, vals As Variant
    aPG = rng.Columns(cPG - rng.Column + 1).Value2
    aAux = rng.Columns(cRAux - rng.Column + 1).Value2
    If cDescProg > 0 Then aDP = rng.Columns(cDescProg - rng.Column + 1).Value2
    If cDescAux > 0 Then aDA = rng.Columns(cDescAux - rng.Column + 1).Value2
    If cAsig > 0 Then aAs = rng.Columns(cAsig - rng.Column + 1).Value2
    If cRecCons > 0 Then aRc = rng.Columns(cRecCons - rng.Column + 1).Value2
    n = rng.Rows.count

    Dim sourceMapped As Boolean, asigOk As Boolean, recOk As Boolean
    For i = 2 To n
        key = NormalizarProgAuxKey(SafeArrVal(aPG, i, 1), SafeArrVal(aAux, i, 1))
        sourceMapped = (Len(key) > 0)
        asigOk = False: recOk = False
        If cAsig > 0 Then
            asigOk = Integridad_RegistrarFuenteSegura( _
                "Ingresos", "AsignadosRecursos", "Asignado", SafeArrVal(aAs, i, 1), _
                sourceMapped, IIf(sourceMapped, key, "CLAVE_VACIA"), _
                "Control Ingresos/Asignados fila " & CStr(rng.row + i - 1))
        End If
        If cRecCons > 0 Then
            recOk = Integridad_RegistrarFuenteSegura( _
                "Ingresos", "AsignadosRecursos", "Recaudado consulta", SafeArrVal(aRc, i, 1), _
                sourceMapped, IIf(sourceMapped, key, "CLAVE_VACIA"), _
                "Control Ingresos/Asignados fila " & CStr(rng.row + i - 1))
        End If
        If Not sourceMapped Then GoTo NextRow
        If Not dict.Exists(key) Then dict.Add key, Array(Trim$(SafeStr(SafeArrVal(aPG, i, 1))), "", NormalizarCodigo6(SafeArrVal(aAux, i, 1)), "", 0#, 0#)
        vals = dict(key)
        If cDescProg > 0 And Len(Trim$(SafeArrStr(aDP, i, 1))) > 0 Then vals(1) = SafeArrStr(aDP, i, 1)
        If cDescAux > 0 And Len(Trim$(SafeArrStr(aDA, i, 1))) > 0 Then vals(3) = SafeArrStr(aDA, i, 1)
        If cAsig > 0 And asigOk Then vals(4) = CDbl(vals(4)) + CDblFast(SafeArrVal(aAs, i, 1))
        If cRecCons > 0 And recOk Then vals(5) = CDbl(vals(5)) + CDblFast(SafeArrVal(aRc, i, 1))
        dict(key) = vals
NextRow:
    Next i
FIN:
    If Not wb Is Nothing Then wb.Close False
    Set CargarBaseIngresosProgramaRubro = dict
End Function

Private Function CargarRecaudacionesIngresosProgramaRubro() As Object
    Dim dict As Object: Set dict = CreateObject("Scripting.Dictionary")
    dict.CompareMode = vbTextCompare
    Dim ult As String: ult = UltimoExcelPorCreacion(PathRecaudaciones())
    If Len(ult) = 0 Then Set CargarRecaudacionesIngresosProgramaRubro = dict: Exit Function

    Dim wb As Workbook, ws As Worksheet, rng As Range, h As Object
    Set wb = AbrirLigero(ult, True): Set ws = wb.Sheets(1)
    Set rng = RangoDatosTight(ws, 1, 1): If rng Is Nothing Then GoTo FIN
    Set h = HeaderMapCached(ws, 1)

    Dim cPG As Long, cRAux As Long, cF As Long, cI As Long, cE As Long
    cPG = FirstHdr(h, Array("PG Cdigo numrico", "PG CODIGO NUMERICO", "PG"))
    cRAux = FirstHdr(h, Array("R. Aux Código numérico", "R. Aux Codigo numerico", "R. Aux", "R.Aux", "R.AUX", "RUBRO AUXILIAR", "RUBRO AUX CODIGO NUMERICO"))
    cF = FirstHdr(h, Array("Fecha valor", "FECHA VALOR", "FECHA"))
    cI = FirstHdr(h, Array("Importe moneda nacional", "IMPORTE MONEDA NACIONAL", "IMPORTE", "MONTO"))
    cE = FirstHdr(h, Array("Estado", "ESTADO"))
    If cPG * cRAux * cF * cI = 0 Then GoTo FIN
    Integridad_MarcarFuente "Recaudaciones"

    Dim aPG, aAux, aF, aI, aE, n As Long, i As Long, key As String, mm As Long, vals As Variant
    aPG = rng.Columns(cPG - rng.Column + 1).Value2
    aAux = rng.Columns(cRAux - rng.Column + 1).Value2
    aF = rng.Columns(cF - rng.Column + 1).Value2
    aI = rng.Columns(cI - rng.Column + 1).Value2
    If cE > 0 Then aE = rng.Columns(cE - rng.Column + 1).Value2
    n = rng.Rows.count
    Dim importe As Double, sourceMapped As Boolean
    For i = 2 To n
        If cE > 0 Then If gProcesarInactivas <> vbYes And SafeArrStr(aE, i, 1) <> ITEM_ACTIVA Then GoTo NextRow
        mm = TryGetMonth(SafeArrVal(aF, i, 1))
        If mm < 1 Or mm > 12 Then
            Integridad_RegistrarProblema "Control Ingresos/Recaudaciones fila " & _
                CStr(rng.row + i - 1) & ": fecha o mes invalido [" & _
                SafeShow(SafeArrVal(aF, i, 1)) & "]"
            GoTo NextRow
        End If
        key = NormalizarProgAuxKey(SafeArrVal(aPG, i, 1), SafeArrVal(aAux, i, 1))
        sourceMapped = (Len(key) > 0)
        If Not Integridad_RegistrarFuenteSegura( _
            "Ingresos", "Recaudaciones", Integridad_MesHeader(mm), SafeArrVal(aI, i, 1), _
            sourceMapped, IIf(sourceMapped, key, "CLAVE_VACIA"), _
            "Control Ingresos/Recaudaciones fila " & CStr(rng.row + i - 1)) Then
            GoTo NextRow
        End If
        If Not sourceMapped Then GoTo NextRow
        If Not dict.Exists(key) Then dict.Add key, Array(0#, 0#, 0#, 0#, 0#, 0#, 0#, 0#, 0#, 0#, 0#, 0#, 0#)
        vals = dict(key)
        importe = CDblFast(SafeArrVal(aI, i, 1))
        vals(mm - 1) = CDbl(vals(mm - 1)) + importe
        vals(12) = CDbl(vals(12)) + importe
        dict(key) = vals
NextRow:
    Next i
FIN:
    If Not wb Is Nothing Then wb.Close False
    Set CargarRecaudacionesIngresosProgramaRubro = dict
End Function

Private Sub EscribirControlProgramaRubro_Ingresos(ByVal ws As Worksheet, ByVal dicBase As Object, ByVal dicRec As Object, ByVal fechaRep As Date)
    Dim headers As Variant
    headers = Array("Programa", "Descripción Programa", "Rubro Auxiliar", "Descripción Rubro Auxiliar", "Asignado", _
                    "Ene", "Feb", "Mar", "Abr", "May", "Jun", "Jul", "Ago", "Set", "Oct", "Nov", "Dic", _
                    "Acumulado", "Recaudado consulta", "Dif. recaudado", "Saldo", "% Recaudado")
    ws.Cells.Clear
    ws.Range("A1:B1").Merge
    ws.Range("A1").Value2 = "Fecha de reporte: " & Format(fechaRep, "dd/mm/yyyy")
    ws.Range("A2").Resize(1, UBound(headers) + 1).Value2 = headers
    ws.Range("A2").Resize(1, UBound(headers) + 1).Font.Bold = True
    ws.Range("A2").Resize(1, UBound(headers) + 1).Interior.Color = RGB(184, 204, 228)

    Dim keys As Object: Set keys = CreateObject("Scripting.Dictionary"): keys.CompareMode = vbTextCompare
    Dim k As Variant
    If Not dicBase Is Nothing Then For Each k In dicBase.keys: keys(CStr(k)) = True: Next k
    If Not dicRec Is Nothing Then For Each k In dicRec.keys: keys(CStr(k)) = True: Next k
    If keys.count = 0 Then Exit Sub

    Dim arrKeys As Variant, i As Long, rowOut As Long
    arrKeys = keys.keys
    QuickSort arrKeys
    rowOut = 3
    For i = LBound(arrKeys) To UBound(arrKeys)
        k = CStr(arrKeys(i))
        Dim baseVals As Variant, recVals As Variant
        Dim prog As String, dprog As String, rubro As String, drubro As String
        Dim asig As Double, recCons As Double, acum As Double, saldo As Double, pRec As Double
        Dim m As Long

        ' Reiniciar SIEMPRE por fila para evitar arrastre de la iteracin anterior
        prog = "": dprog = "": rubro = "": drubro = ""
        asig = 0#: recCons = 0#: acum = 0#: saldo = 0#: pRec = 0#
        baseVals = Empty
        recVals = Empty

        If Not dicBase Is Nothing Then If dicBase.Exists(k) Then baseVals = dicBase(k)
        If Not IsEmpty(baseVals) Then
            prog = CStr(baseVals(0)): dprog = CStr(baseVals(1)): rubro = CStr(baseVals(2)): drubro = CStr(baseVals(3))
            asig = CDbl(baseVals(4)): recCons = CDbl(baseVals(5))
        Else
            prog = Split(k, "|")(0): rubro = Split(k, "|")(1)
        End If
        ws.Cells(rowOut, 1).Value2 = prog
        ws.Cells(rowOut, 2).Value2 = dprog
        ws.Cells(rowOut, 3).Value2 = rubro
        ws.Cells(rowOut, 4).Value2 = drubro
        ws.Cells(rowOut, 5).Value2 = asig
        For m = 0 To 11
            ws.Cells(rowOut, 6 + m).Value2 = 0#
        Next m

        If Not dicRec Is Nothing Then
            If dicRec.Exists(k) Then
                recVals = dicRec(k)
                For m = 0 To 11
                    ws.Cells(rowOut, 6 + m).Value2 = CDbl(recVals(m))
                Next m
                acum = CDbl(recVals(12))
            End If
        End If
        ws.Cells(rowOut, 18).Value2 = acum
        ws.Cells(rowOut, 19).Value2 = recCons
        ws.Cells(rowOut, 20).Value2 = acum - recCons
        saldo = asig - acum
        If asig <> 0 Then pRec = acum / asig
        ws.Cells(rowOut, 21).Value2 = saldo
        ws.Cells(rowOut, 22).Value2 = pRec
        rowOut = rowOut + 1
    Next i

    Dim lastRow As Long, filaTot As Long
    lastRow = rowOut - 1
    filaTot = AgregarFilaTotalesControlProgramaRubro( _
                ws:=ws, _
                filaHeader:=2, _
                filaInicioDatos:=3, _
                filaFinDatos:=lastRow, _
                colEtiqueta:=1, _
                encabezadosTotales:=Array("Asignado", "Ene", "Feb", "Mar", "Abr", "May", "Jun", "Jul", "Ago", "Set", "Oct", "Nov", "Dic", "Acumulado", "Recaudado consulta", "Dif. recaudado", "Saldo"))

    If lastRow >= 3 Then
        ws.Range(ws.Cells(3, 5), ws.Cells(lastRow, 21)).NumberFormat = "#,##0"
        ws.Range(ws.Cells(3, 22), ws.Cells(lastRow, 22)).NumberFormat = "0.00%"
    End If
    If filaTot > 0 Then
        ws.Cells(filaTot, 22).formulaR1C1 = "=IFERROR(RC[-4]/RC[-17],0)"
        ws.Cells(filaTot, 22).NumberFormat = "0.00%"
        AgregarCuadroPorcentajesControlProgramaRubro ws, 3, lastRow, filaTot, 22, fechaRep, "% lineal", "% recaudado real"
    End If

    Dim lastVisual As Long
    lastVisual = IIf(filaTot > 0, filaTot, Application.Max(2, lastRow))
    ws.Range(ws.Cells(2, 1), ws.Cells(lastVisual, 22)).Borders.Weight = xlThin
    ws.Columns("A:V").AutoFit
End Sub

Private Function AgregarFilaTotalesControlProgramaRubro( _
    ByVal ws As Worksheet, _
    ByVal filaHeader As Long, _
    ByVal filaInicioDatos As Long, _
    ByVal filaFinDatos As Long, _
    ByVal colEtiqueta As Long, _
    ByVal encabezadosTotales As Variant) As Long

    If ws Is Nothing Then Exit Function
    If filaHeader < 1 Or filaInicioDatos < 1 Or filaFinDatos < filaInicioDatos Then Exit Function

    Dim h As Object
    Set h = HeaderMapCached(ws, filaHeader)

    Dim filaTot As Long
    filaTot = filaFinDatos + 1
    ws.Cells(filaTot, colEtiqueta).Value2 = "TOTAL"

    Dim i As Long, c As Long
    For i = LBound(encabezadosTotales) To UBound(encabezadosTotales)
        c = hdr(h, CStr(encabezadosTotales(i)))
        If c > 0 Then
            ws.Cells(filaTot, c).formula = "=SUM(" & _
                ws.Cells(filaInicioDatos, c).Address(False, False) & ":" & _
                ws.Cells(filaFinDatos, c).Address(False, False) & ")"
        End If
    Next i

    Dim lastCol As Long
    lastCol = ws.Cells(filaHeader, ws.Columns.count).End(xlToLeft).Column

    With ws.Range(ws.Cells(filaTot, 1), ws.Cells(filaTot, lastCol))
        .Font.Bold = True
        .Interior.Color = RGB(242, 242, 242)
        .Borders(xlEdgeTop).Weight = xlMedium
        .Borders(xlEdgeLeft).Weight = xlThin
        .Borders(xlEdgeRight).Weight = xlThin
        .Borders(xlEdgeBottom).Weight = xlThin
    End With

    If lastCol >= 5 Then ws.Range(ws.Cells(filaTot, 5), ws.Cells(filaTot, lastCol)).NumberFormat = "#,##0"

    On Error Resume Next
    ws.names("FilaTotales").Delete
    On Error GoTo 0
    ws.names.Add name:="FilaTotales", RefersTo:=ws.Cells(filaTot, 1)

    AgregarFilaTotalesControlProgramaRubro = filaTot
End Function

Private Sub AgregarCuadroPorcentajesControlProgramaRubro( _
    ByVal ws As Worksheet, _
    ByVal filaInicioDatos As Long, _
    ByVal filaFinDatos As Long, _
    ByVal filaTotales As Long, _
    ByVal colPct As Long, _
    ByVal fechaRep As Date, _
    ByVal etiquetaLineal As String, _
    ByVal etiquetaReal As String)

    If ws Is Nothing Then Exit Sub
    If filaInicioDatos <= 0 Or filaFinDatos < filaInicioDatos Then Exit Sub
    If filaTotales <= 0 Or colPct <= 0 Then Exit Sub

    Dim anio As Long, inicioAnio As Date, inicioSiguiente As Date
    Dim diasTot As Long, diasTrans As Long, pctLineal As Double
    anio = Year(fechaRep)
    inicioAnio = DateSerial(anio, 1, 1)
    inicioSiguiente = DateSerial(anio + 1, 1, 1)
    diasTot = inicioSiguiente - inicioAnio
    diasTrans = DateDiff("d", inicioAnio, fechaRep) + 1
    If diasTot <= 0 Then Exit Sub
    pctLineal = diasTrans / diasTot

    Dim r0 As Long, c0 As Long
    r0 = filaTotales + 2
    c0 = Application.Max(1, colPct - 2)

    With ws
        .Range(.Cells(r0 + 0, c0), .Cells(r0 + 0, c0 + 1)).Merge
        .Range(.Cells(r0 + 1, c0), .Cells(r0 + 1, c0 + 1)).Merge
        .Range(.Cells(r0 + 2, c0), .Cells(r0 + 2, c0 + 1)).Merge

        .Cells(r0 + 0, c0).Value2 = etiquetaLineal
        .Cells(r0 + 1, c0).Value2 = etiquetaReal
        .Cells(r0 + 2, c0).Value2 = "Diferencia"

        .Cells(r0 + 0, colPct).Value2 = pctLineal
        .Cells(r0 + 1, colPct).formula = "=" & .Cells(filaTotales, colPct).Address(False, False)
        .Cells(r0 + 2, colPct).formula = "=" & .Cells(r0 + 0, colPct).Address(False, False) & _
                                        "-" & .Cells(r0 + 1, colPct).Address(False, False)

        .Range(.Cells(r0, colPct), .Cells(r0 + 2, colPct)).NumberFormat = "0.00%"

        With .Range(.Cells(r0, c0), .Cells(r0 + 2, c0 + 2))
            .Font.name = "Calibri"
            .Font.Size = 10
            .Borders(xlEdgeLeft).Weight = xlThin
            .Borders(xlEdgeTop).Weight = xlThin
            .Borders(xlEdgeBottom).Weight = xlThin
            .Borders(xlEdgeRight).Weight = xlThin
            .Borders(xlInsideVertical).Weight = xlThin
            .Borders(xlInsideHorizontal).Weight = xlThin
        End With

        .Range(.Cells(r0, c0), .Cells(r0 + 2, c0 + 1)).Interior.Color = RGB(230, 230, 230)

        Dim rngPct As Range
        Set rngPct = .Range(.Cells(filaInicioDatos, colPct), .Cells(filaFinDatos, colPct))
        If rngPct.FormatConditions.count > 0 Then rngPct.FormatConditions.Delete
        With rngPct.FormatConditions.Add(Type:=xlExpression, _
            Formula1:="=" & rngPct.Cells(1, 1).Address(False, False) & ">" & .Cells(r0, colPct).Address(True, True))
            .Interior.Color = RGB(255, 192, 0)
            .Font.Bold = True
            .Font.Color = vbBlack
        End With
    End With
End Sub
Private Function SafeSheetName(ByVal rawName As String) As String
    Dim s As String
    s = Trim$(CStr(rawName))
    If Len(s) = 0 Then s = "Reporte"
    s = Replace(s, "[", "_")
    s = Replace(s, "]", "_")
    s = Replace(s, ":", "_")
    s = Replace(s, "*", "_")
    s = Replace(s, "?", "_")
    s = Replace(s, "/", "_")
    s = Replace(s, "\", "_")
    If Len(s) > 31 Then s = Left$(s, 31)
    SafeSheetName = s
End Function

Private Function SheetExistsInBook(ByVal wb As Workbook, ByVal sheetName As String) As Boolean
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = wb.Worksheets(sheetName)
    SheetExistsInBook = Not ws Is Nothing
    On Error GoTo 0
End Function

Private Function UniqueSheetName(ByVal wb As Workbook, ByVal desiredName As String) As String
    Dim base As String, candidate As String, i As Long
    base = SafeSheetName(desiredName)
    candidate = base
    i = 1
    Do While SheetExistsInBook(wb, candidate)
        i = i + 1
        candidate = Left$(base, 31 - Len("_" & CStr(i))) & "_" & CStr(i)
    Loop
    UniqueSheetName = candidate
End Function

' ============================================================================
' CONTROL DE INTEGRIDAD Y COMPLETITUD
'   1) Cada registro elegible de una fuente queda contabilizado como mapeado
'      o sin fila de destino.
'   2) El importe mapeado debe coincidir con el detalle de la hoja.
'   3) La suma del detalle debe coincidir con la fila TOTAL.
' Los importes se acumulan como Currency y se redondean a centavos recien al
' comparar totales. No se redondea cada registro ni se compara la cantidad de
' registros crudos con las filas agregadas.
' ============================================================================

Private Sub Integridad_IniciarReporte(ByVal reportName As String)
    Set gIntegrityLedger = CreateObject("Scripting.Dictionary")
    gIntegrityLedger.CompareMode = vbTextCompare
    Set gIntegrityIssues = New Collection
    Set gIntegritySourcesSeen = CreateObject("Scripting.Dictionary")
    gIntegritySourcesSeen.CompareMode = vbTextCompare
    gIntegrityReportName = Trim$(reportName)
    gLastIntegrityStatus = "PENDIENTE"
    gLastIntegrityMessage = ""
    gLastIntegrityMaxDiff = 0@
End Sub

Private Function Integridad_Importe(ByVal value As Variant) As Currency
    If IsError(value) Or IsNull(value) Or IsEmpty(value) Or Not IsNumeric(value) Then
        Err.Raise INTEGRITY_ERROR_NUMBER, "Integridad_Importe", _
                  "Importe no numerico en un control de integridad."
    End If
    ' Currency conserva cuatro decimales. El redondeo a centavos se hace sobre
    ' el total agregado, nunca registro a registro (evita diferencias espurias).
    Integridad_Importe = CCur(CDbl(value))
End Function

Private Function Integridad_RedondearCentavos(ByVal value As Currency) As Currency
    Dim scaled As Currency
    scaled = value * 100@
    If scaled >= 0@ Then
        Integridad_RedondearCentavos = CCur(Fix(scaled + 0.5@) / 100@)
    Else
        Integridad_RedondearCentavos = CCur(-Fix(-scaled + 0.5@) / 100@)
    End If
End Function

Private Function Integridad_DiferenciaCentavos(ByVal leftValue As Currency, _
                                                ByVal rightValue As Currency) As Currency
    Integridad_DiferenciaCentavos = _
        Integridad_RedondearCentavos(leftValue) - Integridad_RedondearCentavos(rightValue)
End Function

Private Function Integridad_ImporteFuenteValido(ByVal value As Variant) As Boolean
    Integridad_ImporteFuenteValido = Not IsError(value) And Not IsNull(value) And _
                                     Not IsEmpty(value) And IsNumeric(value)
End Function

Private Sub Integridad_MarcarFuente(ByVal sourceName As String)
    If gIntegritySourcesSeen Is Nothing Then
        Err.Raise INTEGRITY_ERROR_NUMBER, "Integridad_MarcarFuente", _
                  "No se inicio el control del reporte antes de leer " & sourceName & "."
    End If
    gIntegritySourcesSeen(Integridad_Token(sourceName)) = True
End Sub

Private Function Integridad_RegistrarFuenteSegura( _
    ByVal sheetName As String, _
    ByVal sourceName As String, _
    ByVal metricName As String, _
    ByVal amount As Variant, _
    ByVal mapped As Boolean, _
    ByVal sourceKey As String, _
    ByVal context As String) As Boolean

    Integridad_MarcarFuente sourceName
    If Not Integridad_ImporteFuenteValido(amount) Then
        Dim rawAmount As String
        If IsError(amount) Then
            rawAmount = "#ERROR"
        ElseIf IsNull(amount) Then
            rawAmount = "NULL"
        ElseIf IsEmpty(amount) Then
            rawAmount = "VACIO"
        Else
            rawAmount = Left$(CStr(amount), 120)
        End If
        Integridad_RegistrarProblema context & ": importe invalido [" & _
                                     rawAmount & "]"
        Exit Function
    End If
    Integridad_RegistrarFuente sheetName, sourceName, metricName, amount, mapped, sourceKey
    Integridad_RegistrarFuenteSegura = True
End Function

Private Function Integridad_Abs(ByVal value As Currency) As Currency
    If value < 0@ Then
        Integridad_Abs = -value
    Else
        Integridad_Abs = value
    End If
End Function

Private Sub Integridad_RegistrarFuente( _
    ByVal sheetName As String, _
    ByVal sourceName As String, _
    ByVal metricName As String, _
    ByVal amount As Variant, _
    ByVal mapped As Boolean, _
    Optional ByVal sourceKey As String = "")

    If gIntegrityLedger Is Nothing Or Len(Trim$(gIntegrityReportName)) = 0 Then
        Err.Raise INTEGRITY_ERROR_NUMBER, "Integridad_RegistrarFuente", _
                  "Se intento registrar una fuente sin iniciar el reporte."
    End If
    Integridad_MarcarFuente sourceName

    Dim sep As String, ledgerKey As String
    Dim item As Variant, importe As Currency
    sep = ChrW(30)
    ledgerKey = LCase$(Trim$(sheetName)) & sep & _
                LCase$(Trim$(sourceName)) & sep & _
                LCase$(Trim$(metricName))
    importe = Integridad_Importe(amount)

    If gIntegrityLedger.Exists(ledgerKey) Then
        item = gIntegrityLedger(ledgerKey)
    Else
        ' Hoja, fuente, metrica, elegibles, mapeados, sin mapa,
        ' importe elegible, importe mapeado, importe sin mapa, muestra.
        item = Array(Trim$(sheetName), Trim$(sourceName), Trim$(metricName), _
                     0&, 0&, 0&, CCur(0), CCur(0), CCur(0), "")
    End If

    item(3) = CLng(item(3)) + 1
    item(6) = CCur(item(6)) + importe
    If mapped Then
        item(4) = CLng(item(4)) + 1
        item(7) = CCur(item(7)) + importe
    Else
        item(5) = CLng(item(5)) + 1
        item(8) = CCur(item(8)) + importe
        If Len(CStr(item(9))) < 500 And Len(Trim$(sourceKey)) > 0 Then
            If Len(CStr(item(9))) > 0 Then item(9) = CStr(item(9)) & " | "
            item(9) = CStr(item(9)) & Left$(Trim$(sourceKey), 150)
        End If
    End If
    gIntegrityLedger(ledgerKey) = item
End Sub

Private Sub Integridad_RegistrarProblema(ByVal detail As String)
    If gIntegrityIssues Is Nothing Then Set gIntegrityIssues = New Collection
    gIntegrityIssues.Add Left$(Trim$(detail), 1000)
End Sub

Private Function Integridad_MesHeader(ByVal monthNumber As Long) As String
    Select Case monthNumber
        Case 1: Integridad_MesHeader = "Ene"
        Case 2: Integridad_MesHeader = "Feb"
        Case 3: Integridad_MesHeader = "Mar"
        Case 4: Integridad_MesHeader = "Abr"
        Case 5: Integridad_MesHeader = "May"
        Case 6: Integridad_MesHeader = "Jun"
        Case 7: Integridad_MesHeader = "Jul"
        Case 8: Integridad_MesHeader = "Ago"
        Case 9: Integridad_MesHeader = "Set"
        Case 10: Integridad_MesHeader = "Oct"
        Case 11: Integridad_MesHeader = "Nov"
        Case 12: Integridad_MesHeader = "Dic"
    End Select
End Function

Private Function Integridad_Token(ByVal value As Variant) As String
    If IsError(value) Or IsNull(value) Or IsEmpty(value) Then Exit Function
    Dim s As String
    s = LCase$(Trim$(CStr(value)))
    s = Replace$(s, ChrW(225), "a")
    s = Replace$(s, ChrW(233), "e")
    s = Replace$(s, ChrW(237), "i")
    s = Replace$(s, ChrW(243), "o")
    s = Replace$(s, ChrW(250), "u")
    s = Replace$(s, ChrW(252), "u")
    s = Replace$(s, ChrW(241), "n")
    s = Replace$(s, ".", "")
    s = Replace$(s, "_", " ")
    s = Replace$(s, "-", " ")
    Do While InStr(1, s, "  ", vbBinaryCompare) > 0
        s = Replace$(s, "  ", " ")
    Loop
    Integridad_Token = Trim$(s)
End Function

Private Function Integridad_FuentesEsperadas(ByVal reportName As String) As Variant
    Select Case Integridad_Token(reportName)
        Case "recursos"
            Integridad_FuentesEsperadas = Array("AsignadosRecursos", "Recaudaciones")
        Case "control programa rubro", "control"
            Integridad_FuentesEsperadas = Array( _
                "AsignadosGastos", "Ejecuciones", "Compromisos", _
                "AsignadosRecursos", "Recaudaciones")
        Case "cajas chicas", "loc sueldos", "destajos", "viaticos"
            Integridad_FuentesEsperadas = Array( _
                "AsignadosGastos", "Cupos", "Ejecuciones", "Compromisos")
        Case "gastos estrategicos", "gastos operativos", "inversiones", _
             "transferencias", "sueldos"
            Integridad_FuentesEsperadas = Array("AsignadosGastos", "Ejecuciones", "Compromisos")
    End Select
End Function

Private Function Integridad_MetricasEsperadas(ByVal reportName As String, _
                                               ByVal sourceName As String) As Variant
    Dim reportToken As String, sourceToken As String
    reportToken = Integridad_Token(reportName)
    sourceToken = Integridad_Token(sourceName)

    Select Case sourceToken
        Case "ejecuciones", "recaudaciones"
            Integridad_MetricasEsperadas = Array(INTEGRITY_METRIC_ANY_MONTH)
        Case "compromisos"
            Integridad_MetricasEsperadas = Array("Comprometido")
        Case "cupos"
            Integridad_MetricasEsperadas = Array("Cupo")
        Case "asignadosrecursos"
            If reportToken = "control programa rubro" Or reportToken = "control" Then
                Integridad_MetricasEsperadas = Array("Asignado", "Recaudado consulta")
            Else
                Integridad_MetricasEsperadas = Array("Asignado")
            End If
        Case "asignadosgastos"
            Select Case reportToken
                Case "control programa rubro", "control"
                    Integridad_MetricasEsperadas = Array( _
                        "Asignado", "Afectado", "Ejecutado consulta", _
                        "Comprometido consulta")
                Case "sueldos"
                    Integridad_MetricasEsperadas = Array( _
                        "Asignado", "Afectado", "Credito disponible")
                Case "cajas chicas", "loc sueldos", "destajos", "viaticos", _
                     "gastos estrategicos", "gastos operativos", "inversiones", _
                     "transferencias"
                    Integridad_MetricasEsperadas = Array("Asignado", "Afectado")
            End Select
    End Select
End Function

Private Function Integridad_PoliticaEstado() As String
    If gProcesarInactivas = vbYes Then
        Integridad_PoliticaEstado = "ACTIVAS + INACTIVAS"
    Else
        Integridad_PoliticaEstado = "SOLO ACTIVAS"
    End If
End Function

Private Function Integridad_BuscarColumna(ByVal ws As Worksheet, _
                                           ByVal headerRow As Long, _
                                           ByVal metricName As String) As Long
    If ws Is Nothing Or headerRow < 1 Then Exit Function
    Dim wanted As String, current As String, lastCol As Long, c As Long
    wanted = Integridad_Token(metricName)
    lastCol = ws.Cells(headerRow, ws.Columns.count).End(xlToLeft).Column
    For c = 1 To lastCol
        current = Integridad_Token(ws.Cells(headerRow, c).Value2)
        If current = wanted Then
            Integridad_BuscarColumna = c
            Exit Function
        End If
    Next c

    ' Alias usados por los distintos reportes.
    For c = 1 To lastCol
        current = Integridad_Token(ws.Cells(headerRow, c).Value2)
        Select Case wanted
            Case "acumulado"
                If current = "ejec acum" Or current = "ejecutado acumulado" Then Integridad_BuscarColumna = c
            Case "comp no liq"
                If current = "comp no liq" Or current = "acumulado comprometido" Then Integridad_BuscarColumna = c
            Case "credito disponible"
                If current = "cred disp" Or current = "crdito disponible" Then _
                    Integridad_BuscarColumna = c
            Case "recaudado"
                If current = "recaudado consulta" Then Integridad_BuscarColumna = c
        End Select
        If Integridad_BuscarColumna > 0 Then Exit Function
    Next c
End Function

Private Function Integridad_FilaTotal(ByVal ws As Worksheet) As Long
    If ws Is Nothing Then Exit Function
    Dim nm As name
    On Error Resume Next
    Set nm = ws.names("FilaTotales")
    If nm Is Nothing Then Set nm = ws.names("FilaTotalesCupos")
    If Not nm Is Nothing Then Integridad_FilaTotal = nm.RefersToRange.row
    On Error GoTo 0
    If Integridad_FilaTotal > 0 Then Exit Function

    Dim usedLastRow As Long, usedLastCol As Long, r As Long, c As Long
    On Error Resume Next
    usedLastRow = ws.UsedRange.row + ws.UsedRange.Rows.count - 1
    usedLastCol = ws.UsedRange.Column + ws.UsedRange.Columns.count - 1
    On Error GoTo 0
    If usedLastCol > 12 Then usedLastCol = 12
    For r = 3 To usedLastRow
        For c = 1 To usedLastCol
            If Integridad_Token(ws.Cells(r, c).Value2) = "total" Then
                Integridad_FilaTotal = r
                Exit Function
            End If
        Next c
    Next r
End Function

Private Function Integridad_EsPorcentaje(ByVal headerText As String) As Boolean
    Dim token As String
    token = Integridad_Token(headerText)
    Integridad_EsPorcentaje = (InStr(1, token, "%", vbTextCompare) > 0 Or _
                               InStr(1, token, "porcentaje", vbTextCompare) > 0 Or _
                               InStr(1, token, "ejec lineal", vbTextCompare) > 0 Or _
                               InStr(1, token, "ejec real", vbTextCompare) > 0)
End Function

Private Function Integridad_EsColumnaAditiva(ByVal ws As Worksheet, _
                                              ByVal headerRow As Long, _
                                              ByVal totalRow As Long, _
                                              ByVal col As Long) As Boolean
    If ws Is Nothing Or col < 1 Or totalRow <= headerRow Then Exit Function
    Dim headerText As String, token As String, formulaText As String
    headerText = CStr(ws.Cells(headerRow, col).Value2)
    token = Integridad_Token(headerText)
    If Len(token) = 0 Or Integridad_EsPorcentaje(headerText) Then Exit Function

    If ws.Cells(totalRow, col).HasFormula Then
        formulaText = UCase$(ws.Cells(totalRow, col).formula)
        If InStr(1, formulaText, "SUM(", vbTextCompare) > 0 Then
            Integridad_EsColumnaAditiva = True
            Exit Function
        End If
    End If

    Select Case token
        Case "asignado", "asignado consulta", "cupo", "afectado", _
             "ene", "feb", "mar", "abr", "may", "jun", "jul", "ago", "set", "sep", "oct", "nov", "dic", _
             "acumulado", "ejec acum", "ejecutado", "ejecutado consulta", _
             "comprometido", "comprometido consulta", "comp no liq", _
             "credito disponible", "cred disp", "saldo", "recaudado", "recaudado consulta", _
             "dif ejecutado", "dif comprometido", "dif recaudado", _
             "resta estimada", "saldo proyectado"
            Integridad_EsColumnaAditiva = True
    End Select
End Function

Private Function Integridad_SumarColumna(ByVal ws As Worksheet, _
                                          ByVal firstRow As Long, _
                                          ByVal lastRow As Long, _
                                          ByVal col As Long, _
                                          ByRef valid As Boolean, _
                                          ByRef nonEmptyCount As Long) As Currency
    valid = True
    If ws Is Nothing Or col < 1 Or lastRow < firstRow Then Exit Function

    Dim values As Variant, singleValue() As Variant
    Dim i As Long, value As Variant, total As Currency
    values = ws.Range(ws.Cells(firstRow, col), ws.Cells(lastRow, col)).Value2
    If lastRow = firstRow Then
        ReDim singleValue(1 To 1, 1 To 1)
        singleValue(1, 1) = values
        values = singleValue
    End If

    For i = 1 To UBound(values, 1)
        value = values(i, 1)
        If IsError(value) Then
            valid = False
        ElseIf IsEmpty(value) Or IsNull(value) Or Len(Trim$(CStr(value))) = 0 Then
            ' Celda vacia: equivale a cero, pero no cuenta como importe informado.
        ElseIf VarType(value) = vbString Or Not IsNumeric(value) Then
            valid = False
        Else
            nonEmptyCount = nonEmptyCount + 1
            total = total + Integridad_Importe(value)
        End If
    Next i
    Integridad_SumarColumna = total
End Function

Private Function Integridad_ValorMonetario(ByVal cell As Range, _
                                            ByRef valid As Boolean) As Currency
    valid = False
    If cell Is Nothing Then Exit Function
    If IsError(cell.Value2) Or IsNull(cell.Value2) Or IsEmpty(cell.Value2) Then Exit Function
    If VarType(cell.Value2) = vbString Or Not IsNumeric(cell.Value2) Then Exit Function
    Integridad_ValorMonetario = Integridad_Importe(cell.Value2)
    valid = True
End Function

Private Function Integridad_SumarMetrica(ByVal ws As Worksheet, _
                                          ByVal metricName As String, _
                                          ByVal totalRow As Long, _
                                          ByRef detailTotal As Currency, _
                                          ByRef declaredTotal As Currency, _
                                          ByRef observation As String) As Boolean
    Const HEADER_ROW As Long = 2
    Const FIRST_DATA_ROW As Long = 3
    Dim col As Long, validDetail As Boolean, validTotal As Boolean, n As Long
    col = Integridad_BuscarColumna(ws, HEADER_ROW, metricName)
    If col > 0 Then
        detailTotal = Integridad_SumarColumna(ws, FIRST_DATA_ROW, totalRow - 1, col, validDetail, n)
        declaredTotal = Integridad_ValorMonetario(ws.Cells(totalRow, col), validTotal)
        observation = "Columna " & ws.Cells(HEADER_ROW, col).Address(False, False) & _
                      " | celdas con importe=" & CStr(n)
        Integridad_SumarMetrica = (validDetail And validTotal)
        Exit Function
    End If

    ' Preferir siempre la columna tecnica/directa Comprometido. Solo cuatro
    ' reportes historicos no la conservan; en ellos el signo de Comp. no liq.
    ' no es uniforme, por lo que la identidad se resuelve de forma explicita.
    If Integridad_Token(metricName) = "comprometido" Then
        Dim colAcum As Long, colNoLiq As Long
        Dim sumAcum As Currency, sumNoLiq As Currency
        Dim totalAcum As Currency, totalNoLiq As Currency
        Dim ok1 As Boolean, ok2 As Boolean, ok3 As Boolean, ok4 As Boolean
        Dim n1 As Long, n2 As Long
        colAcum = Integridad_BuscarColumna(ws, HEADER_ROW, "Acumulado")
        colNoLiq = Integridad_BuscarColumna(ws, HEADER_ROW, "Comp no liq")
        If colAcum > 0 And colNoLiq > 0 Then
            sumAcum = Integridad_SumarColumna(ws, FIRST_DATA_ROW, totalRow - 1, colAcum, ok1, n1)
            sumNoLiq = Integridad_SumarColumna(ws, FIRST_DATA_ROW, totalRow - 1, colNoLiq, ok2, n2)
            totalAcum = Integridad_ValorMonetario(ws.Cells(totalRow, colAcum), ok3)
            totalNoLiq = Integridad_ValorMonetario(ws.Cells(totalRow, colNoLiq), ok4)
            Dim sheetToken As String, signNoLiq As Long
            sheetToken = Integridad_Token(ws.name)
            Select Case sheetToken
                Case "cajaschicas", "cajas chicas", "cajaschicasreporte", _
                     "locsueldos", "loc sueldos"
                    signNoLiq = -1 ' Comp. no liq. = Acumulado - Comprometido
                Case "gastosestrategicos", "gastos estrategicos", "destajos", "viaticos"
                    signNoLiq = 1  ' Comp. no liq. = Comprometido - Acumulado
            End Select
            If signNoLiq <> 0 Then
                detailTotal = sumAcum + CCur(signNoLiq) * sumNoLiq
                declaredTotal = totalAcum + CCur(signNoLiq) * totalNoLiq
                observation = "Comprometido derivado con signo explicito para " & ws.name
                Integridad_SumarMetrica = (ok1 And ok2 And ok3 And ok4)
            Else
                observation = "Sin columna tecnica Comprometido y sin regla de signo segura."
            End If
        End If
    End If
End Function

Private Function Integridad_HojaPrimaria(ByVal wb As Workbook) As Worksheet
    If wb Is Nothing Then Exit Function
    Dim ws As Worksheet
    For Each ws In wb.Worksheets
        If StrComp(ws.name, INTEGRITY_SHEET_NAME, vbTextCompare) <> 0 Then
            If Not ShouldSkipOutputSheet(ws) Then
                Set Integridad_HojaPrimaria = ws
                Exit Function
            End If
        End If
    Next ws
End Function

Private Function Integridad_ResolverHoja(ByVal wb As Workbook, _
                                          ByVal requestedName As String) As Worksheet
    If wb Is Nothing Then Exit Function
    If StrComp(Trim$(requestedName), INTEGRITY_PRIMARY_SHEET, vbTextCompare) = 0 Then
        Set Integridad_ResolverHoja = Integridad_HojaPrimaria(wb)
        Exit Function
    End If

    On Error Resume Next
    Set Integridad_ResolverHoja = wb.Worksheets(requestedName)
    On Error GoTo 0
    If Integridad_ResolverHoja Is Nothing Then
        Dim ws As Worksheet
        For Each ws In wb.Worksheets
            If Integridad_Token(ws.name) = Integridad_Token(requestedName) Then
                Set Integridad_ResolverHoja = ws
                Exit Function
            End If
        Next ws
    End If
End Function

Private Function Integridad_RunId(ByVal reportName As String) As String
    Dim kinds As Variant, kind As Variant
    Dim sourcePath As String, fileRun As String, selectedRun As String
    Dim hasManual As Boolean

    kinds = Integridad_FuentesEsperadas(reportName)
    If IsArray(kinds) Then
        For Each kind In kinds
            If StrComp(CStr(kind), "Cupos", vbTextCompare) <> 0 Then
                sourcePath = vbNullString
                On Error Resume Next
                sourcePath = ResolveLatestSource(reportName, CStr(kind), "*.xls*", reportYear())
                On Error GoTo 0
                If Len(sourcePath) > 0 Then
                    fileRun = DownloaderRunIdFromPath(sourcePath)
                    If Len(fileRun) = 0 Then
                        hasManual = True
                    Else
                        selectedRun = fileRun
                    End If
                End If
            End If
        Next kind
    End If

    If Len(selectedRun) = 0 Then
        Integridad_RunId = "LEGACY_SIN_RUN_ID"
    ElseIf hasManual Then
        Integridad_RunId = "MIXTO (" & selectedRun & ")"
    Else
        Integridad_RunId = selectedRun
    End If
End Function

Private Function Integridad_PrepararHoja(ByVal wb As Workbook) As Worksheet
    If wb Is Nothing Then Exit Function
    Dim ws As Worksheet, prevAlerts As Boolean
    prevAlerts = Application.DisplayAlerts
    On Error Resume Next
    Set ws = wb.Worksheets(INTEGRITY_SHEET_NAME)
    If Not ws Is Nothing Then
        Application.DisplayAlerts = False
        ws.Delete
        Application.DisplayAlerts = prevAlerts
    End If
    On Error GoTo 0
    Application.DisplayAlerts = prevAlerts

    Set ws = wb.Worksheets.Add(After:=wb.Worksheets(wb.Worksheets.count))
    ws.name = INTEGRITY_SHEET_NAME
    ws.Range("A1:R1").Value2 = Array( _
        "Reporte", "Hoja", "Control", "Fuente", "Metrica", "RUN_ID", _
        "Politica Estado", "Registros elegibles", "Registros mapeados", "Sin mapa", _
        "Importe elegible", "Importe mapeado", "Suma detalle", "Fila TOTAL", _
        "Dif. fuente-detalle", "Dif. detalle-TOTAL", "Estado", "Observacion")
    With ws.Rows(1)
        .Font.Bold = True
        .Interior.Color = RGB(217, 225, 242)
    End With
    ws.Columns("K:P").NumberFormat = "#,##0.00"
    Set Integridad_PrepararHoja = ws
End Function

Private Sub Integridad_EscribirFila(ByVal wsControl As Worksheet, _
                                     ByRef outputRow As Long, _
                                     ByVal reportName As String, _
                                     ByVal sheetName As String, _
                                     ByVal controlType As String, _
                                     ByVal sourceName As String, _
                                     ByVal metricName As String, _
                                     ByVal runId As String, _
                                     ByVal eligibleRows As Long, _
                                     ByVal mappedRows As Long, _
                                     ByVal orphanRows As Long, _
                                     ByVal eligibleAmount As Currency, _
                                     ByVal mappedAmount As Currency, _
                                     ByVal detailAmount As Currency, _
                                     ByVal totalAmount As Currency, _
                                     ByVal sourceDifference As Currency, _
                                     ByVal totalDifference As Currency, _
                                     ByVal statusText As String, _
                                     ByVal observation As String)
    If wsControl Is Nothing Then Exit Sub
    With wsControl
        .Cells(outputRow, 1).Value2 = reportName
        .Cells(outputRow, 2).Value2 = sheetName
        .Cells(outputRow, 3).Value2 = controlType
        .Cells(outputRow, 4).Value2 = sourceName
        .Cells(outputRow, 5).Value2 = metricName
        .Cells(outputRow, 6).Value2 = runId
        .Cells(outputRow, 7).Value2 = Integridad_PoliticaEstado()
        .Cells(outputRow, 8).Value2 = eligibleRows
        .Cells(outputRow, 9).Value2 = mappedRows
        .Cells(outputRow, 10).Value2 = orphanRows
        .Cells(outputRow, 11).Value2 = eligibleAmount
        .Cells(outputRow, 12).Value2 = mappedAmount
        .Cells(outputRow, 13).Value2 = detailAmount
        .Cells(outputRow, 14).Value2 = totalAmount
        .Cells(outputRow, 15).Value2 = sourceDifference
        .Cells(outputRow, 16).Value2 = totalDifference
        .Cells(outputRow, 17).Value2 = statusText
        .Cells(outputRow, 18).Value2 = observation
        If StrComp(statusText, "OK", vbTextCompare) = 0 Then
            .Cells(outputRow, 17).Interior.Color = RGB(198, 239, 206)
        Else
            .Cells(outputRow, 17).Interior.Color = RGB(255, 199, 206)
        End If
    End With
    outputRow = outputRow + 1
End Sub

Private Sub Integridad_AnexarAlLote(ByVal wsControl As Worksheet)
    If wsControl Is Nothing Or gBatchIntegrityWS Is Nothing Then Exit Sub
    Dim lastRow As Long, rowsToCopy As Long
    lastRow = wsControl.Cells(wsControl.Rows.count, 1).End(xlUp).row
    If lastRow < 2 Then Exit Sub
    rowsToCopy = lastRow - 1
    gBatchIntegrityWS.Cells(gBatchIntegrityRow, 1).Resize(rowsToCopy, 18).Value2 = _
        wsControl.Cells(2, 1).Resize(rowsToCopy, 18).Value2
    gBatchIntegrityWS.Cells(gBatchIntegrityRow, 11).Resize(rowsToCopy, 6).NumberFormat = "#,##0.00"
    gBatchIntegrityRow = gBatchIntegrityRow + rowsToCopy
End Sub

Private Sub Integridad_ActualizarDiferenciaMaxima(ByVal difference As Currency)
    Dim absoluteDifference As Currency
    absoluteDifference = Integridad_Abs(difference)
    If absoluteDifference > gLastIntegrityMaxDiff Then gLastIntegrityMaxDiff = absoluteDifference
End Sub

Private Function Integridad_LedgerTieneFuente(ByVal sourceName As String) As Boolean
    If gIntegrityLedger Is Nothing Then Exit Function
    Dim key As Variant, item As Variant
    For Each key In gIntegrityLedger.keys
        item = gIntegrityLedger(key)
        If Integridad_Token(item(1)) = Integridad_Token(sourceName) Then
            Integridad_LedgerTieneFuente = True
            Exit Function
        End If
    Next key
End Function

Private Function Integridad_EsMetricaMes(ByVal metricName As String) As Boolean
    Dim monthNumber As Long
    For monthNumber = 1 To 12
        If Integridad_Token(metricName) = Integridad_Token(Integridad_MesHeader(monthNumber)) Then
            Integridad_EsMetricaMes = True
            Exit Function
        End If
    Next monthNumber
End Function

Private Function Integridad_LedgerTieneMetrica(ByVal sourceName As String, _
                                                ByVal metricName As String) As Boolean
    If gIntegrityLedger Is Nothing Then Exit Function
    Dim key As Variant, item As Variant, anyMonth As Boolean
    anyMonth = (Integridad_Token(metricName) = Integridad_Token(INTEGRITY_METRIC_ANY_MONTH))
    For Each key In gIntegrityLedger.keys
        item = gIntegrityLedger(key)
        If Integridad_Token(item(1)) = Integridad_Token(sourceName) Then
            If anyMonth Then
                If Integridad_EsMetricaMes(CStr(item(2))) Then
                    Integridad_LedgerTieneMetrica = True
                    Exit Function
                End If
            ElseIf Integridad_Token(item(2)) = Integridad_Token(metricName) Then
                Integridad_LedgerTieneMetrica = True
                Exit Function
            End If
        End If
    Next key
End Function

Private Sub Integridad_ValidarWorkbook(ByVal wb As Workbook, ByVal reportName As String)
    On Error GoTo EH
    If wb Is Nothing Then
        gLastIntegrityStatus = "ERROR"
        gLastIntegrityMessage = "Workbook Nothing."
        If gBatchMode Then Exit Sub
        Err.Raise INTEGRITY_ERROR_NUMBER, "Integridad_ValidarWorkbook", gLastIntegrityMessage
    End If
    gLastIntegrityStatus = "VALIDANDO"
    gLastIntegrityMessage = "Validando integridad y completitud."
    gLastIntegrityMaxDiff = 0@

    If gIntegrityIssues Is Nothing Then Set gIntegrityIssues = New Collection
    If gIntegrityLedger Is Nothing Then
        Set gIntegrityLedger = CreateObject("Scripting.Dictionary")
        gIntegrityLedger.CompareMode = vbTextCompare
        Integridad_RegistrarProblema "Ledger de fuentes inexistente: el reporte no inicio su control."
    End If
    If gIntegritySourcesSeen Is Nothing Then
        Set gIntegritySourcesSeen = CreateObject("Scripting.Dictionary")
        gIntegritySourcesSeen.CompareMode = vbTextCompare
        Integridad_RegistrarProblema "No existe registro de fuentes procesadas."
    End If
    If Integridad_Token(gIntegrityReportName) <> Integridad_Token(reportName) Then
        Integridad_RegistrarProblema "El ledger pertenece a '" & gIntegrityReportName & _
                                     "' y no al reporte actual '" & reportName & "'."
    End If
    If gIntegrityLedger.count = 0 Then
        Integridad_RegistrarProblema "Ledger de fuentes vacio: no se contabilizo ningun registro elegible."
    End If

    Dim expectedSources As Variant, expectedSource As Variant, hasExpected As Boolean
    Dim expectedMetrics As Variant, expectedMetric As Variant, hasExpectedMetrics As Boolean
    expectedSources = Integridad_FuentesEsperadas(reportName)
    If IsArray(expectedSources) Then
        On Error Resume Next
        hasExpected = (UBound(expectedSources) >= LBound(expectedSources))
        On Error GoTo EH
        If hasExpected Then
            For Each expectedSource In expectedSources
                If Not gIntegritySourcesSeen.Exists(Integridad_Token(expectedSource)) Then
                    Integridad_RegistrarProblema "Fuente obligatoria no contabilizada: " & CStr(expectedSource)
                ElseIf Not Integridad_LedgerTieneFuente(CStr(expectedSource)) Then
                    Integridad_RegistrarProblema "Fuente procesada sin registros en ledger: " & CStr(expectedSource)
                Else
                    expectedMetrics = Integridad_MetricasEsperadas( _
                        reportName, CStr(expectedSource))
                    hasExpectedMetrics = False
                    If IsArray(expectedMetrics) Then
                        On Error Resume Next
                        hasExpectedMetrics = (UBound(expectedMetrics) >= LBound(expectedMetrics))
                        On Error GoTo EH
                    End If
                    If hasExpectedMetrics Then
                        For Each expectedMetric In expectedMetrics
                            If Not Integridad_LedgerTieneMetrica( _
                                CStr(expectedSource), CStr(expectedMetric)) Then
                                Integridad_RegistrarProblema _
                                    "Metrica obligatoria no contabilizada: " & _
                                    CStr(expectedSource) & "/" & CStr(expectedMetric)
                            End If
                        Next expectedMetric
                    End If
                End If
            Next expectedSource
        End If
    End If

    Dim wsControl As Worksheet
    Set wsControl = Integridad_PrepararHoja(wb)
    Dim outputRow As Long: outputRow = 2
    Dim runId As String: runId = Integridad_RunId(reportName)
    Dim errorCount As Long, firstError As String

    ' Capa 1: consistencia interna de cada hoja financiera.
    Dim ws As Worksheet, totalRow As Long, lastCol As Long, c As Long
    Dim detailAmount As Currency, declaredAmount As Currency, difference As Currency
    Dim validDetail As Boolean, validTotal As Boolean, numericCount As Long
    Dim statusText As String, observation As String, checkedColumns As Long
    For Each ws In wb.Worksheets
        If StrComp(ws.name, INTEGRITY_SHEET_NAME, vbTextCompare) <> 0 And _
           Not ShouldSkipOutputSheet(ws) Then
            On Error Resume Next
            ws.Calculate
            On Error GoTo 0
            totalRow = Integridad_FilaTotal(ws)
            If totalRow < 3 Then
                statusText = "ERROR"
                observation = "No se encontro una fila TOTAL controlable."
                errorCount = errorCount + 1
                If Len(firstError) = 0 Then firstError = ws.name & ": sin fila TOTAL"
                Integridad_EscribirFila wsControl, outputRow, reportName, ws.name, _
                    "DETALLE_VS_TOTAL", "", "ESTRUCTURA", runId, 0, 0, 0, _
                    0@, 0@, 0@, 0@, 0@, 0@, statusText, observation
            Else
                checkedColumns = 0
                lastCol = ws.Cells(2, ws.Columns.count).End(xlToLeft).Column
                For c = 1 To lastCol
                    If Integridad_EsColumnaAditiva(ws, 2, totalRow, c) Then
                        checkedColumns = checkedColumns + 1
                        numericCount = 0
                        detailAmount = Integridad_SumarColumna(ws, 3, totalRow - 1, c, validDetail, numericCount)
                        declaredAmount = Integridad_ValorMonetario(ws.Cells(totalRow, c), validTotal)
                        difference = Integridad_DiferenciaCentavos(detailAmount, declaredAmount)
                        Integridad_ActualizarDiferenciaMaxima difference
                        statusText = "OK"
                        observation = "Filas detalle con importe=" & CStr(numericCount)
                        If Not validDetail Or Not validTotal Or difference <> 0@ Then
                            statusText = "ERROR"
                            errorCount = errorCount + 1
                            If Not validDetail Then observation = observation & " | error o texto en detalle"
                            If Not validTotal Then observation = observation & " | TOTAL no numerico/error"
                            If Len(firstError) = 0 Then _
                                firstError = ws.name & "/" & CStr(ws.Cells(2, c).Value2) & _
                                             ": diferencia " & Format$(difference, "#,##0.00")
                        End If
                        Integridad_EscribirFila wsControl, outputRow, reportName, ws.name, _
                            "DETALLE_VS_TOTAL", "", CStr(ws.Cells(2, c).Value2), runId, _
                            0, 0, 0, 0@, 0@, detailAmount, declaredAmount, 0@, difference, _
                            statusText, observation
                    End If
                Next c
                If checkedColumns = 0 Then
                    errorCount = errorCount + 1
                    If Len(firstError) = 0 Then firstError = ws.name & ": sin columnas aditivas"
                    Integridad_EscribirFila wsControl, outputRow, reportName, ws.name, _
                        "DETALLE_VS_TOTAL", "", "ESTRUCTURA", runId, 0, 0, 0, _
                        0@, 0@, 0@, 0@, 0@, 0@, "ERROR", _
                        "No se encontraron columnas monetarias controlables."
                End If
            End If
        End If
    Next ws

    ' Capa 2: completitud desde los registros fuente hasta el detalle.
    Dim key As Variant, item As Variant, targetSheet As Worksheet
    Dim resolvedSheetName As String
    Dim sourceDifference As Currency, totalDifference As Currency
    Dim metricOk As Boolean
    If Not gIntegrityLedger Is Nothing Then
        For Each key In gIntegrityLedger.keys
            item = gIntegrityLedger(key)
            Set targetSheet = Integridad_ResolverHoja(wb, CStr(item(0)))
            detailAmount = 0@: declaredAmount = 0@: observation = ""
            statusText = "OK"
            If targetSheet Is Nothing Then
                metricOk = False
                observation = "No se encontro la hoja de destino."
            Else
                totalRow = Integridad_FilaTotal(targetSheet)
                metricOk = (totalRow >= 3)
                If metricOk Then
                    metricOk = Integridad_SumarMetrica(targetSheet, CStr(item(2)), totalRow, _
                                                        detailAmount, declaredAmount, observation)
                End If
            End If
            sourceDifference = Integridad_DiferenciaCentavos(CCur(item(7)), detailAmount)
            totalDifference = Integridad_DiferenciaCentavos(detailAmount, declaredAmount)
            Integridad_ActualizarDiferenciaMaxima sourceDifference
            Integridad_ActualizarDiferenciaMaxima totalDifference

            If CLng(item(5)) <> 0 Or Not metricOk Or _
               sourceDifference <> 0@ Or totalDifference <> 0@ Then
                statusText = "ERROR"
                errorCount = errorCount + 1
                If CLng(item(5)) <> 0 Then _
                    observation = observation & " | claves sin fila=" & CStr(item(5)) & _
                                  " | importe sin fila=" & Format$(CCur(item(8)), "#,##0.00") & _
                                  " [" & CStr(item(9)) & "]"
                If Not metricOk Then observation = observation & " | metrica/valores no controlables"
                If Len(firstError) = 0 Then
                    firstError = CStr(item(1)) & "/" & CStr(item(2)) & _
                                 ": sin mapa=" & CStr(item(5)) & _
                                 ", importe sin mapa=" & Format$(CCur(item(8)), "#,##0.00") & _
                                 ", dif=" & Format$(sourceDifference, "#,##0.00")
                End If
            End If
            If targetSheet Is Nothing Then
                resolvedSheetName = CStr(item(0))
            Else
                resolvedSheetName = targetSheet.name
            End If
            Integridad_EscribirFila wsControl, outputRow, reportName, _
                resolvedSheetName, _
                "FUENTE_VS_HOJA", CStr(item(1)), CStr(item(2)), runId, _
                CLng(item(3)), CLng(item(4)), CLng(item(5)), CCur(item(6)), CCur(item(7)), _
                detailAmount, declaredAmount, sourceDifference, totalDifference, _
                statusText, Trim$(observation)
        Next key
    End If

    If Not gIntegrityIssues Is Nothing Then
        Dim issue As Variant
        For Each issue In gIntegrityIssues
            errorCount = errorCount + 1
            If Len(firstError) = 0 Then firstError = CStr(issue)
            Integridad_EscribirFila wsControl, outputRow, reportName, INTEGRITY_PRIMARY_SHEET, _
                "REGISTRO_INVALIDO", "", "ESTRUCTURA", runId, 0, 0, 0, _
                0@, 0@, 0@, 0@, 0@, 0@, "ERROR", CStr(issue)
        Next issue
    End If

    wsControl.Columns("A:R").AutoFit
    If wsControl.Columns(18).ColumnWidth > 80 Then wsControl.Columns(18).ColumnWidth = 80
    wsControl.Rows(1).AutoFilter
    Integridad_AnexarAlLote wsControl

    If errorCount > 0 Then
        gLastIntegrityStatus = "ERROR"
        gLastIntegrityMessage = CStr(errorCount) & " control(es) fallaron. " & firstError
        If gBatchMode Then Exit Sub
        On Error GoTo 0
        Err.Raise INTEGRITY_ERROR_NUMBER, "Integridad_ValidarWorkbook", _
                  "INTEGRIDAD/COMPLETITUD: " & gLastIntegrityMessage
    Else
        gLastIntegrityStatus = "OK"
        gLastIntegrityMessage = "Todas las hojas y metricas controladas coinciden."
    End If
    Exit Sub

EH:
    Dim errNum As Long, errDesc As String
    errNum = Err.Number
    errDesc = Err.Description
    gLastIntegrityStatus = "ERROR"
    If Len(Trim$(errDesc)) = 0 Then errDesc = "Fallo no identificado durante el control."
    If Len(Trim$(gLastIntegrityMessage)) = 0 Or _
       StrComp(gLastIntegrityMessage, "Validando integridad y completitud.", vbTextCompare) = 0 Then
        gLastIntegrityMessage = errDesc
    End If
    If gBatchMode Then
        On Error GoTo 0
        Exit Sub
    End If
    On Error GoTo 0
    Err.Raise errNum, "Integridad_ValidarWorkbook", errDesc
End Sub

Public Sub BeginBatchReport()
    Set gBatchWB = Application.Workbooks.Add(xlWBATWorksheet)
    gBatchMode = True
    gBatchHasErrors = False
    Set gBatchSummaryWS = gBatchWB.Worksheets(1)
    gBatchSummaryWS.name = "Resumen_Ejecucion"
    gBatchSummaryWS.Range("A1:J1").Value2 = Array( _
        "Reporte", "Estado", "Mensaje", "Archivo Asignados usado", _
        "Archivo Ejecuciones usado", "Archivo Compromisos/Recaudaciones usado", _
        "Fecha/hora de ejecucion", "Integridad", "Dif. maxima", "Detalle integridad")
    gBatchSummaryWS.Rows(1).Font.Bold = True
    gBatchSummaryRow = 2
    Set gBatchIntegrityWS = Integridad_PrepararHoja(gBatchWB)
    gBatchIntegrityRow = 2
End Sub

Private Sub MaterializarFormatosCondicionales(ByVal ws As Worksheet)
    If ws Is Nothing Then Exit Sub

    Dim rngUsed As Range
    Dim cell As Range
    Dim visibleColor As Variant
    Dim visiblePattern As Variant
    Dim visibleBold As Variant
    Dim visibleFontColor As Variant

    On Error Resume Next
    Set rngUsed = ws.UsedRange
    On Error GoTo 0
    If rngUsed Is Nothing Then Exit Sub
    If rngUsed.FormatConditions.count = 0 Then Exit Sub

    On Error Resume Next
    ws.Calculate
    On Error GoTo 0

    For Each cell In rngUsed.Cells
        If cell.FormatConditions.count > 0 Then
            On Error Resume Next
            visibleColor = cell.DisplayFormat.Interior.Color
            visiblePattern = cell.DisplayFormat.Interior.pattern
            visibleBold = cell.DisplayFormat.Font.Bold
            visibleFontColor = cell.DisplayFormat.Font.Color
            If Err.Number = 0 Then
                cell.Interior.pattern = visiblePattern
                If visiblePattern <> xlNone Then cell.Interior.Color = visibleColor
                cell.Font.Bold = visibleBold
                cell.Font.Color = visibleFontColor
            End If
            Err.Clear
            On Error GoTo 0
        End If
    Next cell

    On Error Resume Next
    rngUsed.FormatConditions.Delete
    On Error GoTo 0
End Sub

Private Sub MaterializarWorkbookFinal(ByVal wb As Workbook)
    If wb Is Nothing Then Exit Sub
    Dim ws As Worksheet
    For Each ws In wb.Worksheets
        If Not ShouldSkipOutputSheet(ws) Then MaterializarFormatosCondicionales ws
    Next ws
End Sub

Public Sub AppendReportSheetToBatch(ByVal ws As Worksheet, ByVal desiredName As String)
    Dim targetName As String
    If Not gBatchMode Or gBatchWB Is Nothing Or ws Is Nothing Then Exit Sub
    targetName = UniqueSheetName(gBatchWB, desiredName)
    AplicarFormatoComunReporte ws, 3, ws.Cells(ws.Rows.count, 1).End(xlUp).row
    MaterializarFormatosCondicionales ws
    ws.Copy After:=gBatchWB.Worksheets(gBatchWB.Worksheets.count)
    ActiveSheet.name = targetName
End Sub

Private Function IsOutputLogSheet(ByVal ws As Worksheet) As Boolean
    On Error GoTo SafeExit
    Dim a1 As String, b1 As String, c1 As String

    If ws Is Nothing Then Exit Function
    If StrComp(ws.name, "Log", vbTextCompare) = 0 Then
        IsOutputLogSheet = True
        Exit Function
    End If

    a1 = Trim$(CStr(ws.Cells(1, 1).Value2))
    If StrComp(a1, "FechaHora", vbTextCompare) <> 0 Then Exit Function

    b1 = LCase$(Trim$(CStr(ws.Cells(1, 2).Value2)))
    c1 = LCase$(Trim$(CStr(ws.Cells(1, 3).Value2)))

    If IsLogHeaderToken(b1) Or IsLogHeaderToken(c1) Then IsOutputLogSheet = True
SafeExit:
End Function

Private Function IsLogHeaderToken(ByVal token As String) As Boolean
    Select Case LCase$(Trim$(token))
        Case "paso", "detalle", "nivel", "evento", "clave", "info"
            IsLogHeaderToken = True
    End Select
End Function

Private Function ShouldSkipOutputSheet(ByVal ws As Worksheet) As Boolean
    On Error GoTo SafeExit
    Dim nm As String

    If ws Is Nothing Then
        ShouldSkipOutputSheet = True
        Exit Function
    End If

    nm = Trim$(ws.name)
    If IsOutputLogSheet(ws) Then
        ShouldSkipOutputSheet = True
    ElseIf StrComp(nm, INTEGRITY_SHEET_NAME, vbTextCompare) = 0 Then
        ShouldSkipOutputSheet = True
    ElseIf StrComp(nm, VALIDATION_SHEET_NAME, vbTextCompare) = 0 Then
        ShouldSkipOutputSheet = True
    ElseIf LCase$(nm) Like "valores*" Then
        ShouldSkipOutputSheet = True
    ElseIf ws.Visible <> xlSheetVisible Then
        ShouldSkipOutputSheet = True
    End If
SafeExit:
End Function

Private Function BatchSheetName(ByVal reportName As String, ByVal ws As Worksheet, ByVal usefulIndex As Long) As String
    Dim rep As String, src As String
    rep = LCase$(Trim$(Replace(reportName, "_", " ")))
    rep = Replace(rep, ChrW(225), "a")
    rep = Replace(rep, ChrW(233), "e")
    src = LCase$(Trim$(ws.name))

    Select Case rep
        Case "destajos"
            BatchSheetName = "Destajos"
        Case "transferencias"
            BatchSheetName = "Transferencias"
        Case "recursos"
            BatchSheetName = "Recursos"
        Case "cajas chicas"
            BatchSheetName = "Cajas Chicas"
        Case "sueldos"
            BatchSheetName = "Sueldos"
        Case "loc sueldos"
            BatchSheetName = "Loc_Sueldos"
        Case "viaticos"
            If src = "viaticos" Or usefulIndex = 1 Then
                BatchSheetName = "Vi" & ChrW(225) & "ticos"
            ElseIf src = "cupos" Or usefulIndex = 2 Then
                BatchSheetName = "Vi" & ChrW(225) & "ticos x UE"
            Else
                BatchSheetName = ws.name
            End If
        Case "inversiones"
            BatchSheetName = "Inversiones"
        Case "gastos operativos"
            BatchSheetName = "Gastos Operativos"
        Case "gastos estrategicos"
            BatchSheetName = "Gastos Estrat" & ChrW(233) & "gicos"
        Case "control programa rubro", "control"
            If src Like "gasto*" Or src = "control_gastos" Then
                BatchSheetName = "Control_Gastos"
            ElseIf src Like "ingreso*" Or src = "control_ingresos" Then
                BatchSheetName = "Control_Ingresos"
            Else
                BatchSheetName = ws.name
            End If
        Case Else
            BatchSheetName = ws.name
    End Select
End Function

Public Sub AppendReportWorkbookToBatch(ByVal wb As Workbook, Optional ByVal prefix As String = "")
    Dim ws As Worksheet, nm As String, reportName As String, usefulIndex As Long
    If Not gBatchMode Or gBatchWB Is Nothing Or wb Is Nothing Then Exit Sub

    reportName = Trim$(prefix)
    If Len(reportName) = 0 Then reportName = "Reporte"

    For Each ws In wb.Worksheets
        If Not ShouldSkipOutputSheet(ws) Then
            usefulIndex = usefulIndex + 1
            nm = BatchSheetName(reportName, ws, usefulIndex)
            AppendReportSheetToBatch ws, SafeSheetName(nm)
        End If
    Next ws
End Sub

Private Sub DeleteOutputLogSheets(ByVal wb As Workbook)
    Dim i As Long, prevAlerts As Boolean
    If wb Is Nothing Then Exit Sub
    If wb.Worksheets.count <= 1 Then Exit Sub

    prevAlerts = Application.DisplayAlerts
    Application.DisplayAlerts = False
    On Error GoTo FIN
    For i = wb.Worksheets.count To 1 Step -1
        If wb.Worksheets.count <= 1 Then Exit For
        If IsOutputLogSheet(wb.Worksheets(i)) Then wb.Worksheets(i).Delete
    Next i
FIN:
    Application.DisplayAlerts = prevAlerts
End Sub

Public Sub BatchLogReport(ByVal reportName As String, ByVal statusText As String, ByVal messageText As String)
    Dim reportToken As String
    Dim pathAssigned As String, pathExecution As String, pathThirdSource As String

    If gBatchSummaryWS Is Nothing Then Exit Sub
    If StrComp(statusText, "OK", vbTextCompare) <> 0 Then gBatchHasErrors = True
    reportToken = Integridad_Token(reportName)

    On Error Resume Next
    Select Case reportToken
        Case "recursos"
            pathAssigned = ResolveLatestSource(reportName, "AsignadosRecursos", "*.xls*", reportYear())
            pathThirdSource = ResolveLatestSource(reportName, "Recaudaciones", "*.xls*", reportYear())
        Case "control programa rubro", "control"
            pathAssigned = "Gastos=" & ResolveLatestSource(reportName, "AsignadosGastos", "*.xls*", reportYear()) & _
                           " | Recursos=" & ResolveLatestSource(reportName, "AsignadosRecursos", "*.xls*", reportYear())
            pathExecution = ResolveLatestSource(reportName, "Ejecuciones", "*.xls*", reportYear())
            pathThirdSource = "Compromisos=" & ResolveLatestSource(reportName, "Compromisos", "*.xls*", reportYear()) & _
                              " | Recaudaciones=" & ResolveLatestSource(reportName, "Recaudaciones", "*.xls*", reportYear())
        Case Else
            pathAssigned = ResolveLatestSource(reportName, "AsignadosGastos", "*.xls*", reportYear())
            pathExecution = ResolveLatestSource(reportName, "Ejecuciones", "*.xls*", reportYear())
            pathThirdSource = ResolveLatestSource(reportName, "Compromisos", "*.xls*", reportYear())
    End Select
    If Err.Number <> 0 Then Err.Clear
    On Error GoTo 0

    With gBatchSummaryWS
        .Cells(gBatchSummaryRow, 1).Value2 = reportName
        .Cells(gBatchSummaryRow, 2).Value2 = statusText
        .Cells(gBatchSummaryRow, 3).Value2 = messageText
        .Cells(gBatchSummaryRow, 4).Value2 = pathAssigned
        .Cells(gBatchSummaryRow, 5).Value2 = pathExecution
        .Cells(gBatchSummaryRow, 6).Value2 = pathThirdSource
        .Cells(gBatchSummaryRow, 7).Value2 = Now
        .Cells(gBatchSummaryRow, 8).Value2 = gLastIntegrityStatus
        .Cells(gBatchSummaryRow, 9).Value2 = gLastIntegrityMaxDiff
        .Cells(gBatchSummaryRow, 9).NumberFormat = "#,##0.00"
        .Cells(gBatchSummaryRow, 10).Value2 = gLastIntegrityMessage
    End With
    gBatchSummaryRow = gBatchSummaryRow + 1
End Sub

Public Sub SaveAndCloseBatchReport(ByVal fechaReporte As Date)
    Dim base As String, rutaMes As String, nombre As String, fullPath As String
    If gBatchWB Is Nothing Then Exit Sub
    base = PathReportesGenerados()
    rutaMes = CombinePathsStrict(base, Format(fechaReporte, "mm-yyyy"))
    EnsureFolder base
    EnsureFolder rutaMes
    nombre = NombreArchivoReporteSeguimiento("Reporte_SeguimientoPresupuestal_Todos", fechaReporte, ".xlsx")
    If gBatchHasErrors Then
        nombre = "DIAGNOSTICO_NO_PUBLICABLE_TODOS_" & _
                 Year(fechaReporte) & "_" & Format$(Month(fechaReporte), "00") & "_" & _
                 TimestampNombreReporte() & ".xlsx"
    End If
    fullPath = UniqueFullPath(CombinePathsStrict(rutaMes, nombre))
    gBatchSummaryWS.Columns("A:J").AutoFit
    If Not gBatchIntegrityWS Is Nothing Then gBatchIntegrityWS.Columns("A:R").AutoFit
    MaterializarWorkbookFinal gBatchWB
    Application.DisplayAlerts = False
    gBatchWB.SaveAs fileName:=fullPath, FileFormat:=xlOpenXMLWorkbook
    Application.DisplayAlerts = True
    gLastSavedReportPath = fullPath
    gBatchWB.Close saveChanges:=False
    Set gBatchWB = Nothing
    Set gBatchSummaryWS = Nothing
    Set gBatchIntegrityWS = Nothing
    gBatchMode = False
End Sub

Private Function InferReportNameFromPath(ByVal fullPath As String) As String
    Dim f As String
    f = LCase$(Mid$(fullPath, InStrRev(fullPath, "\") + 1))
    Select Case True
        Case InStr(f, "destajos") > 0: InferReportNameFromPath = "Destajos"
        Case InStr(f, "transferencias") > 0: InferReportNameFromPath = "Transferencias"
        Case InStr(f, "cajas") > 0: InferReportNameFromPath = "Cajas Chicas"
        Case InStr(f, "loc") > 0 And InStr(f, "sueldos") > 0: InferReportNameFromPath = "Loc Sueldos"
        Case InStr(f, "sueldos") > 0: InferReportNameFromPath = "Sueldos"
        Case InStr(f, "viatic") > 0 Or InStr(f, "vitic") > 0: InferReportNameFromPath = "Viaticos"
        Case InStr(f, "inversion") > 0: InferReportNameFromPath = "Inversiones"
        Case InStr(f, "operativos") > 0: InferReportNameFromPath = "Gastos Operativos"
        Case InStr(f, "estrateg") > 0: InferReportNameFromPath = "Gastos Estrategicos"
        Case InStr(f, "recursos") > 0: InferReportNameFromPath = "Recursos"
        Case Else: InferReportNameFromPath = "Reporte"
    End Select
End Function

Private Sub SaveReportWorkbook(ByVal wb As Workbook, ByVal fullPath As String, ByVal reportName As String, Optional ByVal batchPrefix As String = "")
    If wb Is Nothing Then Exit Sub
    Dim mesCerrado As Long, anioProyeccion As Long
    mesCerrado = Proy_MesCerrado()
    anioProyeccion = reportYear()
    Proy_AgregarWorkbook wb, reportName, mesCerrado, anioProyeccion
    Integridad_ValidarWorkbook wb, reportName
    If StrComp(gLastIntegrityStatus, "OK", vbTextCompare) <> 0 Then
        If gBatchMode Then Exit Sub
        Err.Raise INTEGRITY_ERROR_NUMBER, "SaveReportWorkbook", _
                  "INTEGRIDAD/COMPLETITUD: " & gLastIntegrityMessage
    End If
    If gBatchMode Then
        If Len(batchPrefix) = 0 Then batchPrefix = reportName
        AppendReportWorkbookToBatch wb, batchPrefix
    Else
        DeleteOutputLogSheets wb
        Dim ws As Worksheet
        For Each ws In wb.Worksheets
            If Not ShouldSkipOutputSheet(ws) Then
                AplicarFormatoComunReporte ws, 3, ws.Cells(ws.Rows.count, 1).End(xlUp).row
                MaterializarFormatosCondicionales ws
            End If
        Next ws
        fullPath = UniqueFullPath(fullPath)
        Application.DisplayAlerts = False
        wb.SaveAs fileName:=fullPath, FileFormat:=xlOpenXMLWorkbook
        Application.DisplayAlerts = True
        gLastSavedReportPath = fullPath
    End If
End Sub

Public Sub RunBatchStep(ByVal reportName As String, ByVal macroName As String)
    On Error GoTo EH
    gLastIntegrityStatus = "NO_EJECUTADO"
    gLastIntegrityMessage = "El reporte no alcanzo aun el control de integridad."
    gLastIntegrityMaxDiff = 0@
    Application.Run macroName
    If StrComp(gLastIntegrityStatus, "OK", vbTextCompare) <> 0 Then
        Application.DisplayAlerts = False
        BatchLogReport reportName, "ERROR", _
                       "El generador regreso sin integridad OK (estado=" & _
                       gLastIntegrityStatus & "). " & gLastIntegrityMessage
        Exit Sub
    End If
    Application.DisplayAlerts = False
    BatchLogReport reportName, "OK", ""
    Exit Sub
EH:
    Application.DisplayAlerts = False
    BatchLogReport reportName, "ERROR", "Detalle (" & Err.Number & "): " & Err.Description
    Err.Clear
End Sub

Public Sub UI_ShowProcessing(ByVal mensaje As String)
    Dim ws As Worksheet
    Dim sh As Shape

    If Len(Trim$(mensaje)) = 0 Then mensaje = "Procesando reporte... Espere."
    Application.StatusBar = mensaje

    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets("Panel de Reportes")
    If Not ws Is Nothing Then
        Set sh = ws.Shapes("sp_ProcesandoReporte")
        If sh Is Nothing Then
            Set sh = ws.Shapes.AddShape(msoShapeRoundedRectangle, 260, 18, 330, 42)
            sh.name = "sp_ProcesandoReporte"
        End If
        With sh
            .Visible = msoTrue
            .TextFrame.Characters.text = mensaje
            .Fill.ForeColor.RGB = RGB(255, 242, 204)
            .Line.ForeColor.RGB = RGB(191, 143, 0)
            .TextFrame.Characters.Font.Bold = True
            .TextFrame.Characters.Font.Color = RGB(64, 64, 64)
        End With
    End If
    On Error GoTo 0
    DoEvents
End Sub

Public Sub UI_HideProcessing()
    Dim ws As Worksheet

    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets("Panel de Reportes")
    If Not ws Is Nothing Then ws.Shapes("sp_ProcesandoReporte").Visible = msoFalse
    Application.StatusBar = False
    Application.Cursor = xlDefault
    On Error GoTo 0
    DoEvents
End Sub

Public Sub UI_ResetApplicationState()
    On Error Resume Next
    Application.Cursor = xlDefault
    Application.StatusBar = False
    Application.ScreenUpdating = True
    Application.EnableEvents = True
    Application.DisplayAlerts = True
    Application.AskToUpdateLinks = True
    Application.CutCopyMode = False
    mSilentDepth = 0
    UI_HideProcessing
    DoEvents
    On Error GoTo 0
End Sub

Private Sub UI_FinalizarEstadoProgreso()
    On Error Resume Next
    EndSilentMode
    UI_HideProcessing
    Application.Cursor = xlDefault
    Application.StatusBar = False
    Application.ScreenUpdating = True
    Application.EnableEvents = True
    Application.DisplayAlerts = True
    DoEvents
    On Error GoTo 0
End Sub

Private Sub UI_ShowSeguimientoFinalMessage(ByVal nombreReporte As String)
    If gBatchMode Then Exit Sub

    If Len(Trim$(gLastSavedReportPath)) > 0 Then
        MsgBox "Reporte generado correctamente:" & vbCrLf & gLastSavedReportPath, vbInformation, nombreReporte
    Else
        MsgBox "El proceso termin" & ChrW(243) & ", pero no se detect" & ChrW(243) & " archivo guardado. Revisar mensajes/log.", vbExclamation, nombreReporte
    End If
End Sub

Private Sub UI_RunSeguimientoConProgreso(ByVal nombreReporte As String, ByVal macroGeneradora As String)
    On Error GoTo EH
    Dim mesCerrado As Long, procesoIniciado As Boolean
    mesCerrado = Proy_MesCerrado()

    If gBatchMode Then
        SP_EnsureCWD
        UI_PropagarProcesarInactivas
        Application.Run macroGeneradora
        Exit Sub
    End If

    gLastSavedReportPath = vbNullString
    procesoIniciado = True
    UI_ShowProcessing "Procesando reporte... Espere."
    BeginSilentMode
    SP_EnsureCWD
    UI_PropagarProcesarInactivas
    Application.Run macroGeneradora
    UI_FinalizarEstadoProgreso
    UI_ShowSeguimientoFinalMessage nombreReporte
    Exit Sub

EH:
    Dim errNum As Long, errDesc As String
    errNum = Err.Number
    errDesc = Err.Description
    If gBatchMode Then Err.Raise errNum, "UI_RunSeguimientoConProgreso", errDesc
    If procesoIniciado Then UI_FinalizarEstadoProgreso
    MsgBox "No se pudo generar " & nombreReporte & "." & vbCrLf & _
           "Detalle (" & errNum & "): " & errDesc, vbCritical
End Sub

Private Sub UI_RunMacroConProgreso(ByVal nombreReporte As String, ByVal macroGeneradora As String)
    On Error GoTo EH

    UI_ShowProcessing "Procesando reporte... Espere."
    BeginSilentMode
    SP_EnsureCWD
    Application.Run macroGeneradora
    UI_FinalizarEstadoProgreso
    Exit Sub

EH:
    Dim errNum As Long, errDesc As String
    errNum = Err.Number
    errDesc = Err.Description
    UI_FinalizarEstadoProgreso
    MsgBox "No se pudo generar " & nombreReporte & "." & vbCrLf & _
           "Detalle (" & errNum & "): " & errDesc, vbCritical
End Sub

Public Sub UI_Run_ReporteGG()
    On Error GoTo EH

    UI_ShowProcessing "Procesando reporte... Espere."
    BeginSilentMode
    SP_EnsureCWD
    GG_SetParametrosDesdePanelPrincipal
    Application.Run "'" & ThisWorkbook.name & "'!Generar_Reporte_GG_Desde_Panel"
    UI_FinalizarEstadoProgreso
    Exit Sub

EH:
    Dim errNum As Long, errDesc As String
    errNum = Err.Number
    errDesc = Err.Description
    UI_FinalizarEstadoProgreso
    MsgBox "No se pudo generar el Reporte GG." & vbCrLf & _
           "Detalle (" & errNum & "): " & errDesc, vbCritical
End Sub

Public Sub UI_Run_TDDetalladaGG()
    On Error GoTo EH

    UI_ShowProcessing "Procesando reporte... Espere."
    BeginSilentMode
    SP_EnsureCWD
    GG_SetParametrosDesdePanelPrincipal
    Application.Run "'" & ThisWorkbook.name & "'!Generar_TD_Detallada_GG_Desde_Panel"
    UI_FinalizarEstadoProgreso
    Exit Sub

EH:
    Dim errNum As Long, errDesc As String
    errNum = Err.Number
    errDesc = Err.Description
    UI_FinalizarEstadoProgreso
    MsgBox "No se pudo generar la TD detallada GG." & vbCrLf & _
           "Detalle (" & errNum & "): " & errDesc, vbCritical
End Sub

Private Sub GG_SetParametrosDesdePanelPrincipal()
    Dim wsGG As Worksheet
    Dim anio As Long
    Dim mesTxt As String
    Dim mesNum As Long

    On Error GoTo EH_Names
    anio = CLng(ThisWorkbook.names(NM_GG_ANIO_REPORTE).RefersToRange.Value2)
    mesTxt = Trim$(CStr(ThisWorkbook.names(NM_GG_MES_REPORTE).RefersToRange.Value2))
    On Error GoTo 0

    If anio < 2000 Or anio > 2100 Then
        Err.Raise vbObjectError + 9401, "GG_SetParametrosDesdePanelPrincipal", _
                  "A" & ChrW(241) & "o GG inv" & ChrW(225) & "lido en el panel principal: " & CStr(anio)
    End If

    mesNum = MesTextoANumero(mesTxt)
    If mesNum < 1 Or mesNum > 12 Then
        Err.Raise vbObjectError + 9402, "GG_SetParametrosDesdePanelPrincipal", _
                  "Mes GG inv" & ChrW(225) & "lido en el panel principal: " & mesTxt
    End If

    On Error Resume Next
    Set wsGG = ThisWorkbook.Worksheets("Panel Reportes")
    On Error GoTo 0

    If wsGG Is Nothing Then
        Set wsGG = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.count))
        wsGG.name = "Panel Reportes"

    End If

    wsGG.Range("B3").value = anio
    wsGG.Range("B4").value = mesTxt

    On Error Resume Next
    If ActiveSheet.name = wsGG.name Then
        ThisWorkbook.Worksheets("Panel de Reportes").Activate
    End If
    wsGG.Visible = xlSheetVeryHidden
    On Error GoTo 0

    Exit Sub

EH_Names:
    Err.Raise vbObjectError + 9400, "GG_SetParametrosDesdePanelPrincipal", _
              "No se pudieron leer A" & ChrW(241) & "o GG y Mes GG desde el panel principal. Verificar nombres definidos ui_GG_AnioReporte y ui_GG_MesReporte."
End Sub

Public Sub CrearPanelGraficosTendencias()
    MsgBox "Panel de gr" & ChrW(225) & "ficos de tendencias pendiente de implementaci" & ChrW(243) & "n.", vbInformation
End Sub

Public Sub UI_Run_Todos()
    Dim huboErrorFatal As Boolean, procesoIniciado As Boolean
    Dim mesCerrado As Long, errorNumero As Long, errorDescripcion As String
    On Error GoTo EH
    mesCerrado = Proy_MesCerrado()

    gLastSavedReportPath = vbNullString
    procesoIniciado = True
    UI_ShowProcessing "Procesando reporte... Espere."
    BeginSilentMode
    ResetSourceCache
    UI_PropagarProcesarInactivas
    BeginBatchReport

    RunBatchStep "Destajos", MACRO_DEST
    RunBatchStep "Transferencias", MACRO_TRANS
    RunBatchStep "Recursos", MACRO_RECURSOS
    RunBatchStep "Cajas Chicas", MACRO_CAJAS
    RunBatchStep "Sueldos", MACRO_SUELDOS
    RunBatchStep "Loc Sueldos", MACRO_LOC_SUELDOS
    RunBatchStep "Vi" & ChrW(225) & "ticos", MACRO_VIA
    RunBatchStep "Inversiones", MACRO_INV
    RunBatchStep "Gastos Operativos", MACRO_GO
    RunBatchStep "Gastos Estrat" & ChrW(233) & "gicos", MACRO_GE
    RunBatchStep "Control Programa Rubro", MACRO_CTRL_PROG_RUBRO

    SaveAndCloseBatchReport Date
FIN:
    gBatchMode = False
    If procesoIniciado Then UI_FinalizarEstadoProgreso
    If Not huboErrorFatal Then
        If Len(Trim$(gLastSavedReportPath)) > 0 Then
            MsgBox "Archivo consolidado generado correctamente:" & vbCrLf & gLastSavedReportPath & vbCrLf & vbCrLf & _
                   "Revise la hoja Resumen_Ejecucion para verificar si alg" & ChrW(250) & "n reporte individual tuvo error.", vbInformation, "Generar TODOS"
        Else
            MsgBox "El proceso termin" & ChrW(243) & ", pero no se detect" & ChrW(243) & " archivo consolidado guardado. Revisar mensajes/log.", vbExclamation, "Generar TODOS"
        End If
    End If
    Exit Sub
EH:
    errorNumero = Err.Number
    errorDescripcion = Err.Description
    huboErrorFatal = True
    Resume ABORTAR
ABORTAR:
    If procesoIniciado And (Not gBatchWB Is Nothing) Then
        On Error Resume Next
        BatchLogReport "Generar TODOS", "ERROR", "Detalle (" & errorNumero & "): " & errorDescripcion
        SaveAndCloseBatchReport Date
        On Error GoTo 0
    End If
    MsgBox "No se pudo completar el consolidado." & vbCrLf & errorDescripcion, vbExclamation, "Seguimiento presupuestal"
    GoTo FIN
End Sub

Public Sub UI_Run_Destajos()
    UI_RunSeguimientoConProgreso "Destajos", "GenerarReporteDestajos"
End Sub

Public Sub UI_Run_Transferencias()
    UI_RunSeguimientoConProgreso "Transferencias", "GenerarReporteTransferencias"
End Sub

Public Sub UI_Run_Recursos()
    UI_RunSeguimientoConProgreso "Recursos", "GenerarReporteRecursos"
End Sub

Public Sub UI_Run_Sueldos()
    UI_RunSeguimientoConProgreso "Sueldos", "GenerarReporteSueldos"
End Sub

Public Sub UI_Run_CajasChicas()
    UI_RunSeguimientoConProgreso "Cajas Chicas", "GenerarReporteCajasChicas"
End Sub

Public Sub UI_Run_LocSueldos()
    UI_RunSeguimientoConProgreso "Loc Sueldos", "GenerarReporteLocSueldos"
End Sub

Public Sub UI_Run_Viaticos()
    UI_RunSeguimientoConProgreso "Vi" & ChrW(225) & "ticos", "GenerarReporteViaticos"
End Sub

Public Sub UI_Run_Inversiones()
    UI_RunSeguimientoConProgreso "Inversiones", "GenerarReporteInversiones"
End Sub

Public Sub UI_Run_GastosOperativos()
    UI_RunSeguimientoConProgreso "Gastos Operativos", "GenerarReporteGastosOperativos"
End Sub

Public Sub UI_Run_GastosEstrategicos()
    UI_RunSeguimientoConProgreso "Gastos Estrat" & ChrW(233) & "gicos", "GenerarReporteGastosEstrategicos"
End Sub

Public Sub UI_Run_ControlProgramaRubro()
    UI_RunSeguimientoConProgreso "Control Programa Rubro", "GenerarReporteControlProgramaRubro"
End Sub

Public Sub Agg_Add_Compat(ByRef dic As Object, ByRef niveles() As String, _
                          ByVal n As Long, ByVal asig As Double, _
                          ByVal ej1 As Double, ByVal ej2 As Double, ByVal ej3 As Double, _
                          ByVal ej4 As Double, ByVal ej5 As Double, ByVal ej6 As Double, _
                          ByVal ej7 As Double, ByVal ej8 As Double, ByVal ej9 As Double, _
                          ByVal ej10 As Double, ByVal ej11 As Double, ByVal ej12 As Double)
    Dim ej(1 To 12) As Double
    ej(1) = ej1: ej(2) = ej2: ej(3) = ej3: ej(4) = ej4: ej(5) = ej5: ej(6) = ej6
    ej(7) = ej7: ej(8) = ej8: ej(9) = ej9: ej(10) = ej10: ej(11) = ej11: ej(12) = ej12
    Agg_Add dic, niveles, n, asig, ej
End Sub

Public Function NivelPrestacion(ByVal clave As String) As String
    Dim dic As Object
    On Error Resume Next
    Set dic = GetCodiguera()
    On Error GoTo 0

    If Not dic Is Nothing Then
        Dim k As String: k = CStr(clave)
        If Len(k) > 0 Then
            If dic.Exists(k) Then
                Dim niveles As Variant
                niveles = dic(k) ' Array(N1..N5)
                If IsArray(niveles) Then
                    NivelPrestacion = CStr(niveles(0))
                    Exit Function
                End If
            End If
        End If
    End If

    ' Fallback por prefijo de código
    Select Case UCase$(Left$(CStr(clave), 2))
        Case "PE": NivelPrestacion = "Prestaciones Econmicas"
        Case "PS": NivelPrestacion = "Prestaciones Sociales"
        Case "SA": NivelPrestacion = "Prestaciones de Salud"
        Case Else: NivelPrestacion = "Otros"
    End Select
End Function

'===============================================================================
'== PRUEBAS Y DIAGNSTICO ======================================================
'  Macros auxiliares para validar entorno
'===============================================================================

Private Function PathExists(ByVal p As String) As Boolean
    On Error Resume Next
    Dim a As Long: a = GetAttr(p)
    PathExists = (Err.Number = 0)
    Err.Clear
    On Error GoTo 0
End Function

Private Sub SP_CreatePanelDemo()
    ' Crea/actualiza una hoja Panel con los nombres usados por el mdulo
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets("Panel")
    On Error GoTo 0
    If ws Is Nothing Then
        Set ws = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.count))
        ws.name = "Panel"
    End If

    ws.Cells.Clear
    ws.[B2].value = "A" & ChrW(241) & "o reporte"
    ws.[d2].value = Year(Date)

    ' Nombres definidos
    On Error Resume Next
    ThisWorkbook.names.Add name:=NM_ANIO_REPORTE, RefersTo:=ws.[d2]
    On Error GoTo 0

    ' Botones rpidos
    Dim b As Shape
    For Each b In ws.Shapes
        If b.name Like "btn_*" Then b.Delete
    Next

    Set b = ws.Shapes.AddShape(msoShapeRoundedRectangle, 20, 80, 220, 32): b.name = "btn_destajos"
    b.TextFrame2.TextRange.Characters.text = "Run Destajos"
    b.OnAction = "UI_Run_Destajos"

    Set b = ws.Shapes.AddShape(msoShapeRoundedRectangle, 260, 80, 220, 32): b.name = "btn_all"
    b.TextFrame2.TextRange.Characters.text = "Run Todos"
    b.OnAction = "UI_Run_Todos"

    MsgBox "Panel creado/actualizado. Prob con los botones.", vbInformation
End Sub

Private Sub SP_RunSmoke()
    ' Valida entorno y ejecuta Destajos
    On Error GoTo EH
    LogInitLegacy ThisWorkbook
    SP_EnvCheck
    ' Propaga parametros de UI y corre el reporte de Destajos
    Call UI_Run_Destajos
    MsgBox "Smoke test OK: Destajos finaliz sin errores (revis la hoja de salida).", vbInformation
    Exit Sub
EH:
    LogAdd "ERROR", Err.Number, Err.source, Err.Description
    MsgBox "Error en SP_RunSmoke: " & Err.Number & " - " & Err.Description, vbExclamation
End Sub

'================= HELPERS ANTI-52 =================

Private Function GetTraceFile() As String
    Dim p As String
    On Error Resume Next
    p = Environ$("TEMP")
    If Len(p) = 0 Then p = CurDir$
    If Right$(p, 1) <> "\" Then p = p & "\"
    GetTraceFile = p & "Prestaciones_trace.txt"
End Function
Private Sub TraceLog(ByVal tracePath As String, ByVal msg As String)
    On Error Resume Next
    Dim ff As Integer: ff = FreeFile
    Open tracePath For Append As #ff
    Print #ff, Format$(Now, "yyyy-mm-dd hh:nn:ss"); " | "; msg
    Close #ff
End Sub

' Quita comillas de un path si viniera "'C:\X\Y'" o """C:\X\Y"""
Private Function TrimQuotes(ByVal s As String) As String
    s = Trim$(s)
    If Len(s) >= 2 Then
        If (Left$(s, 1) = """" And Right$(s, 1) = """") Or _
           (Left$(s, 1) = "'" And Right$(s, 1) = "'") Then
            TrimQuotes = Mid$(s, 2, Len(s) - 2)
            Exit Function
        End If
    End If
    TrimQuotes = s
End Function
' Usa SP_Base() -> ThisWorkbook.Path -> CurDir$, y valida que EXISTE
Private Function GetSafeBasePath() As String
    Dim cands As Variant, x As Variant, p As String
    On Error Resume Next: p = SP_Base(): On Error GoTo 0
    cands = Array(p, ThisWorkbook.path, CurDir$)
    For Each x In cands
        p = TrimQuotes(CStr(x))
        If Len(p) > 0 Then
            If PathExists(p) Then GetSafeBasePath = p: Exit Function
        End If
    Next
    GetSafeBasePath = ""
End Function

Private Function JoinPath(ByVal a As String, ByVal b As String) As String
    a = Trim$(a): b = Trim$(b)
    If Len(a) = 0 Then JoinPath = b: Exit Function
    If Right$(a, 1) = "\" Or Right$(a, 1) = "/" Then
        JoinPath = a & b
    Else
        JoinPath = a & "\" & b
    End If
End Function

Private Function CleanFileName(ByVal s As String) As String
    Dim bad As Variant, ch As Variant
    bad = Array(":", "*", "?", """", "<", ">", "|", "/", "\")
    CleanFileName = s
    For Each ch In bad
        CleanFileName = Replace(CleanFileName, CStr(ch), "_")
    Next ch
End Function

' SaveAs blindado + log detallado (devuelve True si guard)
Private Function TrySaveXlsx(ByVal wb As Workbook, ByVal fullPath As String, ByVal TRACE As String) As Boolean
    On Error GoTo EH
    Dim parent As String, pos As Long
    pos = InStrRev(fullPath, "\")
    If pos > 0 Then parent = Left$(fullPath, pos - 1)
    If Len(parent) > 0 Then IO_EnsureFolder parent
    TraceLog TRACE, "TrySaveXlsx: parent=" & parent

    ' Path muy largo (defensivo)
    If Len(fullPath) > 240 Then
        TraceLog TRACE, "WARN: ruta > 240, acortando nombre"
        fullPath = Left$(parent, 240 - 20) & "\prest_" & Format$(Now, "yymmdd_hhnnss") & ".xlsx"
    End If

    Application.DisplayAlerts = False
    wb.SaveAs fileName:=fullPath, FileFormat:=xlOpenXMLWorkbook
    Application.DisplayAlerts = True
    TrySaveXlsx = True
    Exit Function
EH:
    Application.DisplayAlerts = True
    TraceLog TRACE, "TrySaveXlsx ERROR: " & Err.Number & " - " & Err.Description & " | " & fullPath
    MsgBox "SaveAs fall (" & Err.Number & "):" & vbCrLf & fullPath & vbCrLf & Err.Description, vbExclamation
End Function

' Selecciona la hoja que realmente tiene los encabezados pedidos
Private Function SelectSheetByHeader(ByVal wb As Workbook, ParamArray headers()) As Worksheet
    Dim ws As Worksheet, data As Variant, nC As Long, hits As Long, need As Variant
    For Each ws In wb.Worksheets
        If ws.UsedRange.Rows.count > 0 And ws.UsedRange.Columns.count > 0 Then
            data = ws.UsedRange.Rows(1).Value2
            If IsArray(data) Then
                nC = UBound(data, 2): hits = 0
                For Each need In headers
                    If HIdxRow(ws.UsedRange.Value2, nC, 1, CStr(need)) > 0 Then hits = hits + 1
                Next need
                If hits = (UBound(headers) - LBound(headers) + 1) Then
                    Set SelectSheetByHeader = ws
                    Exit Function
                End If
            End If
        End If
    Next ws
End Function

Private Function HIdxRow(ByRef data As Variant, ByVal nC As Long, ByVal hdr As Long, ParamArray labels()) As Long
    Dim j As Long, lbl As Variant, head As String
    For j = 1 To nC
        head = LCase$(Trim$(CStr(data(hdr, j))))
        head = Replace(head, ChrW$(160), " ")
        For Each lbl In labels
            If head = LCase$(Trim$(CStr(lbl))) Then HIdxRow = j: Exit Function
        Next lbl
    Next j
End Function
'=== Filtros de Prestaciones ===
' PG=2 y SPG ? {51,55,57,59}
Public Function EsPrestacion(ByVal vPG As Variant, ByVal vSPG As Variant) As Boolean
    Dim pg As Long, spg As Long
    On Error Resume Next
    pg = CLng(NzD(vPG))
    spg = CLng(NzD(OnlyDigits(CStr(vSPG))))
    On Error GoTo 0
    If pg = 2 Then
        Select Case spg
            Case 51, 55, 57, 59
                EsPrestacion = True
        End Select
    End If
End Function

'=== Mes robusto (serial de Excel, ISO, dd/mm/aaaa, etc.) ===
Private Function TryGetDate(ByVal v As Variant) As Date
    On Error GoTo PARSE
    If IsDate(v) Then
        TryGetDate = CDate(v)
        Exit Function
    End If
    If IsNumeric(v) Then
        TryGetDate = DateSerial(1899, 12, 30) + CDbl(v)
        Exit Function
    End If
PARSE:
    On Error GoTo 0
    Dim s As String: s = TrimSafe(v)
    If Len(s) = 0 Then Exit Function
    s = Replace$(s, "T", " ")
    On Error Resume Next
    TryGetDate = CDate(s)
    If Err.Number = 0 And TryGetDate <> 0 Then
        On Error GoTo 0
        Exit Function
    End If
    Err.Clear
    Dim firstPart As String: firstPart = Split(s, " ")(0)
    Dim tokens() As String
    If InStr(firstPart, "/") > 0 Then
        tokens = Split(firstPart, "/")
        If UBound(tokens) >= 2 Then
            Dim d As Long, m As Long, y As Long
            d = CLng(val(tokens(0)))
            m = CLng(val(tokens(1)))
            y = CLng(val(tokens(2)))
            If y < 100 Then y = Prest_GetEjercicio()
            If d >= 1 And d <= 31 And m >= 1 And m <= 12 And y <> 0 Then
                TryGetDate = DateSerial(y, m, d)
                On Error GoTo 0
                Exit Function
            End If
        End If
    End If
    If InStr(firstPart, "-") > 0 Then
        tokens = Split(firstPart, "-")
        If UBound(tokens) >= 2 Then
            Dim y2 As Long, m2 As Long, d2 As Long
            y2 = CLng(val(tokens(0)))
            m2 = CLng(val(tokens(1)))
            d2 = CLng(val(tokens(2)))
            If y2 = 0 Then y2 = Prest_GetEjercicio()
            If d2 >= 1 And d2 <= 31 And m2 >= 1 And m2 <= 12 And y2 <> 0 Then
                TryGetDate = DateSerial(y2, m2, d2)
                On Error GoTo 0
                Exit Function
            End If
        End If
    End If
    On Error GoTo 0
End Function

Private Function MesDe(ByVal v As Variant) As Long
    On Error GoTo Fallback
    ' Serial de Excel
    If IsNumeric(v) Then
        MesDe = Month(DateSerial(1899, 12, 30) + CDbl(v))
        Exit Function
    End If
    ' Fechas nativas / strings comunes
    If IsDate(v) Then
        MesDe = Month(CDate(v))
        Exit Function
    End If
Fallback:
    Dim s As String, p() As String
    s = Trim$(CStr(v))
    If Len(s) = 0 Then MesDe = 0: Exit Function
    s = Replace(s, "T", " ") ' ISO
    ' dd/mm/aaaa
    If InStr(s, "/") > 0 Then
        p = Split(s, "/"): If UBound(p) >= 1 Then MesDe = val(p(1)): Exit Function
    End If
    ' aaaa-mm-dd (y variantes con hora)
    If InStr(s, "-") > 0 Then
        p = Split(Split(s, " ")(0), "-"): If UBound(p) >= 1 Then MesDe = val(p(1)): Exit Function
    End If
    MesDe = 0
End Function

' ===== Wrappers de compatibilidad =====
Public Sub Paso5_CargarEjecuciones_v1(ByVal ws As Worksheet, ByRef dicDatos As Object, _
                                      ByRef mesesConDatos As Long, ByRef contUsados As Long, _
                                      ByRef contIgnorados As Long)
    Dim mesCorte As Long, procesarInactivas As Boolean
    Dim dicCodig As Object
    GetPanelParams_Prest mesCorte, procesarInactivas
    Set dicCodig = GetCodiguera()
    Paso5_CargarEjecuciones ws, dicDatos, mesesConDatos, contUsados, contIgnorados, mesCorte, procesarInactivas, dicCodig
End Sub

Public Sub Paso4_CargarAsignados_v1(ByVal ws As Worksheet, ByRef dicDatos As Object, _
                                    ByRef contUsados As Long, ByRef contIgnorados As Long)
    Dim mesCorte As Long, procesarInactivas As Boolean
    Dim dicCodig As Object
    GetPanelParams_Prest mesCorte, procesarInactivas
    Set dicCodig = GetCodiguera()
    Paso4_CargarAsignados ws, dicDatos, contUsados, contIgnorados, procesarInactivas, dicCodig
End Sub

' ===== Helpers para rutas =====
Private Function GetNameValueSafe(ByVal nm As String) As String
    On Error Resume Next
    GetNameValueSafe = CStr(ThisWorkbook.names(nm).RefersToRange.value)
    On Error GoTo 0
End Function

Public Function RutaAlias(ByVal key As String) As String
    Dim normKey As String: normKey = NormalizeAliasKey(key)
    Dim v As String

    ' 1) Intentar por Nombre definido igual a la clave
    v = GetNameValueSafe(key)
    If Len(v) = 0 And key <> normKey Then

        v = GetNameValueSafe(normKey)

    End If



    ' 2) Compatibilidad con claves usadas en el proyecto (Names antiguos)

    If Len(v) = 0 Then

        Select Case normKey

            Case "compromisosdir":           v = GetNameValueSafe("CompromisosDir")

            Case "cupo_cajaschicas":         v = GetNameValueSafe("Cupo_CajasChicas")

            Case "cupo_loc_sueldos":        v = GetNameValueSafe("Cupo_Loc_Sueldos")

            Case "cupo_destajos":            v = GetNameValueSafe("Cupo_Destajos")

            Case "codiguera_prestaciones":   v = GetNameValueSafe("Codiguera_Prestaciones")

            Case "asignadosdir":             v = GetNameValueSafe("AsignadosDir")

            Case "ejecucionesdir":           v = GetNameValueSafe("EjecucionesDir")

        End Select

    End If



    ' 3) Alias internos basados en la carpeta BASE

    If Len(v) = 0 Then

        v = AliasPath(normKey)

    End If



    ' 4) Claves jerrquicas (por ejemplo "Cupos\Destajos\archivo.xlsx")

    If Len(v) = 0 And InStr(normKey, "\") > 0 Then

        Dim pos As Long, parentKey As String, rel As String, basePath As String

        pos = InStrRev(normKey, "\")

        Do While pos > 0 And Len(v) = 0

            parentKey = Left$(normKey, pos - 1)

            rel = Mid$(normKey, pos + 1)

            basePath = AliasPath(parentKey)

            If Len(basePath) > 0 Then

                v = CombinePathsStrict(basePath, rel)

            End If

            If Len(v) = 0 Then pos = InStrRev(normKey, "\", pos - 1)

        Loop

    End If


    If Len(v) = 0 Then
        LogAdd "WARN", "RutaAlias sin resolver", key, ""
    End If
    RutaAlias = v
End Function

' Marca si un registro est INACTIVO segn el texto de la columna Estado/Vigencia.
Private Function EsInactivoText(ByVal s As Variant) As Boolean
    On Error GoTo FIN
    If IsError(s) Or IsNull(s) Then GoTo FIN

    Dim t As String
    t = LCase$(Trim$(CStr(s)))

    ' normalizo tildes y signos comunes
    t = Replace(t, "", "a")
    t = Replace(t, "", "e")
    t = Replace(t, "", "i")
    t = Replace(t, "", "o")
    t = Replace(t, "", "u")
    t = Replace(t, ".", "")
    t = Replace(t, "_", " ")

    ' patrones frecuentes para inactivas
    If InStr(t, "inact") > 0 Then EsInactivoText = True: GoTo FIN   ' inactivo, inactiva, etc.
    If InStr(t, "baja") > 0 Then EsInactivoText = True: GoTo FIN
    If InStr(t, "no vig") > 0 Then EsInactivoText = True: GoTo FIN  ' no vigente / no vig.
    If InStr(t, "novig") > 0 Then EsInactivoText = True: GoTo FIN
    If InStr(t, "desactiv") > 0 Then EsInactivoText = True: GoTo FIN

FIN:
End Function
Private Function CanonKey(ByVal k As Variant) As String
    CanonKey = Prest_CanonizeKeyString(k)
End Function

Private Function CanonKey_ZerosForMatch(ByVal k As String) As String
    CanonKey_ZerosForMatch = CanonKey(k)
End Function

Private Function KeyFromLevels(ByVal n1 As Variant, ByVal n2 As Variant, ByVal n3 As Variant, ByVal n4 As Variant, ByVal n5 As Variant) As String
KeyFromLevels = CStr(n1) & LEVEL_KEY_SEP & CStr(n2) & LEVEL_KEY_SEP & CStr(n3) & LEVEL_KEY_SEP & CStr(n4) & LEVEL_KEY_SEP & CStr(n5)
End Function

Private Function Prev_LoadPrevExecByNiv_Agg(ByVal ruta As String, ByVal mesSel As Long, ByVal anioPrev As Long, ByVal dicCodig As Object) As Object
    Dim wb As Workbook, ws As Worksheet
    Dim data As Variant
    Dim nR As Long, nC As Long, r As Long
    Dim cFecVal As Long, cImp As Long
    Dim cFinac As Long, cDerF As Long, cPG As Long, cSpg As Long
    Dim cProy As Long, cRubro As Long, cRAux As Long, cUE As Long
    Dim cObra As Long, cDerObra As Long, cServ As Long, cSniip As Long
    Dim m As Long, y As Long
    Dim clave As String, kc As String, kc0 As String
    Dim niveles As Variant, keyN As String
    Dim importeMN As Double
    Dim res As Object

    Set res = CreateObject("Scripting.Dictionary")
    If mesSel < 1 Or mesSel > 12 Then mesSel = 12

    On Error GoTo EH
    Set wb = Application.Workbooks.Open(fileName:=ruta, readOnly:=True)

    For Each ws In wb.Worksheets
        On Error Resume Next
        data = ws.UsedRange.Value2
        On Error GoTo 0
        If IsEmpty(data) Then GoTo NextWS

        nR = UBound(data, 1)
        nC = UBound(data, 2)
        If nR < 2 Then GoTo NextWS

        cFecVal = HIdx(data, nC, "Fecha valor", "Fecha Valor", "Fecha de valor")
        cImp = HIdx(data, nC, "Importe moneda nacional", "Importe en moneda nacional", "Importe MN", "Importe")
        cFinac = HIdx(data, nC, "Finac Codigo numerico", "Finac")
        cDerF = HIdx(data, nC, "Der-F Codigo numerico", "Der-F", "Der F")
        cPG = HIdx(data, nC, "PG Codigo numerico", "PG")
        cSpg = HIdx(data, nC, "Spg Codigo numerico", "Spg")
        cProy = HIdx(data, nC, "Proyecto", "Proy")
        cRubro = HIdx(data, nC, "Rubro Codigo numerico", "Rubro")
        cRAux = HIdx(data, nC, "R. Aux Codigo numerico", "R. Aux", "R.Aux")
        cUE = HIdx(data, nC, "UE Codigo numerico", "UE Cod num", "UE", "Unidad ejecutora")
        cObra = HIdx(data, nC, "Obra Codigo numerico", "Obra")
        cDerObra = HIdx(data, nC, "Der. Obra Codigo numerico", "Der. Obra", "Der Obra")
        cServ = HIdx(data, nC, "Serv Codigo numerico", "Serv")
        cSniip = HIdx(data, nC, "SNIP Codigo numerico", "SNIIP", "SNIP")

        If cFecVal = 0 Or cImp = 0 Or cPG = 0 Or cSpg = 0 Then GoTo NextWS

        For r = 2 To nR
            m = TryMonth(data(r, cFecVal))
            y = TryYear(data(r, cFecVal))
            If m = mesSel And y = anioPrev Then
                importeMN = NzD(data(r, cImp))
                If importeMN <> 0 Then
                    clave = BuildKeyPrest( _
                        data(r, cFinac), data(r, cDerF), data(r, cPG), data(r, cSpg), _
                        data(r, cProy), data(r, cRubro), data(r, cRAux), data(r, cUE), _
                        data(r, cObra), data(r, cDerObra), data(r, cServ), data(r, cSniip))

                    kc = CanonKey(clave)
                    If dicCodig.Exists(kc) Then
                        niveles = dicCodig(kc)
                    Else
                        kc0 = CanonKey_ZerosForMatch(clave)
                        If dicCodig.Exists(kc0) Then
                            niveles = dicCodig(kc0)
                        Else
                            GoTo ContinueRow
                        End If
                    End If

                    If Not CodigueraRecordDebeIncluir(niveles) Then GoTo ContinueRow

                    keyN = KeyFromLevels(niveles(0), niveles(1), niveles(2), niveles(3), niveles(4))

                    If res.Exists(keyN) Then
                        res(keyN) = NzD(res(keyN)) + importeMN
                    Else
                        res(keyN) = importeMN
                    End If
                End If
            End If
ContinueRow:
        Next r
NextWS:
    Next ws

    wb.Close saveChanges:=False
    Set Prev_LoadPrevExecByNiv_Agg = res
    Exit Function

EH:
    On Error Resume Next
    If Not wb Is Nothing Then wb.Close saveChanges:=False
    Set Prev_LoadPrevExecByNiv_Agg = res
End Function
' === Helpers de fecha: TryYear / TryMonth ===
Private Function TryYear(ByVal v As Variant) As Long
    On Error GoTo salir
    If IsDate(v) Then
        TryYear = Year(CDate(v))
        Exit Function
    End If
    If IsNumeric(v) Then
        TryYear = Year(CDate(CDbl(v)))      ' maneja seriales de Excel
        Exit Function
    End If

    Dim s As String, parts() As String
    s = Trim$(CStr(v))
    If LenB(s) = 0 Then GoTo salir
    s = Replace(s, "T", " ")
    s = Replace(s, ".", "/")
    s = Replace(s, "-", "/")
    parts = Split(s, "/")
    If UBound(parts) >= 2 Then
        ' Formatos tpicos: YYYY/MM/DD, DD/MM/YYYY, MM/DD/YYYY
        If Len(parts(0)) = 4 Then
            TryYear = val(parts(0))         ' YYYY/MM/DD
        ElseIf Len(parts(2)) = 4 Then
            TryYear = val(parts(2))         ' DD/MM/YYYY o MM/DD/YYYY
        ElseIf val(parts(0)) > 31 Then
            TryYear = val(parts(0))         ' por si viene Y/M/D sin 4 dgitos
        Else
            TryYear = val(parts(2))
        End If
    End If
salir:
End Function

Private Function TryMonth(ByVal v As Variant) As Long
    ' 1) Fecha real
    If IsDate(v) Then
        TryMonth = Month(CDate(v))
        Exit Function
    End If

    ' 2) Serial de Excel (nmero)
    If IsNumeric(v) Then
        TryMonth = Month(CDate(CDbl(v)))
        Exit Function
    End If

    ' 3) Texto: admite / o -, 1 o 2 dgitos de mes, y posibles horas
    Dim s As String, parts() As String, m As Long
    s = Trim$(CStr(v))
    If LenB(s) = 0 Then Exit Function

    s = Replace(s, "T", " ")          ' ISO con T
    s = Replace(s, "/", "-")          ' normaliza separador
    parts = Split(s, "-")             ' YYYY-MM-DD o DD-MM-YYYY

    If UBound(parts) >= 1 Then
        ' En ambos casos el mes est en parts(1); Val lee hasta 1 no-numérico (corta la hora si viene)
        m = val(parts(1))
        If m >= 1 And m <= 12 Then TryMonth = m
    End If
End Function

Private Function Prev_LoadPrev_Unclassified_Monthly(ByVal ruta As String, ByVal anioPrev As Long, ByVal dicCodig As Object) As Object
    Dim wb As Workbook, ws As Worksheet
    Dim data As Variant
    Dim nR As Long, nC As Long, r As Long
    Dim cFecVal As Long, cImp As Long
    Dim cFinac As Long, cDerF As Long, cPG As Long, cSpg As Long
    Dim cProy As Long, cRubro As Long, cRAux As Long, cUE As Long
    Dim cObra As Long, cDerObra As Long, cServ As Long, cSniip As Long
    Dim m As Long, y As Long
    Dim clave As String, kc As String, kc0 As String
    Dim arr As Variant
    Dim res As Object
    Dim programa As Long, subprograma As Long
    Dim i As Long

    Set res = CreateObject("Scripting.Dictionary")

    On Error GoTo EH
    Set wb = Application.Workbooks.Open(fileName:=ruta, readOnly:=True)

    For Each ws In wb.Worksheets
        On Error Resume Next
        data = ws.UsedRange.Value2
        On Error GoTo 0
        If IsEmpty(data) Then GoTo NextWS

        nR = UBound(data, 1)
        nC = UBound(data, 2)
        If nR < 2 Then GoTo NextWS

        ' Mapear columnas (usa tus helpers HIdx)
        cFecVal = HIdx(data, nC, "Fecha valor", "Fecha Valor", "Fecha de valor")
        cImp = HIdx(data, nC, "Importe moneda nacional", "Importe en moneda nacional", "Importe MN", "Importe")
        cFinac = HIdx(data, nC, "Finac Codigo numerico", "Finac")
        cDerF = HIdx(data, nC, "Der-F Codigo numerico", "Der-F", "Der F")
        cPG = HIdx(data, nC, "PG Codigo numerico", "PG")
        cSpg = HIdx(data, nC, "Spg Codigo numerico", "Spg")
        cProy = HIdx(data, nC, "Proyecto", "Proy")
        cRubro = HIdx(data, nC, "Rubro Codigo numerico", "Rubro")
        cRAux = HIdx(data, nC, "R. Aux Codigo numerico", "R. Aux", "R.Aux")
        cUE = HIdx(data, nC, "UE Codigo numerico", "UE Cod num", "UE", "Unidad ejecutora")
        cObra = HIdx(data, nC, "Obra Codigo numerico", "Obra")
        cDerObra = HIdx(data, nC, "Der. Obra Codigo numerico", "Der. Obra", "Der Obra")
        cServ = HIdx(data, nC, "Serv Codigo numerico", "Serv")
        cSniip = HIdx(data, nC, "SNIP Codigo numerico", "SNIIP", "SNIP")

        If cFecVal = 0 Or cImp = 0 Or cPG = 0 Or cSpg = 0 Then GoTo NextWS

        For r = 2 To nR
            y = TryYear(data(r, cFecVal))
            If y = anioPrev Then
                m = TryMonth(data(r, cFecVal))
                If m >= 1 And m <= 12 Then

                    ' === Filtro Programa/Subprograma (ahora S, dentro del loop y con data vlida) ===
                    ' Val(CStr(...)) evita Type mismatch si viene como texto o vaco.
                    programa = val(CStr(data(r, cPG)))
                    subprograma = val(CStr(data(r, cSpg)))
                    If Not (programa = 2 And (subprograma = 51 Or subprograma = 55 Or subprograma = 57 Or subprograma = 59)) Then
                        GoTo ContinueRow
                    End If

                    ' Armar clave presupuestal y CanonKey
                    clave = BuildKeyPrest( _
                        data(r, cFinac), data(r, cDerF), data(r, cPG), data(r, cSpg), _
                        data(r, cProy), data(r, cRubro), data(r, cRAux), data(r, cUE), _
                        data(r, cObra), data(r, cDerObra), data(r, cServ), data(r, cSniip))
                    kc = CanonKey(clave)

                    ' Si CLASIFICA en la codiguera ? no la listamos en "sin clasificar"
                    If Not dicCodig Is Nothing Then
                        If dicCodig.Exists(kc) Then GoTo ContinueRow
                        kc0 = CanonKey_ZerosForMatch(clave)
                        If dicCodig.Exists(kc0) Then GoTo ContinueRow
                    End If

                    ' No clasifica ? acumular por kc (mensual)
                    If res.Exists(kc) Then
                        arr = res(kc)
                    Else
                        ReDim arr(0 To 13) ' arr(0)=Ejercicio, arr(1..12)=Ene..Dic
                        arr(0) = anioPrev
                        For i = 1 To 12: arr(i) = 0#: Next i
                    End If

                    arr(m) = NzD(arr(m)) + NzD(data(r, cImp))
                    res(kc) = arr
                End If
            End If
ContinueRow:
        Next r
NextWS:
    Next ws

    wb.Close saveChanges:=False
    Set Prev_LoadPrev_Unclassified_Monthly = res
    Exit Function

EH:
    On Error Resume Next
    If Not wb Is Nothing Then wb.Close saveChanges:=False
    Set Prev_LoadPrev_Unclassified_Monthly = res
End Function

Private Function EnsureSheetInBook(ByVal wb As Workbook, ByVal name As String) As Worksheet
    On Error Resume Next
    Set EnsureSheetInBook = wb.Worksheets(name)
    On Error GoTo 0
    If EnsureSheetInBook Is Nothing Then
        Set EnsureSheetInBook = wb.Worksheets.Add(After:=wb.Sheets(wb.Sheets.count))
        EnsureSheetInBook.name = name
    End If
End Function

Private Function LoadMonthly_AllCodes(ByVal ruta As String, ByVal anioFiltro As Long, ByVal dicCodig As Object) As Object
    Dim wb As Workbook, ws As Worksheet
    Dim data As Variant
    Dim nR As Long, nC As Long, r As Long
    Dim cFecVal As Long, cImp As Long
    Dim cFinac As Long, cDerF As Long, cPG As Long, cSpg As Long
    Dim cProy As Long, cRubro As Long, cRAux As Long, cUE As Long
    Dim cObra As Long, cDerObra As Long, cServ As Long, cSniip As Long
    Dim m As Long, y As Long, i As Long
    Dim clave As String, kc As String
    Dim arr As Variant
    Dim res As Object

    Set res = CreateObject("Scripting.Dictionary")

    On Error GoTo EH
    Set wb = Application.Workbooks.Open(fileName:=ruta, readOnly:=True)

    For Each ws In wb.Worksheets
        On Error Resume Next
        data = ws.UsedRange.Value2
        On Error GoTo 0
        If IsEmpty(data) Then GoTo NextWS

        nR = UBound(data, 1): nC = UBound(data, 2)
        If nR < 2 Then GoTo NextWS

        cFecVal = HIdx(data, nC, "Fecha valor", "Fecha Valor", "Fecha de valor")
        cImp = HIdx(data, nC, "Importe moneda nacional", "Importe en moneda nacional", "Importe MN", "Importe")
        cFinac = HIdx(data, nC, "Finac Codigo numerico", "Finac")
        cDerF = HIdx(data, nC, "Der-F Codigo numerico", "Der-F", "Der F")
        cPG = HIdx(data, nC, "PG Codigo numerico", "PG")
        cSpg = HIdx(data, nC, "Spg Codigo numerico", "Spg")
        cProy = HIdx(data, nC, "Proyecto", "Proy")
        cRubro = HIdx(data, nC, "Rubro Codigo numerico", "Rubro")
        cRAux = HIdx(data, nC, "R. Aux Codigo numerico", "R. Aux", "R.Aux")
        cUE = HIdx(data, nC, "UE Codigo numerico", "UE Cod num", "UE", "Unidad ejecutora")
        cObra = HIdx(data, nC, "Obra Codigo numerico", "Obra")
        cDerObra = HIdx(data, nC, "Der. Obra Codigo numerico", "Der. Obra", "Der Obra")
        cServ = HIdx(data, nC, "Serv Codigo numerico", "Serv")
        cSniip = HIdx(data, nC, "SNIP Codigo numerico", "SNIIP", "SNIP")

        If cFecVal = 0 Or cImp = 0 Then GoTo NextWS

        For r = 2 To nR
            y = TryYear(data(r, cFecVal))
            If y = anioFiltro Then
                m = TryMonth(data(r, cFecVal))
                If m >= 1 And m <= 12 Then
                    clave = BuildKeyPrest( _
                        data(r, cFinac), data(r, cDerF), data(r, cPG), data(r, cSpg), _
                        data(r, cProy), data(r, cRubro), data(r, cRAux), data(r, cUE), _
                        data(r, cObra), data(r, cDerObra), data(r, cServ), data(r, cSniip))
                    kc = CanonKey(clave)

                    If Not CodigueraDebeIncluir(dicCodig, kc) Then GoTo ContinueRow

                    If res.Exists(kc) Then
                        arr = res(kc)
                    Else
                        ReDim arr(0 To 13) ' (0)=Ejercicio, (1..12)=Ene..Dic
                        arr(0) = anioFiltro
                        For i = 1 To 12: arr(i) = 0#: Next i
                    End If

                    arr(m) = NzD(arr(m)) + NzD(data(r, cImp))
                    res(kc) = arr
ContinueRow:
                End If
            End If
        Next r
NextWS:
    Next ws

    wb.Close saveChanges:=False
    Set LoadMonthly_AllCodes = res
    Exit Function

EH:
    On Error Resume Next
    If Not wb Is Nothing Then wb.Close saveChanges:=False
    Set LoadMonthly_AllCodes = res
End Function

Private Function Load_Unclassified_Monthly(ByVal ruta As String, ByVal anioFiltro As Long, ByVal dicCodig As Object) As Object
    Dim wb As Workbook, ws As Worksheet
    Dim data As Variant
    Dim nR As Long, nC As Long, r As Long
    Dim cFecVal As Long, cImp As Long
    Dim cFinac As Long, cDerF As Long, cPG As Long, cSpg As Long
    Dim cProy As Long, cRubro As Long, cRAux As Long, cUE As Long
    Dim cObra As Long, cDerObra As Long, cServ As Long, cSniip As Long
    Dim m As Long, y As Long, i As Long
    Dim clave As String, kc As String, kc0 As String
    Dim arr As Variant
    Dim res As Object
    Dim programa As Long, subprograma As Long

    Set res = CreateObject("Scripting.Dictionary")

    On Error GoTo EH
    Set wb = Application.Workbooks.Open(fileName:=ruta, readOnly:=True)

    For Each ws In wb.Worksheets
        On Error Resume Next
        data = ws.UsedRange.Value2
        On Error GoTo 0
        If IsEmpty(data) Then GoTo NextWS

        nR = UBound(data, 1): nC = UBound(data, 2)
        If nR < 2 Then GoTo NextWS

        cFecVal = HIdx(data, nC, "Fecha valor", "Fecha Valor", "Fecha de valor")
        cImp = HIdx(data, nC, "Importe moneda nacional", "Importe en moneda nacional", "Importe MN", "Importe")
        cFinac = HIdx(data, nC, "Finac Codigo numerico", "Finac")
        cDerF = HIdx(data, nC, "Der-F Codigo numerico", "Der-F", "Der F")
        cPG = HIdx(data, nC, "PG Codigo numerico", "PG")
        cSpg = HIdx(data, nC, "Spg Codigo numerico", "Spg")
        cProy = HIdx(data, nC, "Proyecto", "Proy")
        cRubro = HIdx(data, nC, "Rubro Codigo numerico", "Rubro")
        cRAux = HIdx(data, nC, "R. Aux Codigo numerico", "R. Aux", "R.Aux")
        cUE = HIdx(data, nC, "UE Codigo numerico", "UE Cod num", "UE", "Unidad ejecutora")
        cObra = HIdx(data, nC, "Obra Codigo numerico", "Obra")
        cDerObra = HIdx(data, nC, "Der. Obra Codigo numerico", "Der. Obra", "Der Obra")
        cServ = HIdx(data, nC, "Serv Codigo numerico", "Serv")
        cSniip = HIdx(data, nC, "SNIP Codigo numerico", "SNIIP", "SNIP")

        If cFecVal = 0 Or cImp = 0 Or cPG = 0 Or cSpg = 0 Then GoTo NextWS

        For r = 2 To nR
            y = TryYear(data(r, cFecVal))
            If y = anioFiltro Then
                m = TryMonth(data(r, cFecVal))
                If m >= 1 And m <= 12 Then
                    ' Filtro Programa/Subprograma
                    programa = val(CStr(data(r, cPG)))
                    subprograma = val(CStr(data(r, cSpg)))
                    If Not (programa = 2 And (subprograma = 51 Or subprograma = 55 Or subprograma = 57 Or subprograma = 59)) Then
                        GoTo ContinueRow
                    End If

                    ' CanonKey de la clave presupuestal
                    clave = BuildKeyPrest( _
                        data(r, cFinac), data(r, cDerF), data(r, cPG), data(r, cSpg), _
                        data(r, cProy), data(r, cRubro), data(r, cRAux), data(r, cUE), _
                        data(r, cObra), data(r, cDerObra), data(r, cServ), data(r, cSniip))
                    kc = CanonKey(clave)

                    ' Si clasifica ? no va a "sin clasificar"
                    If Not dicCodig Is Nothing Then
                        If dicCodig.Exists(kc) Then GoTo ContinueRow
                        kc0 = CanonKey_ZerosForMatch(clave)
                        If dicCodig.Exists(kc0) Then GoTo ContinueRow
                    End If

                    ' Acumular mensual por kc
                    If res.Exists(kc) Then
                        arr = res(kc)
                    Else
                        ReDim arr(0 To 13): arr(0) = anioFiltro
                        For i = 1 To 12: arr(i) = 0#: Next i
                    End If
                    arr(m) = NzD(arr(m)) + NzD(data(r, cImp))
                    res(kc) = arr
                End If
            End If
ContinueRow:
        Next r
NextWS:
    Next ws

    wb.Close saveChanges:=False
    Set Load_Unclassified_Monthly = res
    Exit Function

EH:
    On Error Resume Next
    If Not wb Is Nothing Then wb.Close saveChanges:=False
    Set Load_Unclassified_Monthly = res
End Function
