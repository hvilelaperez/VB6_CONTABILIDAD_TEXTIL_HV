VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Begin VB.Form frmShowLineasCuentaContable 
   Caption         =   "Detalle de Cuenta Contable"
   ClientHeight    =   8010
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   12090
   LinkTopic       =   "Form1"
   ScaleHeight     =   8010
   ScaleWidth      =   12090
   StartUpPosition =   1  'CenterOwner
   Begin VB.TextBox txtTotalAbonosDolares 
      Alignment       =   1  'Right Justify
      Height          =   285
      Left            =   9570
      TabIndex        =   5
      Top             =   7290
      Width           =   1140
   End
   Begin VB.TextBox txtTotalCargosDolares 
      Alignment       =   1  'Right Justify
      Height          =   285
      Left            =   7350
      TabIndex        =   4
      Top             =   7290
      Width           =   1140
   End
   Begin VB.TextBox txtTotalAbonosSoles 
      Alignment       =   1  'Right Justify
      Height          =   285
      Left            =   5085
      TabIndex        =   3
      Top             =   7290
      Width           =   1140
   End
   Begin VB.TextBox txtTotalCargosSoles 
      Alignment       =   1  'Right Justify
      Height          =   285
      Left            =   2850
      TabIndex        =   2
      Top             =   7290
      Width           =   1140
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   7095
      Left            =   15
      TabIndex        =   0
      Top             =   45
      Width           =   10770
      _ExtentX        =   18997
      _ExtentY        =   12515
      Version         =   "2.0"
      AutomaticSort   =   -1  'True
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      MethodHoldFields=   -1  'True
      Options         =   8
      RecordsetType   =   1
      AllowEdit       =   0   'False
      GroupByBoxVisible=   0   'False
      ImageCount      =   1
      ImagePicture1   =   "frmShowLineasCuentaContable.frx":0000
      DataMode        =   1
      ColumnHeaderHeight=   285
      ColumnsCount    =   4
      Column(1)       =   "frmShowLineasCuentaContable.frx":0352
      Column(2)       =   "frmShowLineasCuentaContable.frx":041A
      Column(3)       =   "frmShowLineasCuentaContable.frx":04BE
      Column(4)       =   "frmShowLineasCuentaContable.frx":0562
      FormatStylesCount=   8
      FormatStyle(1)  =   "frmShowLineasCuentaContable.frx":063E
      FormatStyle(2)  =   "frmShowLineasCuentaContable.frx":0776
      FormatStyle(3)  =   "frmShowLineasCuentaContable.frx":0826
      FormatStyle(4)  =   "frmShowLineasCuentaContable.frx":08DA
      FormatStyle(5)  =   "frmShowLineasCuentaContable.frx":09B2
      FormatStyle(6)  =   "frmShowLineasCuentaContable.frx":0A6A
      FormatStyle(7)  =   "frmShowLineasCuentaContable.frx":0B4A
      FormatStyle(8)  =   "frmShowLineasCuentaContable.frx":1002
      ImageCount      =   1
      ImagePicture(1) =   "frmShowLineasCuentaContable.frx":144E
      PrinterProperties=   "frmShowLineasCuentaContable.frx":17A0
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   2370
      Left            =   10890
      TabIndex        =   1
      Top             =   15
      Width           =   1140
      _ExtentX        =   2011
      _ExtentY        =   4180
      Custom          =   $"frmShowLineasCuentaContable.frx":1978
      Orientacion     =   1
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1100
      ControlHeigth   =   550
      ControlSeparator=   50
   End
   Begin VB.Label Label15 
      Caption         =   "Total Abonos USD"
      Height          =   375
      Left            =   8565
      TabIndex        =   9
      Top             =   7275
      Width           =   975
   End
   Begin VB.Label Label14 
      Caption         =   "Total Cargos USD"
      Height          =   420
      Left            =   6300
      TabIndex        =   8
      Top             =   7275
      Width           =   975
   End
   Begin VB.Label Label13 
      Caption         =   "Total Abonos Soles"
      Height          =   495
      Left            =   4035
      TabIndex        =   7
      Top             =   7275
      Width           =   990
   End
   Begin VB.Label Label12 
      Caption         =   "Total Cargos Soles"
      Height          =   390
      Left            =   1800
      TabIndex        =   6
      Top             =   7275
      Width           =   930
   End
End
Attribute VB_Name = "frmShowLineasCuentaContable"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public sCod_TipoDiario As String
Public sDes_Tipodiario As String

Public sANO As String
Public speriodo As String
Public dRegistro As Long
Public sCod_Ctacont As String
Public sDes_CtaCont As String

Public SRUC As String
Public sCod_CenCosto As String
Public sOpcion As String

Public vCod_Moneda As String, vDes_Moneda As String
Dim strSQL As String

Public Function Buscar() As Boolean
On Error GoTo errores
Dim sSQL As String
Dim vBookmark As Variant
sSQL = "CN_MUESTRA_LINEAS_DE_MOVIMIENTOS '$','$','$','$',$,'$','$','$','$'"
sSQL = VBsprintf(sSQL, sOpcion, sCod_TipoDiario, sANO, speriodo, dRegistro, sCod_Ctacont, SRUC, sCod_CenCosto, vusu)

vBookmark = GridEX1.Row
GridEX1.ClearFields

txtTotalCargosSoles.Text = 0
txtTotalAbonosSoles.Text = 0
txtTotalCargosDolares.Text = 0
txtTotalAbonosDolares.Text = 0


Set GridEX1.ADORecordset = CargarRecordSetDesconectado(sSQL, cCONNECT)

GridEX1.Row = vBookmark
GridEX1.ContinuousScroll = True

ConfigurarGrid


If GridEX1.RowCount > 0 Then
    txtTotalCargosSoles.Text = Format(GridEX1.Value(GridEX1.Columns("TOT_DEBE_SOLES").Index), "###,###,###.00")
    txtTotalAbonosSoles.Text = Format(GridEX1.Value(GridEX1.Columns("TOT_HABER_SOLES").Index), "###,###,###.00")
    txtTotalCargosDolares.Text = Format(GridEX1.Value(GridEX1.Columns("TOT_DEBE_DOLARES").Index), "###,###,###.00")
    txtTotalAbonosDolares.Text = Format(GridEX1.Value(GridEX1.Columns("TOT_HABER_DOLARES").Index), "###,###,###.00")
End If

GridEX1.FrozenColumns = 2
Exit Function

errores:
    errores err.Number
End Function

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "VERASIENTO"
            If GridEX1.RowCount = 0 Then Exit Sub
            Load frmShowConsultaMovim
            frmShowConsultaMovim.TxtCod_TipoDiario = GridEX1.Value(GridEX1.Columns("COD_TIPODIARIO").Index)
            frmShowConsultaMovim.txtAno = GridEX1.Value(GridEX1.Columns("ANO").Index)
            frmShowConsultaMovim.txtPeriodo = GridEX1.Value(GridEX1.Columns("PERIODO").Index)
            frmShowConsultaMovim.txtCuenta = GridEX1.Value(GridEX1.Columns("COD_CTACONT").Index)
            frmShowConsultaMovim.TxtNum_Registro = GridEX1.Value(GridEX1.Columns("NUM_REGISTRO").Index)
            frmShowConsultaMovim.fraDatos.Visible = False
            frmShowConsultaMovim.WindowState = 0
            frmShowConsultaMovim.sOpcion = "1"
            frmShowConsultaMovim.Buscar
            frmShowConsultaMovim.fraMovim.Top = frmShowConsultaMovim.fraDatos.Top
            frmShowConsultaMovim.FunctButt1.Top = frmShowConsultaMovim.fraDatos.Top
            frmShowConsultaMovim.FunctButt1.ChangeProperty "ENABLED", 0, False
            frmShowConsultaMovim.FunctButt1.ChangeProperty "ENABLED", 1, False
            frmShowConsultaMovim.FunctButt1.ChangeProperty "ENABLED", 2, False
            frmShowConsultaMovim.Show vbModal
            Set frmShowConsultaMovim = Nothing
        Case "MAYOR"
            Imprimir_Mayor
        Case "IMPRIMIR"
            Imprimir
        Case "SALIR"
            Unload Me
    End Select
End Sub

Private Sub GridEX1_DblClick()
    Dim i As Integer
    For i = 1 To GridEX1.Columns.Count
        Debug.Print GridEX1.Name & ".Columns(" & Chr(34) & GridEX1.Columns(i).Key & Chr(34) & ").width = " & CStr(GridEX1.Columns(i).Width)
    Next
    
    For i = 1 To GridEX1.Columns.Count
        Debug.Print GridEX1.Name & ".Columns(" & Chr(34) & GridEX1.Columns(i).Key & Chr(34) & ").CAPTION = " & Chr(34) & CStr(GridEX1.Columns(i).Key) & Chr(34)
    Next
End Sub

Private Sub ConfigurarGrid()
GridEX1.Columns("Cod_TipoDiario").Width = 300
GridEX1.Columns("Des_TipoDiario").Width = 135
GridEX1.Columns("Ano").Visible = False
GridEX1.Columns("Periodo").Width = 285
GridEX1.Columns("Num_Registro").Width = 555
GridEX1.Columns("Secuencia").Width = 540
GridEX1.Columns("Fec_Transaccion").Width = 1065
GridEX1.Columns("Cod_CtaCont").Width = 0
GridEX1.Columns("Des_CtaCont").Width = 0
GridEX1.Columns("Flg_DebeHaber").Width = 360
GridEX1.Columns("Imp_Debe_Soles").Width = 1140
GridEX1.Columns("Imp_Haber_Soles").Width = 1050
GridEX1.Columns("Imp_Debe_Dolares").Width = 960
GridEX1.Columns("Imp_Haber_Dolares").Width = 1065
GridEX1.Columns("Imp_Otros").Width = 915
GridEX1.Columns("Cod_TipDoc").Width = 375
GridEX1.Columns("Ser_Docum").Width = 510
GridEX1.Columns("Num_Docum").Width = 1755
GridEX1.Columns("Analisis").Width = 1500
GridEX1.Columns("Cod_TipAnex").Width = 360
GridEX1.Columns("Cod_Anxo").Width = 585
GridEX1.Columns("Glosa").Width = 2895
GridEX1.Columns("Tipo_Cambio").Width = 915
GridEX1.Columns("Tipo_Cambio_Otros").Width = 930
GridEX1.Columns("Num_Transaccion").Width = 855
GridEX1.Columns("COD_MONEDA").Width = 510
GridEX1.Columns("NOM_MONEDA").Width = 1290
GridEX1.Columns("COD_MONEDA_ASOCIADA").Width = 2160
GridEX1.Columns("NOM_MONEDA_DOCUM").Width = 1500
GridEX1.Columns("Cod_TipoDiario").Caption = "Cod_TipoDiario"
GridEX1.Columns("Des_TipoDiario").Caption = "Des_TipoDiario"
GridEX1.Columns("Ano").Caption = "Ano"
GridEX1.Columns("Periodo").Caption = "Periodo"
GridEX1.Columns("Num_Registro").Caption = "Num_Registro"
GridEX1.Columns("Secuencia").Caption = "Secuencia"
GridEX1.Columns("Fec_Transaccion").Caption = "Fec_Transaccion"
GridEX1.Columns("Cod_CtaCont").Caption = "Cod_CtaCont"
GridEX1.Columns("Des_CtaCont").Caption = "Des_CtaCont"
GridEX1.Columns("Flg_DebeHaber").Caption = "Flg_DebeHaber"
GridEX1.Columns("Imp_Debe_Soles").Caption = "Imp_Debe_Soles"
GridEX1.Columns("Imp_Haber_Soles").Caption = "Imp_Haber_Soles"
GridEX1.Columns("Imp_Debe_Dolares").Caption = "Imp_Debe_Dolares"
GridEX1.Columns("Imp_Haber_Dolares").Caption = "Imp_Haber_Dolares"
GridEX1.Columns("Imp_Otros").Caption = "Imp_Otros"
GridEX1.Columns("Cod_TipDoc").Caption = "Cod_TipDoc"
GridEX1.Columns("Ser_Docum").Caption = "Ser_Docum"
GridEX1.Columns("Num_Docum").Caption = "Num_Docum"
GridEX1.Columns("Analisis").Caption = "Analisis"
GridEX1.Columns("Cod_TipAnex").Caption = "Cod_TipAnex"
GridEX1.Columns("Cod_Anxo").Caption = "Cod_Anxo"
GridEX1.Columns("Glosa").Caption = "Glosa"
GridEX1.Columns("Tipo_Cambio").Caption = "Tipo_Cambio"
GridEX1.Columns("Tipo_Cambio_Otros").Caption = "Tipo_Cambio_Otros"
GridEX1.Columns("Num_Transaccion").Caption = "Num_Transaccion"
GridEX1.Columns("COD_MONEDA").Caption = "COD_MONEDA"
GridEX1.Columns("NOM_MONEDA").Caption = "NOM_MONEDA"
GridEX1.Columns("COD_MONEDA_ASOCIADA").Caption = "COD_MONEDA_ASOCIADA"
GridEX1.Columns("NOM_MONEDA_DOCUM").Caption = "NOM_MONEDA_DOCUM"

End Sub

Private Sub Imprimir()
Dim iResp As Integer
    
    iResp = MsgBox("Desea Imprimir en MicrosoftExcel?", vbYesNo + vbQuestion, "Imprimir Listado")
    If iResp = vbYes Then
        listadoExcel
    Else
        listadoOpenOffice
    End If
End Sub

Private Sub listadoExcel()
'ByVal Reg As ADODB.Recordset, Conexion As String, sPeriodo As String, sSubdiario As String, sCuenta As String
On Error GoTo hand
Dim oo As Object
Dim Ruta As String
Dim sRuta_Logo As String
    
    sRuta_Logo = DevuelveCampo("SELECT Des_Empresa FROM SEGURIDAD..SEG_EMPRESAS WHERE COD_EMPRESA='" & vemp & "'", cCONNECT)
    
    Ruta = vRuta & "\RptLineaDetalleMovimiento.xlt"
    
    Set oo = CreateObject("excel.application")
    oo.workbooks.Open Ruta
    oo.Visible = True
    oo.DisplayAlerts = False
    
    oo.run "Reporte", GridEX1.ADORecordset, cCONNECT, sANO & "/" & speriodo, sCod_TipoDiario & " " & RTrim(sDes_Tipodiario), sCod_Ctacont & " " & RTrim(sDes_CtaCont), sRuta_Logo
    Set oo = Nothing
Exit Sub
hand:
    ErrorHandler err, "GeneraReportes"
    Set oo = Nothing
End Sub

Private Sub listadoOpenOffice()
'ByVal Reg As ADODB.Recordset, Conexion As String, sPeriodo As String, sSubdiario As String, sCuenta As String
On Error GoTo hand
Dim oo As Object
Dim Ruta As String
Dim strSQL As String
Dim sRuta_Logo As String
    
    sRuta_Logo = DevuelveCampo("SELECT Des_Empresa FROM SEGURIDAD..SEG_EMPRESAS WHERE COD_EMPRESA='" & vemp & "'", cCONNECT)
    
    strSQL = "EXEC CN_MUESTRA_LINEAS_DE_MOVIMIENTOS '$','$','$','$',$,'$','$','$','$'"
    strSQL = VBsprintf(strSQL, sOpcion, sCod_TipoDiario, sANO, speriodo, dRegistro, sCod_Ctacont, SRUC, sCod_CenCosto, vusu)
    
    Ruta = vRuta & "\RptLineaDetalleMovimiento.OTS"
    Set oo = CreateObject("ooBusiness.Calc")
    oo.OfficeTemplateSheet = Ruta
    oo.OfficeDocumentSheet = Replace(Ruta, ".OTS", Format(Now, "YYYYMMDDHHMMSSMM") & ".ods")
    oo.MacroLibraryName = "Library1"
    oo.MacroModuleName = "Module1"
    oo.MacroName = "Reporte"
    
    oo.run strSQL, cCONNECT, sANO & "/" & speriodo, sCod_TipoDiario & " " & RTrim(sDes_Tipodiario), sCod_Ctacont & " " & RTrim(sDes_CtaCont), sRuta_Logo
    Set oo = Nothing
Exit Sub
hand:
    ErrorHandler err, "GeneraReportes"
    Set oo = Nothing
End Sub


Sub Imprimir_Mayor()
Dim iResp As Integer
    
    iResp = MsgBox("Desea Imprimir en Microsoft Excel?", vbQuestion + vbYesNo, "Imprimir Diario Auxiliar")
    If iResp = vbYes Then
        imprimirExcel
    Else
        ImprimirOpenOffice
    End If
End Sub

Private Sub imprimirExcel()
On Error GoTo errMayor
Dim vOpcion As String
Dim oo As Object
    
    Set oo = CreateObject("excel.application")
    
    vOpcion = "2"
    
    strSQL = "CN_GENERA_REPORTE_MAYOR_AUXILIAR '" & sANO & "','" & speriodo & "','" & sCod_Ctacont & "','" & sCod_Ctacont & "','SOL','" & vOpcion & "','" & sCod_Ctacont & "'"
    oo.workbooks.Open vRuta & "\RptMayorAuxiliar.xlt"
    
    Dim sRutaLogo As String
    Dim strSQLXX As String
    strSQLXX = "SELECT Ruta_Logo From SEGURIDAD..SEG_EMPRESAS WHERE Cod_Empresa = '" & vemp & "'"
    sRutaLogo = DevuelveCampo(strSQLXX, cCONNECT)
    sRutaLogo = CStr(IIf(IsNull(sRutaLogo), "", sRutaLogo))
    
    oo.Visible = True
    oo.run "Reporte", sANO, speriodo, vCod_Moneda & "-" & vDes_Moneda, sCod_Ctacont & "-" & sDes_CtaCont, sCod_Ctacont & "-" & sDes_CtaCont, strSQL, cCONNECT, 1, 0, 70, sRutaLogo
    Set oo = Nothing
    
Exit Sub
errMayor:
    MsgBox err.Description, vbCritical, "Imprimir Mayor en pantalla"
End Sub

Private Sub ImprimirOpenOffice()
On Error GoTo errMayor
Dim vOpcion As String, sRutaOTS As String
Dim oo As Object
    
    vOpcion = "2"
    
    strSQL = "CN_GENERA_REPORTE_MAYOR_AUXILIAR '" & sANO & "','" & speriodo & "','" & sCod_Ctacont & "','" & sCod_Ctacont & "','SOL','" & vOpcion & "','" & sCod_Ctacont & "'"
    
    Dim sRutaLogo As String
    Dim strSQLXX As String
    strSQLXX = "SELECT Ruta_Logo From SEGURIDAD..SEG_EMPRESAS WHERE Cod_Empresa = '" & vemp & "'"
    sRutaLogo = DevuelveCampo(strSQLXX, cCONNECT)
    sRutaLogo = CStr(IIf(IsNull(sRutaLogo), "", sRutaLogo))
    
    sRutaOTS = vRuta & "\RptMayorAuxiliar.OTS"
    Set oo = CreateObject("ooBusiness.Calc")
    oo.OfficeTemplateSheet = sRutaOTS
    oo.OfficeDocumentSheet = Replace(sRutaOTS, ".OTS", Format(Now, "YYYYMMDDHHMMSSMM") & ".ods")
    oo.MacroLibraryName = "Library1"
    oo.MacroModuleName = "Module1"
    oo.MacroName = "Reporte"
    
    oo.run sANO, speriodo, vCod_Moneda & "-" & vDes_Moneda, sCod_Ctacont & "-" & sDes_CtaCont, sCod_Ctacont & "-" & sDes_CtaCont, strSQL, cCONNECT, 1, 0, 70, sRutaLogo
    Set oo = Nothing
    
Exit Sub
errMayor:
    MsgBox err.Description, vbCritical, "Imprimir Mayor en pantalla"
End Sub

