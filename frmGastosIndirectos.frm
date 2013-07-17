VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Begin VB.Form frmGastosIndirectos 
   Caption         =   "Análisis de Gastos de Fabricación"
   ClientHeight    =   7020
   ClientLeft      =   705
   ClientTop       =   450
   ClientWidth     =   10860
   LinkTopic       =   "Form1"
   ScaleHeight     =   7020
   ScaleWidth      =   10860
   Begin VB.Frame Frame1 
      Caption         =   "Argumentos de Búsqueda"
      Height          =   1020
      Left            =   45
      TabIndex        =   0
      Top             =   30
      Width           =   10710
      Begin VB.TextBox txtCod_CenCosto 
         Height          =   285
         Left            =   1800
         TabIndex        =   2
         Top             =   585
         Width           =   1185
      End
      Begin VB.TextBox txtDes_CenCosto 
         Height          =   285
         Left            =   3060
         TabIndex        =   4
         Top             =   585
         Width           =   5355
      End
      Begin VB.TextBox txtAno 
         BackColor       =   &H80000014&
         Height          =   285
         Left            =   1815
         MaxLength       =   4
         TabIndex        =   1
         Top             =   240
         Width           =   540
      End
      Begin FunctionsButtons.FunctButt funcBuscar 
         Height          =   480
         Left            =   9180
         TabIndex        =   3
         Top             =   285
         Width           =   1050
         _ExtentX        =   1852
         _ExtentY        =   847
         Custom          =   "0~0~BUSCAR~Verdadero~Verdadero~&Buscar~0~0~4~~0~Verdadero~Falso~&Buscar~"
         Orientacion     =   0
         Style           =   1
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1000
         ControlHeigth   =   450
         ControlSeparator=   80
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         Caption         =   "Centro Costos :"
         Height          =   195
         Left            =   420
         TabIndex        =   6
         Top             =   630
         Width           =   1080
      End
      Begin VB.Label Label1 
         Caption         =   "Año  :"
         Height          =   210
         Left            =   1080
         TabIndex        =   5
         Tag             =   "Document Type"
         Top             =   270
         Width           =   570
      End
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   4995
      Left            =   30
      TabIndex        =   7
      Top             =   1125
      Width           =   10710
      _ExtentX        =   18891
      _ExtentY        =   8811
      Version         =   "2.0"
      AutomaticSort   =   -1  'True
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      MethodHoldFields=   -1  'True
      SelectionStyle  =   1
      Options         =   8
      RecordsetType   =   1
      AllowEdit       =   0   'False
      GroupByBoxVisible=   0   'False
      ImageCount      =   1
      ImagePicture1   =   "frmGastosIndirectos.frx":0000
      DataMode        =   1
      ColumnHeaderHeight=   285
      ColumnsCount    =   4
      Column(1)       =   "frmGastosIndirectos.frx":0352
      Column(2)       =   "frmGastosIndirectos.frx":041A
      Column(3)       =   "frmGastosIndirectos.frx":04BE
      Column(4)       =   "frmGastosIndirectos.frx":0562
      FormatStylesCount=   8
      FormatStyle(1)  =   "frmGastosIndirectos.frx":063E
      FormatStyle(2)  =   "frmGastosIndirectos.frx":0776
      FormatStyle(3)  =   "frmGastosIndirectos.frx":0826
      FormatStyle(4)  =   "frmGastosIndirectos.frx":08DA
      FormatStyle(5)  =   "frmGastosIndirectos.frx":09B2
      FormatStyle(6)  =   "frmGastosIndirectos.frx":0A6A
      FormatStyle(7)  =   "frmGastosIndirectos.frx":0B4A
      FormatStyle(8)  =   "frmGastosIndirectos.frx":1002
      ImageCount      =   1
      ImagePicture(1) =   "frmGastosIndirectos.frx":144E
      PrinterProperties=   "frmGastosIndirectos.frx":17A0
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   675
      Left            =   3345
      TabIndex        =   8
      Top             =   6240
      Width           =   4170
      _ExtentX        =   7355
      _ExtentY        =   1191
      Custom          =   $"frmGastosIndirectos.frx":1978
      Orientacion     =   0
      Style           =   1
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1000
      ControlHeigth   =   650
      ControlSeparator=   40
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   720
      Top             =   6480
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "frmGastosIndirectos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public Codigo As String
Public Descripcion As String
Public TipoAdd As String
Dim strSQL As String

Private Sub Form_Load()
    txtAno = sAnoContableVigente

End Sub

Private Sub funcBuscar_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Buscar
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "SALDOSXSUBDIARIO"
            If GridEX1.RowCount = 0 Then Exit Sub
            Load frmShowSaldosCuentaxTipoDiario
            frmShowSaldosCuentaxTipoDiario.txtCuenta = GridEX1.Value(GridEX1.Columns("Cod_CtaCont").Index)
            frmShowSaldosCuentaxTipoDiario.txtDes_Cuenta = GridEX1.Value(GridEX1.Columns("DES_CtaCont").Index)
            frmShowSaldosCuentaxTipoDiario.txtAno = txtAno.Text
            frmShowSaldosCuentaxTipoDiario.txtPeriodo = Right(GridEX1.Columns(GridEX1.Col), 2)
            frmShowSaldosCuentaxTipoDiario.txtCod_Moneda = "SOL"
            frmShowSaldosCuentaxTipoDiario.txtNom_Moneda = "SOLES"
            frmShowSaldosCuentaxTipoDiario.Buscar
            frmShowSaldosCuentaxTipoDiario.fraDatos.Enabled = False
            frmShowSaldosCuentaxTipoDiario.Show vbModal
            Set frmShowSaldosCuentaxTipoDiario = Nothing
        Case "VERMOVIM"
            If GridEX1.RowCount = 0 Then Exit Sub
            Load frmShowLineasCuentaContable
            frmShowLineasCuentaContable.sano = txtAno
            frmShowLineasCuentaContable.speriodo = Right(GridEX1.Columns(GridEX1.Col), 2)
            frmShowLineasCuentaContable.sCod_ctaCont = GridEX1.Value(GridEX1.Columns("Cod_CtaCont").Index)
            frmShowLineasCuentaContable.sDes_CtaCont = GridEX1.Value(GridEX1.Columns("Des_CtaCont").Index)
            frmShowLineasCuentaContable.vCod_Moneda = "SOL"
            frmShowLineasCuentaContable.vDes_Moneda = "SOLES"
            frmShowLineasCuentaContable.WindowState = 0
            frmShowLineasCuentaContable.sOpcion = "2"
            frmShowLineasCuentaContable.Caption = frmShowLineasCuentaContable.Caption & " " & frmShowLineasCuentaContable.sCod_ctaCont
            frmShowLineasCuentaContable.Buscar
            frmShowLineasCuentaContable.Show vbModal
            Set frmShowLineasCuentaContable = Nothing
        
            'If GridEX1.RowCount = 0 Then Exit Sub
            'Load frmShowConsultaMovim
            'frmShowConsultaMovim.txtAno = txtAno
            'frmShowConsultaMovim.txtPeriodo = txtPeriodo
            'frmShowConsultaMovim.txtCuenta = GridEX1.Value(GridEX1.Columns("Cod_CtaCont").Index)
            'frmShowConsultaMovim.txtDes_Cuenta = GridEX1.Value(GridEX1.Columns("DES_CtaCont").Index)
            'frmShowConsultaMovim.fraDatos.Visible = False
            'frmShowConsultaMovim.WindowState = 0
            'frmShowConsultaMovim.sopcion = "2"
            'frmShowConsultaMovim.Buscar
            'frmShowConsultaMovim.fraMovim.Top = frmShowConsultaMovim.fraDatos.Top
            'frmShowConsultaMovim.FunctButt1.Top = frmShowConsultaMovim.fraDatos.Top
            'frmShowConsultaMovim.FunctButt1.ChangeProperty "ENABLED", 0, False
            'frmShowConsultaMovim.FunctButt1.ChangeProperty "ENABLED", 1, False
            'frmShowConsultaMovim.FunctButt1.ChangeProperty "ENABLED", 2, False
            'frmShowConsultaMovim.Show vbModal
            'Set frmShowConsultaMovim = Nothing
        Case "IMPRIMIR"
            Call Reporte1
        Case "SALIR"
            Unload Me
    End Select

End Sub
Private Sub Reporte1()
Dim oo As Object
Dim Ruta As String
On Error GoTo errReporte

strSQL = "CN_Consulta_Saldo_Mensual_prueba '$','$','$','$',$"
'strSQL = VBsprintf(strSQL, txtAno.Text, Right(GridEX1.Columns(GridEX1.Col), 2), "SOL", GridEX1.Value(GridEX1.Columns("Cod_CtaCont").Index), Val("0"))
strSQL = VBsprintf(strSQL, txtAno.Text, Right(GridEX1.Columns(GridEX1.Col), 2), "SOL", Trim(txtCod_CenCosto.Text), Val("0"))

Ruta = vRuta & "\RptBalanceComprobacion.XLT"
Set oo = CreateObject("excel.application")
oo.workbooks.Open Ruta
oo.Visible = True
oo.DisplayAlerts = False
oo.run "Reporte", strSQL, cCONNECT, Trim(txtAno.Text) & "/" & Trim(Right(GridEX1.Columns(GridEX1.Col), 2)), "SOL" & "-" & "SOLES"
oo.Visible = True
Set oo = Nothing

Exit Sub
errReporte:
    MsgBox err.Description, vbCritical, "Print Voucher Finanzas"
End Sub


Private Sub TxtAno_GotFocus()
SelectionText txtAno
End Sub

Private Sub TxtAno_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    SendKeys "{TAB}"
End If
End Sub

Private Sub txtCod_CenCosto_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        If RTrim(txtCod_CenCosto.Text) = "" Then
            BUSCA_CENTRO_COSTOS 3
        Else
            BUSCA_CENTRO_COSTOS 1
        End If
    Else
        If KeyAscii = vbKeyReturn Then
            funcBuscar.SetFocus
        End If
    End If
End Sub
'
'Private Sub txtDes_Cuenta_KeyPress(KeyAscii As Integer)
'    If KeyAscii = vbKeyReturn Then
'        BUSCA_CUENTACONTABLE 2
'    End If
'End Sub

'Private Sub txtPeriodo_KeyPress(KeyAscii As Integer)
'    If KeyAscii = vbKeyReturn Then
'        txtCod_Moneda.SetFocus
'    End If
'End Sub

'Private Sub TxtPeriodo_Gotfocus()
'    SelectionText txtPeriodo
'End Sub
'
'Private Sub TxtCod_Moneda_KeyPress(KeyAscii As Integer)
'    If KeyAscii = vbKeyReturn Then
'        If Trim(txtCod_Moneda.Text) = "" Then
'             Call MUESTRA_MONEDAS(3)
'        Else
'            Call MUESTRA_MONEDAS(1)
'        End If
'    End If
'End Sub
'
'Sub MUESTRA_MONEDAS(Tipo As Integer)
'Dim strSQL As String
'    Select Case Tipo
'        Case 1:
'                strSQL = "SELECT NOM_MONEDA from TG_MONEDA where COD_MONEDA = '" & txtCod_Moneda.Text & "'"
'                txtNom_Moneda.Text = Trim(DevuelveCampo(strSQL, cCONNECT))
'                txtCod_CenCosto.SetFocus
'        Case 2, 3:
'                Dim oTipo As New frmBusqGeneral
'                Dim Rs As New ADODB.Recordset
'                Set oTipo.oParent = Me
'
'                If Tipo = 2 Then
'                    oTipo.sQuery = "SELECT cod_moneda as Código, NOM_MONEDA as Descripción FROM TG_MONEDA  WHERE NOM_MONEDA LIKE '" & Trim(txtNom_Moneda.Text) & "%'"
'                Else
'                    oTipo.sQuery = "SELECT cod_moneda as Código, NOM_MONEDA as Descripción FROM TG_MONEDA "
'                End If
'
'                oTipo.Cargar_Datos
'                oTipo.Show 1
'                If Codigo <> "" Then
'                    txtCod_Moneda.Text = Trim(Codigo)
'                    txtNom_Moneda.Text = Trim(Descripcion)
'                    txtCod_CenCosto.SetFocus
'                End If
'                Codigo = "": Descripcion = ""
'                Set oTipo = Nothing
'                Set Rs = Nothing
'    End Select
'End Sub


'Private Sub txtCuenta_GotFocus()
'    SelectionText txtCuenta
'End Sub

'Private Sub txtCuenta_KeyDown(KeyCode As Integer, Shift As Integer)
'If KeyCode = 40 Then
'      txtDes_Cuenta.SetFocus
'End If
'End Sub

'Private Sub txtCuenta_KeyPress(KeyAscii As Integer)
'    If KeyAscii = vbKeyReturn And txtCuenta <> "" Then
'        If RTrim(txtCuenta.Text) = "" Then
'            BUSCA_CUENTACONTABLE 3
'        Else
'            BUSCA_CUENTACONTABLE 1
'        End If
'    Else
'        If KeyAscii = vbKeyReturn Then
'            funcBuscar.SetFocus
'        End If
'    End If
'
'End Sub

'
'Private Sub BUSCA_CUENTACONTABLE(Tipo As Integer)
'On Error GoTo errx
'Dim strSQL  As String
'
'    Select Case Tipo
'    Case 1:
'        strSQL = "SELECT COD_CTACONT as 'Código', DES_CTACONT as 'Descripción' " & _
'                 "FROM CN_PLANCONTABLE WHERE ANO = '" & txtAno & "' AND  COD_CTACONT like '" & Trim(txtCuenta.Text) & "%' ORDER BY COD_CTACONT "
'
'    Case 2, 3:
'            strSQL = "SELECT COD_CTACONT AS 'Código', " & _
'            " DES_CTACONT as 'Descripción' " & _
'            "FROM CN_PLANCONTABLE " & _
'            "WHERE ANO = '" & txtAno & "' AND  DES_CTACONT LIKE '%" & Trim(Me.txtDes_Cuenta.Text) _
'            & "%' AND DATALENGTH(RTRIM(COD_CTACONT)) = 8 ORDER BY 2"
'    End Select
'
'    With frmBusqGeneral3
'        .Caption = "Buscar Cuenta"
'        .sQuery = strSQL
'        .Cargar_Datos
'        Set .oParent = Me
'
'        .gexLista.Columns("Código").Caption = "Código"
'        .gexLista.Columns("Descripción").Caption = "Desc. Cuenta"
'
'        .gexLista.Columns("Descripción").Width = 4800
'
'        If .gexLista.RowCount > 1 Then
'            .Show vbModal
'        Else
'            Codigo = .gexLista.Value(.gexLista.Columns("Código").Index)
'            Descripcion = .gexLista.Value(.gexLista.Columns("Descripción").Index)
'        End If
'
'
'        If .gexLista.RowCount > 0 And Not .bCancel Then
'            txtCuenta = Codigo
'            txtDes_Cuenta = Descripcion
'            funcBuscar.SetFocus
'            Codigo = "": Descripcion = ""
'        End If
'    End With
'    Unload frmBusqGeneral3
'    Set frmBusqGeneral3 = Nothing
'    Exit Sub
'
'errx:
'    errores err.Number
'End Sub

Public Sub Buscar()
On Error GoTo dprDepurar

Dim sSQL As String


sSQL = "cn_analiza_gastos_por_centro_costo '$','$'"
sSQL = VBsprintf(sSQL, Trim(txtCod_CenCosto.Text), txtAno.Text)

Set GridEX1.ADORecordset = CargarRecordSetDesconectado(sSQL, cCONNECT)

strSQL = sSQL

SeteaGrid1
GridEX1.ContinuousScroll = True

Exit Sub

dprDepurar:
errores err.Number
  
End Sub

Private Sub SeteaGrid1()


GridEX1.Columns("Cod_CtaCont").Caption = "Cod_CtaCont"
GridEX1.Columns("Des_CtaCont").Caption = "Des_CtaCont"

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





Private Sub BUSCA_CENTRO_COSTOS(Tipo As Integer)
On Error GoTo errx
Dim strSQL  As String

    Select Case Tipo
    Case 1:
        strSQL = "SELECT Cod_CenCosto as 'Código', Des_CenCosto as 'Descripción' " & _
                 "FROM CN_CENTROCOSTOS WHERE COD_CENCOSTO like '" & Trim(txtCod_CenCosto.Text) & "%' ORDER BY COD_CENCOSTO"
                
    Case 2, 3:
            strSQL = "SELECT COD_CENCOSTO AS 'Código', " & _
            " DES_CENCOSTO as 'Descripción' " & _
            "FROM CN_CENTROCOSTOS " & _
            "WHERE DES_CENCOSTO LIKE '%" & Trim(Me.txtDes_CenCosto.Text) & "%' ORDER BY 2"
    End Select
    
    With frmBusqGeneral3
        .Caption = "Buscar Cuenta"
        .sQuery = strSQL
        .Cargar_Datos
        Set .oParent = Me
        
        .gexLista.Columns("cóDIGO").Caption = "Código"
        .gexLista.Columns("Descripción").Caption = "Desc. Cuenta"
        
        .gexLista.Columns("Descripción").Width = 4800
                
        If .gexLista.RowCount > 1 Then
            .Show vbModal
        Else
            Codigo = .gexLista.Value(.gexLista.Columns("cóDIGO").Index)
            Descripcion = .gexLista.Value(.gexLista.Columns("Descripción").Index)
        End If
            
        
        If .gexLista.RowCount > 0 And Not .bCancel Then
            txtCod_CenCosto = Codigo
            txtDes_CenCosto = Descripcion
            funcBuscar.SetFocus
            Codigo = "": Descripcion = ""
        End If
    End With
    Unload frmBusqGeneral3
    Set frmBusqGeneral3 = Nothing
    Exit Sub
    
errx:
    errores err.Number
End Sub

'Private Sub Reporte()
'Dim oo As Object
'Dim Ruta As String
'On Error GoTo errReporte
'Dim sSQLL As String
'
'sSQLL = "CN_Consulta_AnalisisGastosxCentroCostos_Listado '$','$','$','$','$'"
'sSQLL = VBsprintf(sSQLL, txtAno.Text, txtPeriodo_Final.Text, txtCod_Moneda.Text, txtCod_CenCosto.Text, txtCuenta.Text)
'
'
'Ruta = vRuta & "\RptAnalisisGastos.XLT"
'Set oo = CreateObject("excel.application")
'oo.workbooks.Open Ruta
'oo.Visible = False
'oo.DisplayAlerts = False
'oo.run "Reporte", strSQL, sSQLL, cCONNECT, Trim(txtDes_CenCosto), Trim(txtAno.Text), Trim(txtPeriodo.Text), 1, Trim(txtPeriodo_Final)
'oo.Visible = True
'Set oo = Nothing
'
'Exit Sub
'errReporte:
'    MsgBox err.Description, vbCritical, "Print Reporte"
'End Sub

'
'Private Sub Reporte_ProMes()
'
'Dim oo As Object
'Dim Ruta As String, Rs As New ADODB.Recordset
'On Error GoTo errReporte
'
'
'If txtPeriodo = "" Or txtPeriodo = "00" Then
'  MsgBox "Ingrese un Periodo", vbInformation, "AVISO"
'  Exit Sub
'End If

'Set Rs = CargarRecordSetDesconectado("CN_Consulta_AnalisisGastosxCentroCostos '" & txtAno & "','" & txtPeriodo & "','','" & txtCod_Moneda & "','" & txtCod_CenCosto & "','','3'", cCONNECT)
'
'If Rs.BOF And Rs.EOF Then
'  MsgBox "No hay Registro q Imprimir", vbInformation, "AVISO"
'  Exit Sub
'End If
'
'Ruta = vRuta & "\rpContaCentroCostos.XLT"
'Set oo = CreateObject("excel.application")
'oo.workbooks.Open Ruta
'oo.Visible = True
'oo.DisplayAlerts = False
'oo.run "Reporte", Rs, "COSTO DE PRODUCCION Y VENTAS DE MES DE " & Format(CDate(txtAno & "/" & txtPeriodo & "/01"), "MMMM") & " DE " & txtAno
'Set oo = Nothing
'
'Exit Sub
'errReporte:
'    MsgBox err.Description, vbCritical, "Print Reporte"
'End Sub

