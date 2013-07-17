VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Begin VB.Form frmShowSaldosDocum 
   Caption         =   "Cuenta Corriente Histórica (Contable)"
   ClientHeight    =   9600
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   14070
   LinkTopic       =   "Form1"
   ScaleHeight     =   9600
   ScaleWidth      =   14070
   StartUpPosition =   2  'CenterScreen
   Visible         =   0   'False
   Begin VB.Frame famImpresion 
      Appearance      =   0  'Flat
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   1755
      Left            =   3960
      TabIndex        =   43
      Top             =   3870
      Visible         =   0   'False
      Width           =   4065
      Begin VB.CommandButton cmdCancelar 
         Caption         =   "&Cancelar"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   2760
         TabIndex        =   48
         Top             =   1290
         Width           =   1095
      End
      Begin VB.CommandButton cmdAceptar 
         Caption         =   "&Aceptar"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   1650
         TabIndex        =   47
         Top             =   1290
         Width           =   1095
      End
      Begin VB.OptionButton optOPCION 
         Caption         =   "Saldos DOC descontados"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   210
         Index           =   2
         Left            =   180
         TabIndex        =   46
         Tag             =   "9"
         Top             =   840
         Width           =   2595
      End
      Begin VB.OptionButton optOPCION 
         Caption         =   "Saldos por Cliente/Proveedor"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   210
         Index           =   1
         Left            =   180
         TabIndex        =   45
         Tag             =   "8"
         Top             =   510
         Width           =   2925
      End
      Begin VB.OptionButton optOPCION 
         Caption         =   "Impresión General"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   210
         Index           =   0
         Left            =   180
         TabIndex        =   44
         Tag             =   "5"
         Top             =   210
         Value           =   -1  'True
         Width           =   2025
      End
      Begin VB.Shape Shape1 
         BorderWidth     =   2
         Height          =   1725
         Left            =   30
         Top             =   30
         Width           =   4035
      End
      Begin VB.Line Line1 
         BorderWidth     =   2
         X1              =   210
         X2              =   3840
         Y1              =   1170
         Y2              =   1170
      End
   End
   Begin VB.Frame fraMoneda 
      Caption         =   "Cambiar Moneda"
      Height          =   1665
      Left            =   3900
      TabIndex        =   38
      Top             =   5475
      Visible         =   0   'False
      Width           =   5190
      Begin VB.TextBox txtcod_moneda2 
         Height          =   285
         Left            =   1770
         TabIndex        =   41
         Top             =   345
         Width           =   615
      End
      Begin VB.TextBox txtNom_moneda2 
         Height          =   285
         Left            =   2490
         TabIndex        =   40
         Top             =   345
         Width           =   1680
      End
      Begin FunctionsButtons.FunctButt FunctButt3 
         Height          =   510
         Left            =   1350
         TabIndex        =   39
         Top             =   870
         Width           =   2460
         _ExtentX        =   4339
         _ExtentY        =   900
         Custom          =   $"frmShowSaldosDocum.frx":0000
         Orientacion     =   0
         Style           =   0
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1155
         ControlHeigth   =   490
         ControlSeparator=   110
      End
      Begin VB.Label Label8 
         AutoSize        =   -1  'True
         Caption         =   "Nueva Moneda"
         Height          =   195
         Left            =   555
         TabIndex        =   42
         Top             =   375
         Width           =   1110
      End
   End
   Begin VB.Frame FraOrden 
      Caption         =   "Orden"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1335
      Left            =   4440
      TabIndex        =   33
      Top             =   6840
      Visible         =   0   'False
      Width           =   7215
      Begin VB.OptionButton OptCtaRuc 
         Caption         =   "Por Cuenta/RUC/Documento"
         Height          =   255
         Left            =   4560
         TabIndex        =   37
         Top             =   360
         Width           =   2535
      End
      Begin FunctionsButtons.FunctButt FunctButt2 
         Height          =   510
         Left            =   2400
         TabIndex        =   36
         Top             =   720
         Width           =   2460
         _ExtentX        =   4339
         _ExtentY        =   900
         Custom          =   $"frmShowSaldosDocum.frx":0096
         Orientacion     =   0
         Style           =   0
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1155
         ControlHeigth   =   490
         ControlSeparator=   110
      End
      Begin VB.OptionButton OptDocum 
         Caption         =   "Por Cuenta/Cliente/Documento"
         Height          =   255
         Left            =   1935
         TabIndex        =   35
         Top             =   360
         Width           =   2655
      End
      Begin VB.OptionButton OptCta 
         Caption         =   "Por Cliente/Cuenta"
         Height          =   255
         Left            =   120
         TabIndex        =   34
         Top             =   360
         Value           =   -1  'True
         Width           =   1935
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Argumentos de Búsqueda"
      Height          =   2130
      Left            =   45
      TabIndex        =   0
      Top             =   45
      Width           =   13980
      Begin VB.TextBox txtDes_Cuenta 
         Height          =   285
         Left            =   3135
         TabIndex        =   31
         Top             =   1620
         Width           =   6375
      End
      Begin VB.TextBox txtCuenta 
         Height          =   285
         Left            =   1815
         TabIndex        =   30
         Top             =   1620
         Width           =   1230
      End
      Begin VB.OptionButton optDocumEspecifico 
         Caption         =   "Documento Específico"
         Height          =   255
         Left            =   450
         TabIndex        =   26
         Top             =   1260
         Width           =   2010
      End
      Begin VB.OptionButton opTodas 
         Caption         =   "Todas"
         Height          =   255
         Left            =   2850
         TabIndex        =   25
         Top             =   930
         Width           =   855
      End
      Begin VB.OptionButton opCanceladas 
         Caption         =   "Canceladas"
         Height          =   255
         Left            =   1650
         TabIndex        =   24
         Top             =   930
         Width           =   1215
      End
      Begin VB.OptionButton opPendiente 
         Caption         =   "Pendientes"
         Height          =   255
         Left            =   450
         TabIndex        =   23
         Top             =   930
         Value           =   -1  'True
         Width           =   1095
      End
      Begin VB.TextBox txtDes_TipDoc 
         BackColor       =   &H80000014&
         Height          =   300
         Left            =   4170
         MaxLength       =   30
         TabIndex        =   22
         Top             =   1230
         Width           =   1950
      End
      Begin VB.TextBox txtCod_TipDoc 
         BackColor       =   &H80000014&
         Height          =   300
         Left            =   3810
         MaxLength       =   2
         TabIndex        =   21
         Text            =   "FA"
         Top             =   1230
         Width           =   360
      End
      Begin VB.TextBox txtSer_Docum 
         BackColor       =   &H80000014&
         Height          =   285
         Left            =   6840
         MaxLength       =   3
         TabIndex        =   20
         Top             =   1245
         Width           =   540
      End
      Begin VB.TextBox txtNum_Docum 
         BackColor       =   &H80000014&
         Height          =   285
         Left            =   8070
         MaxLength       =   15
         TabIndex        =   19
         Top             =   1215
         Width           =   1440
      End
      Begin VB.TextBox txtCod_TipAnex 
         BackColor       =   &H80000014&
         Height          =   285
         Left            =   8055
         MaxLength       =   1
         TabIndex        =   17
         Top             =   600
         Width           =   315
      End
      Begin VB.TextBox txtCod_Anxo 
         BackColor       =   &H80000014&
         Height          =   285
         Left            =   8430
         MaxLength       =   4
         TabIndex        =   16
         Top             =   600
         Width           =   750
      End
      Begin VB.TextBox txtDes_TipoOri 
         Height          =   300
         Left            =   7290
         TabIndex        =   14
         Top             =   210
         Width           =   2235
      End
      Begin VB.TextBox txtCod_TipoOri 
         Height          =   300
         Left            =   6855
         TabIndex        =   13
         Top             =   210
         Width           =   375
      End
      Begin VB.TextBox txtDes_Anexo 
         Height          =   285
         Left            =   3120
         TabIndex        =   12
         Top             =   585
         Width           =   4245
      End
      Begin VB.TextBox txtNum_Ruc 
         Height          =   285
         Left            =   1665
         TabIndex        =   11
         Top             =   585
         Width           =   1380
      End
      Begin VB.TextBox txtPeriodo 
         BackColor       =   &H80000014&
         Height          =   285
         Left            =   2280
         MaxLength       =   2
         TabIndex        =   4
         Top             =   240
         Width           =   360
      End
      Begin VB.TextBox txtAno 
         BackColor       =   &H80000014&
         Height          =   285
         Left            =   1665
         MaxLength       =   4
         TabIndex        =   3
         Top             =   240
         Width           =   540
      End
      Begin VB.TextBox txtNom_Moneda 
         Height          =   285
         Left            =   4095
         TabIndex        =   2
         Top             =   225
         Width           =   1680
      End
      Begin VB.TextBox txtCod_Moneda 
         Height          =   285
         Left            =   3735
         TabIndex        =   1
         Top             =   225
         Width           =   615
      End
      Begin FunctionsButtons.FunctButt funcBuscar 
         Height          =   480
         Left            =   10560
         TabIndex        =   5
         Top             =   525
         Width           =   1065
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
      Begin VB.Label Label7 
         AutoSize        =   -1  'True
         Caption         =   "Cuenta (Opcional)"
         Height          =   195
         Left            =   495
         TabIndex        =   32
         Top             =   1665
         Width           =   1275
      End
      Begin VB.Label Label6 
         Caption         =   "Número :"
         Height          =   225
         Left            =   7425
         TabIndex        =   29
         Tag             =   "Number"
         Top             =   1305
         Width           =   645
      End
      Begin VB.Label Label4 
         Caption         =   "Serie Docum.:"
         Height          =   360
         Left            =   6195
         TabIndex        =   28
         Top             =   1185
         Width           =   675
      End
      Begin VB.Label lblCod_TipOrdCom 
         Caption         =   "Tipo Documento:"
         Height          =   195
         Left            =   2520
         TabIndex        =   27
         Tag             =   "Document Type"
         Top             =   1290
         Width           =   1230
      End
      Begin VB.Label Label3 
         Caption         =   "Anexo:"
         Height          =   210
         Left            =   7455
         TabIndex        =   18
         Tag             =   "Document Type"
         Top             =   630
         Width           =   555
      End
      Begin VB.Label Label21 
         Caption         =   "Tipo Origen"
         Height          =   450
         Left            =   6195
         TabIndex        =   15
         Top             =   165
         Width           =   495
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         Caption         =   "Análisis"
         Height          =   195
         Left            =   480
         TabIndex        =   8
         Top             =   630
         Width           =   525
      End
      Begin VB.Label Label1 
         Caption         =   "Año / Período:"
         Height          =   210
         Left            =   480
         TabIndex        =   7
         Tag             =   "Document Type"
         Top             =   270
         Width           =   1230
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Moneda"
         Height          =   195
         Left            =   3030
         TabIndex        =   6
         Top             =   255
         Width           =   585
      End
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   6375
      Left            =   45
      TabIndex        =   9
      Top             =   2250
      Width           =   13995
      _ExtentX        =   24686
      _ExtentY        =   11245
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
      ImagePicture1   =   "frmShowSaldosDocum.frx":012F
      DataMode        =   1
      ColumnHeaderHeight=   285
      ColumnsCount    =   4
      Column(1)       =   "frmShowSaldosDocum.frx":0481
      Column(2)       =   "frmShowSaldosDocum.frx":0549
      Column(3)       =   "frmShowSaldosDocum.frx":05ED
      Column(4)       =   "frmShowSaldosDocum.frx":0691
      FormatStylesCount=   8
      FormatStyle(1)  =   "frmShowSaldosDocum.frx":076D
      FormatStyle(2)  =   "frmShowSaldosDocum.frx":08A5
      FormatStyle(3)  =   "frmShowSaldosDocum.frx":0955
      FormatStyle(4)  =   "frmShowSaldosDocum.frx":0A09
      FormatStyle(5)  =   "frmShowSaldosDocum.frx":0AE1
      FormatStyle(6)  =   "frmShowSaldosDocum.frx":0B99
      FormatStyle(7)  =   "frmShowSaldosDocum.frx":0C79
      FormatStyle(8)  =   "frmShowSaldosDocum.frx":1131
      ImageCount      =   1
      ImagePicture(1) =   "frmShowSaldosDocum.frx":157D
      PrinterProperties=   "frmShowSaldosDocum.frx":18CF
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   675
      Left            =   360
      TabIndex        =   10
      Top             =   8760
      Width           =   13410
      _ExtentX        =   23654
      _ExtentY        =   1191
      Custom          =   $"frmShowSaldosDocum.frx":1AA7
      Orientacion     =   0
      Style           =   1
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1300
      ControlHeigth   =   650
      ControlSeparator=   40
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   765
      Top             =   9075
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "frmShowSaldosDocum"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public Codigo As String
Public Descripcion As String
Public TipoAdd As String
Dim strSQL As String
Dim sSQL As String
Dim sPendCancelTodas As String
Dim sCod_Tipo_Ori_tempo  As String
Dim sNum_corre_Tempo As String
Private iOpcionImpresion As Integer

Private Sub Form_Load()
    txtAno = sAnoContableVigente
    txtPeriodo = sPeriodoContableVigente
    txtCod_TipoOri.Text = "CO"
    txtDes_TipoOri = DevuelveCampo("SELECT Des_TipoOri from CN_Tipo_Origen WHERE Cod_TipoOri = '" & txtCod_TipoOri & "'", cCONNECT)
    
    txtCod_Moneda.Text = "SOL"
    txtCod_TipAnex.Text = "P"
    
    FunctButt1.FunctionsUser = get_botones1(Me, vper, vemp, Me.Name)
    
End Sub

Private Sub funcBuscar_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Buscar
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "FLUJOANUAL"
            If GridEX1.RowCount = 0 Then Exit Sub
            Load frmShowFlujoAnualDocum
            frmShowFlujoAnualDocum.sAno = txtAno.Text
            frmShowFlujoAnualDocum.speriodo = txtPeriodo.Text
            frmShowFlujoAnualDocum.sCod_Moneda = txtCod_Moneda.Text
            frmShowFlujoAnualDocum.sCod_TipoOri = txtCod_TipoOri
            frmShowFlujoAnualDocum.sNum_Corre = GridEX1.Value(GridEX1.Columns("NUM_CORRE").Index)
            frmShowFlujoAnualDocum.sCod_Conta = GridEX1.Value(GridEX1.Columns("Cod_CtaCont").Index)
            frmShowFlujoAnualDocum.sDes_Conta = GridEX1.Value(GridEX1.Columns("Des_CtaCont").Index)
            frmShowFlujoAnualDocum.Caption = frmShowFlujoAnualDocum.Caption & " " & RTrim(GridEX1.Value(GridEX1.Columns("Documento").Index)) & " Importe Total: " & Format(GridEX1.Value(GridEX1.Columns("Imp_Total").Index), "###,###,###.00") & " " & GridEX1.Value(GridEX1.Columns("cod_moneda").Index)
            frmShowFlujoAnualDocum.Buscar
            frmShowFlujoAnualDocum.Show vbModal
            Set frmShowFlujoAnualDocum = Nothing
            
        Case "SALDOSXSUBDIARIO"
            If GridEX1.RowCount = 0 Then Exit Sub
            Load frmShowSaldosCuentaxTipoDiario
            frmShowSaldosCuentaxTipoDiario.txtCuenta = GridEX1.Value(GridEX1.Columns("Cod_CtaCont").Index)
            frmShowSaldosCuentaxTipoDiario.txtDes_Cuenta = GridEX1.Value(GridEX1.Columns("DES_CtaCont").Index)
            frmShowSaldosCuentaxTipoDiario.txtAno = txtAno.Text
            frmShowSaldosCuentaxTipoDiario.txtPeriodo = txtPeriodo.Text
            frmShowSaldosCuentaxTipoDiario.txtCod_Moneda = txtCod_Moneda.Text
            frmShowSaldosCuentaxTipoDiario.txtNom_Moneda = txtNom_Moneda.Text
            frmShowSaldosCuentaxTipoDiario.Buscar
            frmShowSaldosCuentaxTipoDiario.fraDatos.Enabled = False
            frmShowSaldosCuentaxTipoDiario.Show vbModal
            Set frmShowSaldosCuentaxTipoDiario = Nothing
        Case "VERMOVIM"
            If GridEX1.RowCount = 0 Then Exit Sub
            Load frmShowCN_Movimientos
            frmShowCN_Movimientos.txtAno = txtAno
            frmShowCN_Movimientos.txtPeriodo = txtPeriodo
            frmShowCN_Movimientos.txtCuenta = GridEX1.Value(GridEX1.Columns("Cod_CtaCont").Index)
            frmShowCN_Movimientos.txtDes_Cuenta = GridEX1.Value(GridEX1.Columns("DES_CtaCont").Index)
            frmShowCN_Movimientos.fraDatos.Visible = False
            frmShowCN_Movimientos.WindowState = 0
            frmShowCN_Movimientos.sOpcion = "2"
            frmShowCN_Movimientos.Buscar
            frmShowCN_Movimientos.GridEX1.Top = frmShowCN_Movimientos.fraDatos.Top
            frmShowCN_Movimientos.FunctButt1.Top = frmShowCN_Movimientos.fraDatos.Top
            frmShowCN_Movimientos.FunctButt1.ChangeProperty "ENABLED", 0, False
            frmShowCN_Movimientos.FunctButt1.ChangeProperty "ENABLED", 1, False
            frmShowCN_Movimientos.FunctButt1.ChangeProperty "ENABLED", 2, False
            frmShowCN_Movimientos.Show vbModal
            Set frmShowCN_Movimientos = Nothing
        Case "CTACTETOTAL"
            FraOrden.Visible = True
            'Call Reporte_Total
        Case "IMPRIMIR"
            Call Reporte
            
        Case "CTACORRIENTAANEXO"
            famImpresion.Visible = True
            
        Case "CAMBIARMONEDA"
            LoadCambiarMoneda
        Case "DEPURARDOCUM"
            If GridEX1.RowCount = 0 Then Exit Sub
            
            If GridEX1.IsGroupItem(GridEX1.Row) Then
                Aviso "Debe seleccionar un documento detalle.", 1
                Exit Sub
            End If
            
            If UCase(RTrim(GridEX1.Value(GridEX1.Columns("ORIGEN").Index))) = "DP" Then
                Aviso "No se puede seleccionar una linea de Depuración", 1
                Exit Sub
            End If
            
            Aviso "La Depuración trabajará sobre el Documento Seleccionado. Verificar", 2
            
            Load frmShowDepuracionesCtaCteHist
            frmShowDepuracionesCtaCteHist.sCod_TipoOri = GridEX1.Value(GridEX1.Columns("COD_TIPOORI").Index)
            frmShowDepuracionesCtaCteHist.sNum_Corre = GridEX1.Value(GridEX1.Columns("NUM_CORRE").Index)
            frmShowDepuracionesCtaCteHist.sAno = txtAno.Text
            frmShowDepuracionesCtaCteHist.speriodo = GridEX1.Value(GridEX1.Columns("PERIODO").Index)
            frmShowDepuracionesCtaCteHist.sCod_TipoDiario = GridEX1.Value(GridEX1.Columns("ORIGEN").Index)
            frmShowDepuracionesCtaCteHist.dNum_Registro = GridEX1.Value(GridEX1.Columns("COMP").Index)
            frmShowDepuracionesCtaCteHist.lblDocum = GridEX1.Value(GridEX1.Columns("DOCUMENTO").Index)
            frmShowDepuracionesCtaCteHist.sPeriodoFind = txtPeriodo.Text
            frmShowDepuracionesCtaCteHist.sCod_CtaContFind = GridEX1.Value(GridEX1.Columns("COD_CTACONT").Index)
            frmShowDepuracionesCtaCteHist.Buscar
            frmShowDepuracionesCtaCteHist.Show vbModal
            Set frmShowDepuracionesCtaCteHist = Nothing
        Case "MONEDA"
            frmGenerarCtaCteHistorica_ajuste.sOpcion = "1"
            Load frmGenerarCtaCteHistorica_ajuste
            frmGenerarCtaCteHistorica_ajuste.Show vbModal
            Set frmGenerarCtaCteHistorica_ajuste = Nothing
        Case "GENARCHTRANSPDT"
            Call GeneraArchivo
        Case "DETALLESALDOTIPORIG"
            frmGenerarCtaCteHistorica_ajuste.sOpcion = "2"
            Load frmGenerarCtaCteHistorica_ajuste
            frmGenerarCtaCteHistorica_ajuste.Show vbModal
            Set frmGenerarCtaCteHistorica_ajuste = Nothing
        Case "SALIR"
            Unload Me
    End Select
End Sub

Sub GeneraArchivo()

On Error GoTo errReporte
Dim mRs As ADODB.Recordset

Screen.MousePointer = vbHourglass
Dim sSQL As String
sSQL = "CN_Consulta_CtaCte_Saldo_Mensual_Soles   '$','$','$','$','$','$','$','$','$','$','$','$'"
sSQL = VBsprintf(sSQL, txtAno.Text, txtPeriodo.Text, txtCod_TipoOri.Text, txtCod_TipAnex.Text, txtCod_Anxo.Text, "", sPendCancelTodas, "", "", "", txtCuenta.Text, "6")


Set mRs = GetRecordset(cCONNECT, sSQL)

If mRs.EOF Then
    Aviso "No se ha encontrado información", 2
    Exit Sub
End If

Close #1

Dim SRUC As String
SRUC = DevuelveCampo("SELECT Num_Ruc FROM seg_empresas WHERE Cod_Empresa='" & vemp & "'", cSEGURIDAD)
'"20418108151"

If txtCod_TipoOri.Text = "CO" Then
    Open "c:\0662" + Trim(SRUC) + "335.txt" For Output As #1
End If
    
If txtCod_TipoOri.Text = "VN" Then
    Open "c:\0662" + Trim(SRUC) + "301.txt" For Output As #1

End If

Do While Not mRs.EOF
    Plin mRs!Datos
    mRs.MoveNext
Loop
mRs.Close
Set mRs = Nothing

Close #1
Call MsgBox("Proceso termino satisfactoriamente, se genero el arhivo en " + "c:\0660" + Trim(SRUC) + "335.txt", vbInformation, "Generacion Archivo")

Screen.MousePointer = vbDefault
Exit Sub
errReporte:
    Screen.MousePointer = vbDefault
    MsgBox err.Description, vbCritical, "Print Generacion Archivo"
End Sub

Private Sub FunctButt2_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case "IMPRIMIR"
    Call Reporte_Total
End Select
FraOrden.Visible = False
End Sub

Private Sub FunctButt3_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "ACEPTAR"
            CambiodeMoneda
        Case "CANCELAR"
            Me.fraMoneda.Visible = False
    End Select
End Sub


Private Sub TxtAno_GotFocus()
SelectionText txtAno
End Sub

Private Sub TxtAno_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    SendKeys "{TAB}"
End If
End Sub



Private Sub txtPeriodo_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        txtCod_Moneda.SetFocus
    End If
End Sub

Private Sub TxtPeriodo_Gotfocus()
    SelectionText txtPeriodo
End Sub

Private Sub TxtCod_Moneda_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        If Trim(txtCod_Moneda.Text) = "" Then
             Call MUESTRA_MONEDAS(3)
        Else
            Call MUESTRA_MONEDAS(1)
        End If
    End If
End Sub

Sub MUESTRA_MONEDAS(Tipo As Integer)
Dim strSQL As String
    Select Case Tipo
        Case 1:
                strSQL = "SELECT NOM_MONEDA from TG_MONEDA where COD_MONEDA = '" & txtCod_Moneda.Text & "'"
                txtNom_Moneda.Text = Trim(DevuelveCampo(strSQL, cCONNECT))
                txtNum_Ruc.SetFocus
        Case 2, 3:
                Dim oTipo As New frmBusqGeneral
                Dim Rs As New ADODB.Recordset
                Set oTipo.oParent = Me
                
                If Tipo = 2 Then
                    oTipo.sQuery = "SELECT cod_moneda as Código, NOM_MONEDA as Descripción FROM TG_MONEDA  WHERE NOM_MONEDA LIKE '" & Trim(txtNom_Moneda.Text) & "%'"
                Else
                    oTipo.sQuery = "SELECT cod_moneda as Código, NOM_MONEDA as Descripción FROM TG_MONEDA "
                End If
                
                oTipo.CARGAR_DATOS
                oTipo.Show 1
                If Codigo <> "" Then
                    txtCod_Moneda.Text = Trim(Codigo)
                    txtNom_Moneda.Text = Trim(Descripcion)
                    txtNum_Ruc.SetFocus
                End If
                Codigo = "": Descripcion = ""
                Set oTipo = Nothing
                Set Rs = Nothing
    End Select
End Sub


Private Sub txtNum_Ruc_GotFocus()
    SelectionText txtNum_Ruc
End Sub




Private Sub SeteaGrid1()
Dim oGroup As GridEX20.JSGroup
Dim oFormat As JSFormatStyle

Set oGroup = GridEX1.Groups.Add(GridEX1.Columns("DES_ANEXO").Index, jgexSortAscending)
Set oGroup = GridEX1.Groups.Add(GridEX1.Columns("DOCUMENTO").Index, jgexSortAscending)

If txtCod_TipAnex = "" Then
    GridEX1.DefaultGroupMode = jgexDGMCollapsed
Else
    GridEX1.DefaultGroupMode = jgexDGMCollapsed
End If
GridEX1.BackColorRowGroup = &H80000005

GridEX1.Columns("Des_Anexo").Visible = False
GridEX1.Columns("Cod_TipDoc").Visible = False
GridEX1.Columns("Ser_Docum").Visible = False
GridEX1.Columns("Num_Docum").Visible = False
GridEX1.Columns("Documento").Width = 2000
GridEX1.Columns("Cod_TipAnex").Visible = False
GridEX1.Columns("Cod_Anxo").Visible = False
GridEX1.Columns("Anexo").Width = 735
GridEX1.Columns("Num_Ruc").Width = 1380
GridEX1.Columns("Saldo_Inicial").Visible = False '.Width = 1500
GridEX1.Columns("Imp_Debe").Visible = False  '.Width = 1500
GridEX1.Columns("Imp_Haber").Visible = False  '.Width = 1500
GridEX1.Columns("Saldo_Final").Visible = False '.Width = 1500
GridEX1.Columns("Cod_TipoOri").Width = 990
GridEX1.Columns("Num_Corre").Width = 1500
GridEX1.Columns("Des_Anexo").Caption = "Des_Anexo"
GridEX1.Columns("Cod_TipDoc").Caption = "Cod_TipDoc"
GridEX1.Columns("Ser_Docum").Caption = "Ser_Docum"
GridEX1.Columns("Num_Docum").Caption = "Num_Docum"
GridEX1.Columns("Documento").Caption = "Documento"
GridEX1.Columns("Cod_TipAnex").Caption = "Cod_TipAnex"
GridEX1.Columns("Cod_Anxo").Caption = "Cod_Anxo"
GridEX1.Columns("Anexo").Caption = "Anexo"
GridEX1.Columns("Num_Ruc").Caption = "Num_Ruc"
GridEX1.Columns("Saldo_Inicial").Caption = "Saldo_Inicial"
GridEX1.Columns("Imp_Debe").Caption = "Imp_Debe"
GridEX1.Columns("Imp_Haber").Caption = "Imp_Haber"
GridEX1.Columns("Saldo_Final").Caption = "Saldo_Final"
GridEX1.Columns("Cod_TipoOri").Caption = "Cod_TipoOri"
GridEX1.Columns("Num_Corre").Caption = "Num_Corre"

GridEX1.Columns("Fec_EmiDoc").Width = 1050
GridEX1.Columns("Imp_Total").Width = 1305
GridEX1.Columns("Cod_Moneda").Width = 450
GridEX1.Columns("Cod_Ctacont").Width = 1050
GridEX1.Columns("Des_Ctacont").Width = 400
GridEX1.Columns("Periodo").Visible = False
GridEX1.Columns("Saldo_Inicial_Bruto").Visible = False
GridEX1.Columns("Imp_AcumDifCambioDebe").Visible = False
GridEX1.Columns("Imp_AcumDifCambioHaber").Visible = False
GridEX1.Columns("Imp_Debe_Bruto").Visible = False
GridEX1.Columns("Imp_DifCambioDebe").Visible = False
GridEX1.Columns("Imp_Haber_Bruto").Visible = False
GridEX1.Columns("Imp_DifCambioHaber").Visible = False
GridEX1.Columns("Saldo_Final_Bruto").Visible = False

GridEX1.Columns("Fec_EmiDoc").Caption = "F/Emisión"
GridEX1.Columns("Imp_Total").Caption = "Importe. Total"
GridEX1.Columns("Cod_Moneda").Caption = "Mon.Docum"

GridEX1.Columns("Imp_Total").Format = "#,###,###.00"

GridEX1.Columns("Saldo_inicial").Format = "#,###,###.00"
GridEX1.Columns("Imp_debe").Format = "#,###,###.00"
GridEX1.Columns("Imp_haber").Format = "#,###,###.00"
GridEX1.Columns("Saldo_final").Format = "#,###,###.00"

GridEX1.Columns("origen").Width = 400
GridEX1.Columns("Comp").Width = 550
GridEX1.Columns("tipo_cambio").Width = 700
GridEX1.Columns("imp_debe_soles").Width = 1200
GridEX1.Columns("imp_haber_soles").Width = 1200
GridEX1.Columns("imp_debe_dolares").Width = 1200
GridEX1.Columns("imp_haber_dolares").Width = 1200
GridEX1.Columns("imp_otros").Width = 1500

GridEX1.Columns("cod_moneda").ColPosition = 11
GridEX1.Columns("origen").ColPosition = 12
GridEX1.Columns("Comp").ColPosition = 13
GridEX1.Columns("tipo_cambio").ColPosition = 14
GridEX1.Columns("imp_debe_soles").ColPosition = 15
GridEX1.Columns("imp_haber_soles").ColPosition = 16
GridEX1.Columns("imp_debe_dolares").ColPosition = 17
GridEX1.Columns("imp_haber_dolares").ColPosition = 18
GridEX1.Columns("imp_otros").ColPosition = 19

GridEX1.Columns("imp_debe_soles").Format = "#,###,###.00"
GridEX1.Columns("imp_haber_soles").Format = "#,###,###.00"
GridEX1.Columns("imp_debe_dolares").Format = "#,###,###.00"
GridEX1.Columns("imp_haber_dolares").Format = "#,###,###.00"
GridEX1.Columns("imp_otros").Format = "#,###,###.00"

GridEX1.ContinuousScroll = True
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



Public Sub Buscar()
On Error GoTo dprDepurar

If txtNum_Ruc.Text = "" Then
    Aviso "Debe ingresar RUC/Anexo Contable", 1
    Exit Sub
End If


If opPendiente Then sPendCancelTodas = "P"
If opCanceladas Then sPendCancelTodas = "C"
If opTodas Then sPendCancelTodas = "T"

If UCase(txtCod_Moneda.Text) = "SOL" Then
    sSQL = "CN_Consulta_CtaCte_Saldo_Mensual_Soles   '$','$','$','$','$','$','$','$','$','$','$','$'"
    sSQL = VBsprintf(sSQL, txtAno.Text, txtPeriodo.Text, txtCod_TipoOri.Text, txtCod_TipAnex.Text, txtCod_Anxo.Text, "", sPendCancelTodas, "", "", "", txtCuenta.Text, "1")
End If

If UCase(txtCod_Moneda.Text) = "USD" Then
    sSQL = "CN_Consulta_CtaCte_Saldo_Mensual_Dolares '$','$','$','$','$','$','$','$','$','$','$','$'"
    sSQL = VBsprintf(sSQL, txtAno.Text, txtPeriodo.Text, txtCod_TipoOri.Text, txtCod_TipAnex.Text, txtCod_Anxo.Text, "", sPendCancelTodas, "", "", "", txtCuenta.Text, "1")
End If

GridEX1.DefaultGroupMode = jgexDGMCollapsed ' jgexDGMExpanded

Set GridEX1.ADORecordset = CargarRecordSetDesconectado(sSQL, cCONNECT)


SeteaGrid1


Exit Sub

dprDepurar:
errores err.Number
  
End Sub


Private Sub txtDes_Anexo_KeyPress(KeyAscii As Integer)
    GridEX1.ClearFields
    If KeyAscii = vbKeyReturn Then
        If Trim(txtDes_Anexo.Text) <> "" Then
            If Len(Trim(txtDes_Anexo)) > 2 Then
                Call Busca_Anexo(2, 1)
            Else
                Aviso "Debe ingresar al menos 3 caracteres del Nombre requerido", 1
                Exit Sub
            End If
        Else
            Aviso "Debe ingresar al menos 3 caracteres del Nombre requerido", 1
            Exit Sub
        End If
    End If
End Sub

Private Sub BUSCARUC(opcion As Integer)

On Error GoTo Fin
Dim strSQL As String
Dim oTipo As New frmBusqGeneral

    strSQL = "SELECT num_ruc as Ruc,Des_Anexo Descripcion FROM CN_AnexosContables "
    txtNum_Ruc = Trim(txtNum_Ruc)
    
    strSQL = strSQL & " where num_ruc like '%" & txtNum_Ruc & "%' and Cod_TipAnex ='" & IIf(txtCod_TipoOri = "VN", "C", "P") & "'"
    
    txtNum_Ruc = ""
        
    Set oTipo.oParent = Me
    
    oTipo.sQuery = strSQL
    oTipo.CARGAR_DATOS
    oTipo.DGridLista.Columns(1).Width = 4350.047
    oTipo.Show 1
    If Codigo <> "" Then
      txtNum_Ruc = Trim(Codigo)
      txtDes_Anexo = Trim(Descripcion)
      
      strSQL = "SELECT Cod_TipAnEx FROM CN_AnexosContables WHERE num_ruc = '" & txtNum_Ruc.Text & "' and Cod_TipAnex ='" & IIf(txtCod_TipoOri = "VN", "C", "P") & "'"
      txtCod_TipAnex.Text = Trim(DevuelveCampo(strSQL, cCONNECT))
      strSQL = "SELECT Cod_Anxo FROM CN_AnexosContables WHERE num_ruc = '" & txtNum_Ruc.Text & "' and Cod_TipAnex ='" & IIf(txtCod_TipoOri = "VN", "C", "P") & "'"
      txtCod_Anxo.Text = Trim(DevuelveCampo(strSQL, cCONNECT))
      
      SendKeys "{TAB}"
    End If
    Set oTipo = Nothing
    
Exit Sub
Resume
Fin:
    MsgBox err.Description & ", No se puede Continuar", vbExclamation + vbOKOnly, _
    "Búsqueda (" & opcion & ")"
End Sub


Private Sub txtNum_Ruc_KeyPress(KeyAscii As Integer)
  txtCod_Anxo.Text = ""
  If KeyAscii = 13 Then
    BUSCARUC 1
  End If
End Sub
Private Sub txtCod_TipDoc_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then

            Set frmBusqGeneral.oParent = Me
                frmBusqGeneral.sQuery = "SELECT COD_TIPDOC AS CODIGO, DES_TIPDOC AS DESCRIPCION , DOC_SUNAT AS TIPO FROM CN_TIPOSDOCUM WHERE COD_TIPDOC LIKE '%" & Trim(txtCod_TipDoc.Text) & "%'"
                frmBusqGeneral.CARGAR_DATOS
                frmBusqGeneral.Show 1
            If Codigo <> "" Then
                txtCod_TipDoc.Text = Codigo
                txtDes_TipDoc.Text = Descripcion
                txtSer_Docum.SetFocus
                
            Else
                txtCod_TipDoc.Text = ""
                txtDes_TipDoc.Text = ""
            End If
            Codigo = ""
            Descripcion = ""

    End If
End Sub


Private Sub txtSer_Docum_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        txtNum_Docum.SetFocus
    End If
End Sub

Private Sub txtNum_Docum_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        funcBuscar.SetFocus
    End If
End Sub


Sub Busca_Anexo(Tipo As Integer, Ubic As Integer)
Dim strSQL As String
Dim iLen As Integer
    Select Case Tipo
        Case 1:
                If Ubic = 1 Then
                    strSQL = "SELECT MIN(DATALENGTH(COD_ANXO)) FROM CN_AnexosContables"
                    iLen = Trim(DevuelveCampo(strSQL, cCONNECT))
                    
                    txtCod_Anxo.Text = Right(Repl("0", iLen) & txtCod_Anxo, iLen)
                    
                     
                     strSQL = "SELECT Des_Anexo FROM CN_AnexosContables WHERE Cod_TipAnEX = '" & txtCod_TipAnex.Text & "' AND Cod_Anxo = '" & txtCod_Anxo.Text & "'"
                     txtDes_Anexo.Text = Trim(DevuelveCampo(strSQL, cCONNECT))
                     funcBuscar.SetFocus
                     
                     Exit Sub
                     
                Else
                End If
        Case 2:
        
                Dim oTipo As New frmBusqGeneral
                Dim Rs As New ADODB.Recordset
                Set oTipo.oParent = Me
                If Ubic = 1 Then
                    oTipo.sQuery = "SELECT Cod_Anxo as Código, Des_Anexo as Descripción FROM CN_AnexosContables WHERE Cod_TipAnEX = '" & txtCod_TipAnex.Text & "' AND Des_Anexo like '%" & Trim(txtDes_Anexo.Text) & "%'"
                Else
                End If
                oTipo.CARGAR_DATOS
                oTipo.Top = txtDes_Anexo.Top + txtDes_Anexo.Height
                oTipo.Left = txtDes_Anexo.Left
                oTipo.DGridLista.Columns(2).Width = 4800
                oTipo.Show 1
                If Codigo <> "" Then
                    If Ubic = 1 Then
                        txtCod_Anxo.Text = Trim(Codigo)
                        txtDes_Anexo.Text = Trim(Descripcion)
                        strSQL = "SELECT num_ruc FROM CN_AnexosContables WHERE Cod_TipAnEX = '" & txtCod_TipAnex.Text & "' AND Cod_Anxo = '" & txtCod_Anxo.Text & "'"
                        txtNum_Ruc = Trim(DevuelveCampo(strSQL, cCONNECT))

                        funcBuscar.SetFocus
                    Else
                    End If
                End If
                Set oTipo = Nothing
                Set Rs = Nothing
                
    End Select
    
End Sub


Sub MUESTRA_TIPO_ORIGEN(Tipo As Integer)
Dim strSQL As String
    Select Case Tipo
        Case 1:
                strSQL = "SELECT DES_TIPOORI from CN_TIPO_ORIGEN where COD_TIPOORI = '" & txtCod_TipoOri.Text & "'"
                txtDes_TipoOri.Text = Trim(DevuelveCampo(strSQL, cCONNECT))
                txtNum_Ruc.SetFocus
        Case 2, 3:
                Dim oTipo As New frmBusqGeneral
                Dim Rs As New ADODB.Recordset
                Set oTipo.oParent = Me
                
                If Tipo = 2 Then
                    oTipo.sQuery = "SELECT COD_TIPOORI as Código, DES_TIPOORI as Descripción FROM CN_TIPO_ORIGEN WHERE COD_TIPOORI LIKE '" & Trim(txtDes_TipoOri.Text) & "%'"
                Else
                    oTipo.sQuery = "SELECT COD_TIPOORI as Código, DES_TIPOORI as Descripción FROM CN_TIPO_ORIGEN "
                End If
                
                oTipo.CARGAR_DATOS
                oTipo.Show 1
                If Codigo <> "" Then
                    txtCod_TipoOri.Text = Trim(Codigo)
                    txtDes_TipoOri.Text = Trim(Descripcion)
                    If txtCod_TipoOri.Text = "CO" Then
                        txtCod_TipAnex = "P"
                    End If
                    If txtCod_TipoOri.Text = "VN" Then
                        txtCod_TipAnex = "C"
                    End If
                    If txtCod_TipoOri.Text = "FI" Then
                        txtCod_TipAnex = "P"
                    End If
                    
                    txtNum_Ruc.SetFocus
                End If
                Codigo = "": Descripcion = ""
                Set oTipo = Nothing
                Set Rs = Nothing
    End Select
End Sub


Private Sub txtCod_TipoOri_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        If Trim(txtCod_TipoOri.Text) = "" Then
             Call MUESTRA_TIPO_ORIGEN(3)
        Else
            Call MUESTRA_TIPO_ORIGEN(1)
        End If
    End If
End Sub



Private Sub txtCuenta_GotFocus()
    SelectionText txtCuenta
End Sub

Private Sub txtCuenta_KeyDown(KeyCode As Integer, Shift As Integer)
If KeyCode = 40 Then
        txtDes_Cuenta.SetFocus
End If
End Sub

Private Sub txtCuenta_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn And txtCuenta <> "" Then
        If RTrim(txtCuenta.Text) = "" Then
            BUSCA_CUENTACONTABLE 3
        Else
            BUSCA_CUENTACONTABLE 1
        End If
    Else
        If KeyAscii = vbKeyReturn Then
            funcBuscar.SetFocus
        End If
    End If
End Sub


Private Sub BUSCA_CUENTACONTABLE(Tipo As Integer)
On Error GoTo errx
Dim strSQL  As String

    Select Case Tipo
    Case 1:
        strSQL = "SELECT COD_CTACONT as 'Código', DES_CTACONT as 'Descripción' " & _
                 "FROM CN_PLANCONTABLE WHERE ANO = '" & txtAno & "' AND  COD_CTACONT like '" & Trim(txtCuenta.Text) & "%' ORDER BY COD_CTACONT "
                
    Case 2, 3:
            strSQL = "SELECT COD_CTACONT AS 'Código', " & _
            " DES_CTACONT as 'Descripción' " & _
            "FROM CN_PLANCONTABLE " & _
            "WHERE ANO = '" & txtAno & "' AND  DES_CTACONT LIKE '%" & Trim(Me.txtDes_Cuenta.Text) _
            & "%' AND DATALENGTH(RTRIM(COD_CTACONT)) = 8 ORDER BY 2"
    End Select
    
    With frmBusqGeneral3
        .Caption = "Buscar Cuenta"
        .sQuery = strSQL
        .CARGAR_DATOS
        Set .oParent = Me
        
        .gexLista.Columns("Código").Caption = "Código"
        .gexLista.Columns("Descripción").Caption = "Desc. Cuenta"
        
        .gexLista.Columns("Descripción").Width = 4800
                
        If .gexLista.RowCount > 1 Then
            .Show vbModal
        Else
            Codigo = .gexLista.Value(.gexLista.Columns("Código").Index)
            Descripcion = .gexLista.Value(.gexLista.Columns("Descripción").Index)
        End If
        
        If .gexLista.RowCount > 0 And Not .bCancel Then
            txtCuenta = Codigo
            txtDes_Cuenta = Descripcion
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

Private Sub Reporte_Total()
Dim vOpcion As String, vOrden As String
Dim oo As Object
Dim Ruta As String, iResp As Integer
On Error GoTo errReporte

If opPendiente Then sPendCancelTodas = "P"
If opCanceladas Then sPendCancelTodas = "C"
If opTodas Then sPendCancelTodas = "T"
If OptCta Then
    vOrden = "2"
ElseIf OptDocum Then
    vOrden = "3"
Else
    vOrden = "4"
End If

If UCase(txtCod_Moneda.Text) = "SOL" Then
    strSQL = "CN_Consulta_CtaCte_Saldo_Mensual_Soles   '$','$','$','$','$','$','$','$','$','$','$','$'"
    strSQL = VBsprintf(strSQL, txtAno.Text, txtPeriodo.Text, txtCod_TipoOri.Text, "", "", "", sPendCancelTodas, "", "", "", txtCuenta.Text, vOrden)
End If

If UCase(txtCod_Moneda.Text) = "USD" Then
    strSQL = "CN_Consulta_CtaCte_Saldo_Mensual_Dolares '$','$','$','$','$','$','$','$','$','$','$','$'"
    strSQL = VBsprintf(strSQL, txtAno.Text, txtPeriodo.Text, txtCod_TipoOri.Text, "", "", "", sPendCancelTodas, "", "", "", txtCuenta.Text, vOrden)
End If

iResp = MsgBox("¿Desea Imprimir usando Microsoft Excel?", vbQuestion + vbYesNo, "Reporte Totales")

'Ruta = vRuta & "\RptCtaCteClientes_General.xlt"
If OptCta.Value Then
    Ruta = vRuta & "\RptCtaCteClientes." & IIf((iResp = vbYes), "xlt", "OTS")
Else
    Ruta = vRuta & "\RptCtaCteClientes_x_cta." & IIf((iResp = vbYes), "xlt", "OTS")
End If

If iResp = vbYes Then
    Set oo = CreateObject("excel.application")
    oo.workbooks.Open Ruta
    oo.Visible = False
    oo.DisplayAlerts = False
    oo.Visible = True
    oo.run "Reporte", strSQL, cCONNECT, DevuelveCampo("select nom_periodo from cn_periodos where periodo='" & Trim(txtPeriodo.Text) & "'", cCONNECT) & Space(1) & Trim(txtAno.Text)
Else
    Set oo = CreateObject("ooBusiness.Calc")
    oo.OfficeTemplateSheet = Ruta
    oo.OfficeDocumentSheet = Replace(Ruta, ".OTS", Format(Now, "YYYYMMDDHHMMSSMM") & ".ods")
    oo.MacroLibraryName = "Library1"
    oo.MacroModuleName = "Module1"
    oo.MacroName = "Reporte"
    oo.run strSQL, cCONNECT, DevuelveCampo("select nom_periodo from cn_periodos where periodo='" & Trim(txtPeriodo.Text) & "'", cCONNECT) & Space(1) & Trim(txtAno.Text)
End If
Set oo = Nothing

Exit Sub
errReporte:
    MsgBox err.Description, vbCritical, "Print Voucher Finanzas"
End Sub



Private Sub GridEX1_RowFormat(RowBuffer As GridEX20.JSRowData)
Dim strGroupCaption As String

    If RowBuffer.RowType = jgexRowTypeGroupHeader Then
        strGroupCaption = RTrim(RowBuffer.GroupCaption)
        
        If RowBuffer.GroupLevel = 2 Then
            strGroupCaption = strGroupCaption & "    SOLES [ S.Inicial: " & RowBuffer.GetSubTotal(GridEX1.Columns("Saldo_Inicial").Index, jgexMin)
            strGroupCaption = strGroupCaption & " Debe : " & RowBuffer.GetSubTotal(GridEX1.Columns("Imp_Debe").Index, jgexMin)
            strGroupCaption = strGroupCaption & " Haber: " & RowBuffer.GetSubTotal(GridEX1.Columns("Imp_Haber").Index, jgexMin)
            strGroupCaption = strGroupCaption & " S.Final: " & RowBuffer.GetSubTotal(GridEX1.Columns("Saldo_Final").Index, jgexMin) & " ]  "
            
            strGroupCaption = strGroupCaption & " DOLARES [ S.Inicial: " & RowBuffer.GetSubTotal(GridEX1.Columns("Dol_Saldo_Inicial").Index, jgexMin)
            strGroupCaption = strGroupCaption & " Debe : " & RowBuffer.GetSubTotal(GridEX1.Columns("Dol_Imp_Debe").Index, jgexMin)
            strGroupCaption = strGroupCaption & " Haber: " & RowBuffer.GetSubTotal(GridEX1.Columns("Dol_Imp_Haber").Index, jgexMin)
            strGroupCaption = strGroupCaption & " S.Final: " & RowBuffer.GetSubTotal(GridEX1.Columns("Dol_Saldo_Final").Index, jgexMin) & " ] "
            
        End If
        
        RowBuffer.GroupCaption = strGroupCaption
        
    End If
End Sub

Private Sub LoadCambiarMoneda()
Dim oo As Object
On Error GoTo errReporte

sCod_Tipo_Ori_tempo = GridEX1.Value(GridEX1.Columns("COD_TIPOORI").Index)
sNum_corre_Tempo = GridEX1.Value(GridEX1.Columns("NUM_CORRE").Index)

txtcod_moneda2.Text = GridEX1.Value(GridEX1.Columns("COD_MONEDA").Index)
txtNom_moneda2.Text = GridEX1.Value(GridEX1.Columns("NOM_MONEDA").Index)
fraMoneda.Visible = True

Exit Sub
errReporte:
    MsgBox err.Description, vbCritical, "load cambiar moneda"
End Sub

Private Sub TxtCod_Moneda2_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        If Trim(txtcod_moneda2.Text) = "" Then
             Call MUESTRA_MONEDAS2(3)
        Else
            Call MUESTRA_MONEDAS2(1)
        End If
    End If
End Sub

Sub MUESTRA_MONEDAS2(Tipo As Integer)
Dim strSQL As String
    Select Case Tipo
        Case 1:
                strSQL = "SELECT NOM_MONEDA from TG_MONEDA where COD_MONEDA = '" & txtcod_moneda2.Text & "'"
                txtNom_moneda2.Text = Trim(DevuelveCampo(strSQL, cCONNECT))
                FunctButt3.SetFocus
        Case 2, 3:
                Dim oTipo As New frmBusqGeneral
                Dim Rs As New ADODB.Recordset
                Set oTipo.oParent = Me
                
                If Tipo = 2 Then
                    oTipo.sQuery = "SELECT cod_moneda as Código, NOM_MONEDA as Descripción FROM TG_MONEDA  WHERE NOM_MONEDA LIKE '" & Trim(txtNom_moneda2.Text) & "%'"
                Else
                    oTipo.sQuery = "SELECT cod_moneda as Código, NOM_MONEDA as Descripción FROM TG_MONEDA "
                End If
                
                oTipo.CARGAR_DATOS
                oTipo.Show 1
                If Codigo <> "" Then
                    txtcod_moneda2.Text = Trim(Codigo)
                    txtNom_moneda2.Text = Trim(Descripcion)
                    FunctButt3.SetFocus
                End If
                Codigo = "": Descripcion = ""
                Set oTipo = Nothing
                Set Rs = Nothing
    End Select
End Sub

Private Function CambiodeMoneda() As Boolean
On Error GoTo errReporte
Dim sSQL As String

If RTrim(txtcod_moneda2.Text) = "" Then
    Call Aviso("Moneda es Obligatorio", 1)
    Exit Function
End If

sSQL = "CN_DOCUM_CAMBIO_MONEDA_ORIGEN '" & sCod_Tipo_Ori_tempo & "','" & sNum_corre_Tempo & "','" & txtcod_moneda2.Text & "','" & vusu & "','" & ComputerName() & "'"

ExecuteCommandSQL cCONNECT, sSQL

fraMoneda.Visible = False

Buscar

Exit Function
errReporte:
    MsgBox err.Description, vbCritical, "load cambiar moneda"
End Function

Private Sub Reporte()
Dim oo As Object
Dim Ruta As String, iResp As Integer
On Error GoTo errReporte

If opPendiente Then sPendCancelTodas = "P"
If opCanceladas Then sPendCancelTodas = "C"
If opTodas Then sPendCancelTodas = "T"

If UCase(txtCod_Moneda.Text) = "SOL" Then
    strSQL = "CN_Consulta_CtaCte_Saldo_Mensual_Soles   '$','$','$','$','$','$','$','$','$','$','$','$'"
    strSQL = VBsprintf(strSQL, txtAno.Text, txtPeriodo.Text, txtCod_TipoOri.Text, txtCod_TipAnex.Text, txtCod_Anxo.Text, "", sPendCancelTodas, "", "", "", txtCuenta.Text, "2")
End If

If UCase(txtCod_Moneda.Text) = "USD" Then
    strSQL = "CN_Consulta_CtaCte_Saldo_Mensual_Dolares '$','$','$','$','$','$','$','$','$','$','$','$'"
    strSQL = VBsprintf(strSQL, txtAno.Text, txtPeriodo.Text, txtCod_TipoOri.Text, txtCod_TipAnex.Text, txtCod_Anxo.Text, "", sPendCancelTodas, "", "", "", txtCuenta.Text, "2")
End If

iResp = MsgBox("¿Desea imprimir usando Microsoft Excel?", vbYesNo + vbQuestion, "Imprimir Cuenta Corriente")

Ruta = vRuta & "\RptCtaCteClientes." & IIf((iResp = vbYes), "xlt", "OTS")

If iResp = vbYes Then
    Set oo = CreateObject("excel.application")
    oo.workbooks.Open Ruta
    oo.Visible = False
    oo.DisplayAlerts = False
    oo.run "Reporte", strSQL, cCONNECT, DevuelveCampo("select nom_periodo from cn_periodos where periodo='" & Trim(txtPeriodo.Text) & "'", cCONNECT) & Space(1) & Trim(txtAno.Text)
    oo.Visible = True
Else
    Set oo = CreateObject("ooBusiness.Calc")
    oo.OfficeTemplateSheet = Ruta
    oo.OfficeDocumentSheet = Replace(Ruta, ".OTS", Format(Now, "YYYYMMDDHHMMSSMM") & ".ods")
    oo.MacroLibraryName = "Library1"
    oo.MacroModuleName = "Module1"
    oo.MacroName = "Reporte"
    oo.run strSQL, cCONNECT, DevuelveCampo("select nom_periodo from cn_periodos where periodo='" & Trim(txtPeriodo.Text) & "'", cCONNECT) & Space(1) & Trim(txtAno.Text)
End If
Set oo = Nothing

Exit Sub
errReporte:
    MsgBox err.Description, vbCritical, "Print Voucher Finanzas"
End Sub

'****************************************************************************************************************************************************************************************************************************
'==> IMPRESION
'****************************************************************************************************************************************************************************************************************************


Private Sub optOPCION_Click(Index As Integer)
    iOpcionImpresion = Index
End Sub

Private Sub cmdaceptar_Click()
    Call Reporte2
End Sub

Private Sub cmdcancelar_Click()
    optOPCION(0).Value = True
    famImpresion.Visible = False
End Sub

Private Sub Reporte2()
Dim oo As Object
Dim flag As String, sqlReporte2 As String
Dim orden As String, sRuta As String
    
    If opPendiente.Value = True Then
        flag = "P"
    Else
        If opCanceladas.Value = True Then
            flag = "C"
        Else
            flag = "T"
        End If
    End If
    
    On Error GoTo AceptarErr

    Screen.MousePointer = 11
    
    Dim sOpcion As String
    sOpcion = optOPCION(iOpcionImpresion).Tag
    
    sqlReporte2 = "CN_Consulta_CtaCte_Saldo_Mensual_Soles '" & Trim(txtAno.Text) & _
                  "','" & Trim(txtPeriodo.Text) & "','" & Trim(txtCod_TipoOri.Text) & "', '','',''," & flag & _
                  ",'','','','" & RTrim(txtCuenta.Text) & "','" & sOpcion & "'"
    
    If MsgBox("Desea Impimir con Microsoft Excel?", vbYesNo + vbQuestion, "Resumen x Anexo") = vbYes Then
        
        Set oo = CreateObject("excel.application")
        oo.workbooks.Open vRuta & "\RptResumen_cuenta corriente_anexo.XLT"
        oo.Visible = True
        oo.run "Reporte", cCONNECT, sqlReporte2, txtAno.Text, txtPeriodo.Text
        
        oo.Visible = True
    Else
        sRuta = vRuta & "\RptResumen_cuenta corriente_anexo.OTS"
        Set oo = CreateObject("ooBusiness.Calc")
        oo.OfficeTemplateSheet = sRuta
        oo.OfficeDocumentSheet = Replace(sRuta, ".OTS", Format(Now, "YYYYMMDDHHMMSSMM") & ".ods")
        oo.MacroLibraryName = "Library1"
        oo.MacroModuleName = "Module1"
        oo.MacroName = "Reporte"
        
        oo.run cCONNECT, sqlReporte2, txtAno.Text, txtPeriodo.Text
        
        oo.Visible = True
    End If
    
    Screen.MousePointer = 0
    Set oo = Nothing
Exit Sub
AceptarErr:
    MsgBox err.Description, vbCritical
    Screen.MousePointer = 0
End Sub



