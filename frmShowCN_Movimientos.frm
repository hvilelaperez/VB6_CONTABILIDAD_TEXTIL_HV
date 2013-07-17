VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.ocx"
Begin VB.Form frmShowCN_Movimientos 
   Caption         =   "Registro de Movimientos Contables"
   ClientHeight    =   9375
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   12165
   LinkTopic       =   "Form1"
   ScaleHeight     =   9375
   ScaleWidth      =   12165
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame fraDatos 
      Caption         =   "Argumentos de Búsqueda"
      Height          =   1980
      Left            =   90
      TabIndex        =   6
      Top             =   15
      Width           =   12045
      Begin VB.TextBox txtRuc 
         BackColor       =   &H80000014&
         Height          =   285
         Left            =   1575
         MaxLength       =   11
         TabIndex        =   37
         Top             =   1560
         Visible         =   0   'False
         Width           =   1380
      End
      Begin VB.TextBox txtCod_TipAne 
         BackColor       =   &H80000014&
         Height          =   285
         Left            =   1575
         MaxLength       =   2
         TabIndex        =   34
         Top             =   1110
         Visible         =   0   'False
         Width           =   360
      End
      Begin VB.TextBox txtDes_Anexo 
         BackColor       =   &H80000014&
         Height          =   285
         Left            =   2580
         MaxLength       =   30
         TabIndex        =   36
         Top             =   1110
         Visible         =   0   'False
         Width           =   3195
      End
      Begin VB.TextBox txtCod_Anexo 
         BackColor       =   &H80000014&
         Height          =   285
         Left            =   1960
         MaxLength       =   4
         TabIndex        =   35
         Top             =   1110
         Visible         =   0   'False
         Width           =   600
      End
      Begin VB.OptionButton optAnexo 
         Caption         =   "Anexo :"
         Height          =   345
         Left            =   120
         TabIndex        =   39
         Top             =   1080
         Visible         =   0   'False
         Width           =   1440
      End
      Begin VB.TextBox txtNumCorre 
         Height          =   300
         Left            =   9240
         TabIndex        =   33
         Top             =   1200
         Visible         =   0   'False
         Width           =   1455
      End
      Begin VB.TextBox txtNum_Importacion 
         Height          =   285
         Left            =   7320
         TabIndex        =   8
         Top             =   720
         Width           =   1320
      End
      Begin MSComCtl2.DTPicker DTPFechaIni 
         Height          =   300
         Left            =   7320
         TabIndex        =   11
         Top             =   285
         Width           =   1350
         _ExtentX        =   2381
         _ExtentY        =   529
         _Version        =   393216
         Format          =   106627073
         CurrentDate     =   38325
      End
      Begin VB.TextBox txtDes_TipoOri 
         Height          =   300
         Left            =   7680
         TabIndex        =   32
         Top             =   1200
         Visible         =   0   'False
         Width           =   1530
      End
      Begin VB.TextBox txtCod_TipoOri 
         Height          =   300
         Left            =   7320
         TabIndex        =   31
         Top             =   1200
         Visible         =   0   'False
         Width           =   375
      End
      Begin VB.OptionButton optCorre 
         Caption         =   "Correlativo"
         Height          =   255
         Left            =   6000
         TabIndex        =   30
         Top             =   1200
         Visible         =   0   'False
         Width           =   1095
      End
      Begin VB.Frame fraFiltroCuenta 
         Caption         =   "Filtrar por "
         Height          =   690
         Left            =   120
         TabIndex        =   26
         Top             =   3600
         Visible         =   0   'False
         Width           =   8055
         Begin VB.TextBox txtCuenta 
            Height          =   285
            Left            =   1305
            TabIndex        =   28
            Top             =   225
            Width           =   1290
         End
         Begin VB.TextBox txtDes_Cuenta 
            Height          =   285
            Left            =   2685
            TabIndex        =   27
            Top             =   225
            Width           =   5145
         End
         Begin VB.Label Label5 
            AutoSize        =   -1  'True
            Caption         =   "Cuenta"
            Height          =   195
            Left            =   135
            TabIndex        =   29
            Top             =   270
            Width           =   510
         End
      End
      Begin VB.Frame fraFiltroAnalisis 
         Caption         =   "Filtrar por"
         Height          =   795
         Left            =   105
         TabIndex        =   17
         Top             =   2640
         Visible         =   0   'False
         Width           =   10545
         Begin VB.TextBox txtCod_TipAne2 
            BackColor       =   &H80000014&
            Height          =   285
            Left            =   3735
            MaxLength       =   2
            TabIndex        =   22
            Text            =   "P"
            Top             =   300
            Width           =   360
         End
         Begin VB.TextBox txtDes_TipAne2 
            BackColor       =   &H80000014&
            Height          =   285
            Left            =   4170
            MaxLength       =   30
            TabIndex        =   21
            Text            =   "PROVEEDOR"
            Top             =   300
            Width           =   855
         End
         Begin VB.TextBox txtDes_Anexo2 
            BackColor       =   &H80000014&
            Height          =   285
            Left            =   6315
            MaxLength       =   30
            TabIndex        =   20
            Top             =   315
            Width           =   4110
         End
         Begin VB.TextBox txtCod_Anexo2 
            BackColor       =   &H80000014&
            Height          =   285
            Left            =   5670
            MaxLength       =   4
            TabIndex        =   19
            Top             =   315
            Width           =   600
         End
         Begin VB.TextBox txtRuc2 
            BackColor       =   &H80000014&
            Height          =   285
            Left            =   1455
            MaxLength       =   11
            TabIndex        =   18
            Top             =   270
            Width           =   1650
         End
         Begin VB.Label Label3 
            Caption         =   "Cod.Análisis"
            Height          =   300
            Left            =   285
            TabIndex        =   25
            Tag             =   "Anexo Type"
            Top             =   315
            Width           =   1050
         End
         Begin VB.Label Label8 
            Caption         =   "Tipo Anexo :"
            Height          =   420
            Left            =   3210
            TabIndex        =   24
            Tag             =   "Anexo Type"
            Top             =   285
            Width           =   600
         End
         Begin VB.Label lblAnexo 
            Caption         =   "Anexo :"
            Height          =   195
            Left            =   5115
            TabIndex        =   23
            Tag             =   "Anexo"
            Top             =   315
            Width           =   555
         End
      End
      Begin VB.TextBox txtPeriodo 
         BackColor       =   &H80000014&
         Height          =   285
         Left            =   2190
         MaxLength       =   2
         TabIndex        =   3
         Top             =   690
         Width           =   360
      End
      Begin VB.TextBox txtAno 
         BackColor       =   &H80000014&
         Height          =   285
         Left            =   1575
         MaxLength       =   4
         TabIndex        =   2
         Top             =   690
         Width           =   540
      End
      Begin VB.TextBox TxtDes_SubDiario 
         Height          =   285
         Left            =   2175
         TabIndex        =   1
         Top             =   300
         Width           =   3600
      End
      Begin VB.TextBox TxtCod_SubDiario 
         Height          =   285
         Left            =   1575
         TabIndex        =   0
         Top             =   285
         Width           =   495
      End
      Begin VB.TextBox TxtNum_Registro 
         Height          =   285
         Left            =   4005
         TabIndex        =   4
         Top             =   705
         Width           =   645
      End
      Begin VB.OptionButton OptFecha 
         Caption         =   "Rango Fecha Asientos"
         Height          =   540
         Left            =   6000
         TabIndex        =   10
         Top             =   180
         Width           =   1425
      End
      Begin VB.OptionButton optImportacion 
         Caption         =   "Número de Importación"
         Height          =   540
         Left            =   6000
         TabIndex        =   9
         Top             =   630
         Width           =   1425
      End
      Begin VB.OptionButton optDiario 
         Caption         =   "Sub Diario"
         Height          =   345
         Left            =   105
         TabIndex        =   7
         Top             =   270
         Value           =   -1  'True
         Width           =   1440
      End
      Begin FunctionsButtons.FunctButt FunctButt2 
         Height          =   495
         Left            =   10680
         TabIndex        =   5
         Top             =   330
         Width           =   1245
         _ExtentX        =   2196
         _ExtentY        =   873
         Custom          =   "0~0~BUSCAR~Verdadero~Verdadero~&Buscar~0~0~1~~0~Falso~Falso~&Buscar~"
         Orientacion     =   1
         Style           =   0
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1200
         ControlHeigth   =   490
         ControlSeparator=   110
      End
      Begin MSComCtl2.DTPicker DTPFechaFin 
         Height          =   300
         Left            =   8760
         TabIndex        =   12
         Top             =   285
         Width           =   1350
         _ExtentX        =   2381
         _ExtentY        =   529
         _Version        =   393216
         Format          =   106627073
         CurrentDate     =   38325
      End
      Begin VB.TextBox txtAno_Anexo 
         BackColor       =   &H80000014&
         Height          =   285
         Left            =   4695
         MaxLength       =   4
         TabIndex        =   38
         Top             =   1560
         Visible         =   0   'False
         Width           =   540
      End
      Begin VB.Label Label6 
         Caption         =   "R.U.C. :"
         Height          =   210
         Left            =   390
         TabIndex        =   41
         Tag             =   "Document Type"
         Top             =   1590
         Visible         =   0   'False
         Width           =   1230
      End
      Begin VB.Label Label4 
         Caption         =   "Año:"
         Height          =   210
         Left            =   3510
         TabIndex        =   40
         Tag             =   "Document Type"
         Top             =   1590
         Visible         =   0   'False
         Width           =   1230
      End
      Begin VB.Label Label1 
         Caption         =   "Año / Período:"
         Height          =   210
         Left            =   390
         TabIndex        =   16
         Tag             =   "Document Type"
         Top             =   720
         Width           =   1230
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Nro Asiento"
         Height          =   195
         Left            =   3015
         TabIndex        =   13
         Top             =   765
         Width           =   825
      End
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   7215
      Left            =   120
      TabIndex        =   14
      Top             =   2040
      Width           =   10680
      _ExtentX        =   18838
      _ExtentY        =   12726
      Version         =   "2.0"
      AutomaticSort   =   -1  'True
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      MethodHoldFields=   -1  'True
      Options         =   8
      RecordsetType   =   1
      GroupByBoxVisible=   0   'False
      ImageCount      =   1
      ImagePicture1   =   "frmShowCN_Movimientos.frx":0000
      DataMode        =   1
      ColumnHeaderHeight=   285
      ColumnsCount    =   4
      Column(1)       =   "frmShowCN_Movimientos.frx":0352
      Column(2)       =   "frmShowCN_Movimientos.frx":041A
      Column(3)       =   "frmShowCN_Movimientos.frx":04BE
      Column(4)       =   "frmShowCN_Movimientos.frx":0562
      FormatStylesCount=   8
      FormatStyle(1)  =   "frmShowCN_Movimientos.frx":063E
      FormatStyle(2)  =   "frmShowCN_Movimientos.frx":0776
      FormatStyle(3)  =   "frmShowCN_Movimientos.frx":0826
      FormatStyle(4)  =   "frmShowCN_Movimientos.frx":08DA
      FormatStyle(5)  =   "frmShowCN_Movimientos.frx":09B2
      FormatStyle(6)  =   "frmShowCN_Movimientos.frx":0A6A
      FormatStyle(7)  =   "frmShowCN_Movimientos.frx":0B4A
      FormatStyle(8)  =   "frmShowCN_Movimientos.frx":1002
      ImageCount      =   1
      ImagePicture(1) =   "frmShowCN_Movimientos.frx":144E
      PrinterProperties=   "frmShowCN_Movimientos.frx":17A0
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   5445
      Left            =   10800
      TabIndex        =   15
      Top             =   2040
      Width           =   1245
      _ExtentX        =   2196
      _ExtentY        =   9472
      Custom          =   $"frmShowCN_Movimientos.frx":1978
      Orientacion     =   1
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1200
      ControlHeigth   =   550
      ControlSeparator=   50
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   945
      Top             =   5010
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "frmShowCN_Movimientos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public oParent As Object
Public Codigo As String
Public Descripcion As String
Public TipoAdd As String
Public sCod_Sucursal As String
Public sCalendarioAjuste As String
Dim strSQL As String
Dim rstAux As ADODB.Recordset
Public sopcion  As String
Public bConversionMoneda As Boolean

Private Sub Form_Load()
    TxtAno = sAnoContableVigente
    TxtPeriodo = sPeriodoContableVigente
    
    DTPFechaIni = "01 " & Format(Date, "mmm yyyy")
    DTPFechaFin = Date
    
    sopcion = "1"
'    txtCod_TipAne.Text = "P"
    
    sCalendarioAjuste = "C"
    Me.FunctButt1.FunctionsUser = get_botones1(Me, vper, vemp, Me.Name)
    
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "ADICIONAR"
            Load frmCN_Movimientos
            frmCN_Movimientos.sCod_Empresa = vemp
            frmCN_Movimientos.sCod_Sucursal = sCod_Sucursal
            frmCN_Movimientos.sACCION = "I"
            frmCN_Movimientos.bFlg_ConversionMoneda = bConversionMoneda
            frmCN_Movimientos.TxtCod_SubDiario = TxtCod_SubDiario.Text
            frmCN_Movimientos.TxtDes_SubDiario = TxtDes_SubDiario.Text
            frmCN_Movimientos.DTPFecha = Date
            frmCN_Movimientos.dtpFechaCreacion = Date
            frmCN_Movimientos.txtTipo_Cambio = FixNulos(DevuelveCampo("SELECT TIPO_VENTA FROM CN_TIPOCAMBIO WHERE FECHA ='" & frmCN_Movimientos.DTPFecha & "'", cCONNECT), vbString)
            frmCN_Movimientos.TxtAno = TxtAno.Text
            frmCN_Movimientos.TxtPeriodo = TxtPeriodo.Text
            frmCN_Movimientos.sCod_TipoDiario = TxtCod_SubDiario
            frmCN_Movimientos.sAno_Registro = TxtAno
            frmCN_Movimientos.sPeriodo_Registro = TxtPeriodo
            
            frmCN_Movimientos.sCalendarioAjuste = sCalendarioAjuste
            Set frmCN_Movimientos.oParent = Me
            frmCN_Movimientos.Buscar
            frmCN_Movimientos.Show vbModal
            Set frmCN_Movimientos = Nothing
            
            
        Case "MODIFICAR"
            If GridEX1.RowCount = 0 Then Exit Sub
            Load frmCN_Movimientos
            frmCN_Movimientos.sCod_Empresa = vemp
            frmCN_Movimientos.sCod_Sucursal = sCod_Sucursal
            frmCN_Movimientos.bFlg_ConversionMoneda = bConversionMoneda
'            frmCN_Movimientos.TxtCod_SubDiario = GridEX1.Value(GridEX1.Columns("COD_TIPODIARIO").Index)
'            frmCN_Movimientos.TxtDes_SubDiario = GridEX1.Value(GridEX1.Columns("DES_TIPODIARIO").Index)
            frmCN_Movimientos.TxtAno = GridEX1.Value(GridEX1.Columns("ANO").Index)
            frmCN_Movimientos.TxtPeriodo = GridEX1.Value(GridEX1.Columns("PERIODO").Index)
            frmCN_Movimientos.TxtNum_Registro = GridEX1.Value(GridEX1.Columns("NUM_REGISTRO").Index)
            frmCN_Movimientos.DTPFecha = GridEX1.Value(GridEX1.Columns("FEC_TRANSACCION").Index)
            frmCN_Movimientos.txtTipo_Cambio = GridEX1.Value(GridEX1.Columns("TIPO_CAMBIO").Index)
            frmCN_Movimientos.txtTipo_Cambio_Otros = GridEX1.Value(GridEX1.Columns("TIPO_CAMBIO_OTROS").Index)
            frmCN_Movimientos.txtCod_Moneda = GridEX1.Value(GridEX1.Columns("COD_MONEDA_DEFAULT").Index)
            frmCN_Movimientos.txtNom_Moneda = GridEX1.Value(GridEX1.Columns("NOM_MONEDA").Index)
            frmCN_Movimientos.txtGlosa = GridEX1.Value(GridEX1.Columns("GLOSA").Index)
            frmCN_Movimientos.txtCod_UsuarioCreacion = GridEX1.Value(GridEX1.Columns("COD_USUARIO_ULTMOD").Index)
            frmCN_Movimientos.txtCod_Estación = GridEX1.Value(GridEX1.Columns("COD_ESTACION_ULTMOD").Index)
            frmCN_Movimientos.dtpFechaCreacion = GridEX1.Value(GridEX1.Columns("FEC_ULTMODIFICACION").Index)
            frmCN_Movimientos.TxtCod_SubDiario = GridEX1.Value(GridEX1.Columns("COD_TIPODIARIO").Index)
            frmCN_Movimientos.TxtDes_SubDiario = GridEX1.Value(GridEX1.Columns("DES_TIPODIARIO").Index)
            
            frmCN_Movimientos.bRegistroAdicionado = True
            frmCN_Movimientos.dNum_Transaccion = GridEX1.Value(GridEX1.Columns("num_transaccion").Index)
            frmCN_Movimientos.dNum_Registro = frmCN_Movimientos.TxtNum_Registro
            frmCN_Movimientos.sCod_TipoDiario = frmCN_Movimientos.TxtCod_SubDiario
            frmCN_Movimientos.sAno_Registro = frmCN_Movimientos.TxtAno
            frmCN_Movimientos.sPeriodo_Registro = frmCN_Movimientos.TxtPeriodo
            frmCN_Movimientos.sCalendarioAjuste = sCalendarioAjuste
            frmCN_Movimientos.sAno_Registro = frmCN_Movimientos.TxtAno
            frmCN_Movimientos.sPeriodo_Registro = frmCN_Movimientos.TxtPeriodo
            
            frmCN_Movimientos.fraDatosPrincipales.Enabled = False
            Set frmCN_Movimientos.oParent = Me
            frmCN_Movimientos.sACCION = "U"
            frmCN_Movimientos.Buscar
            frmCN_Movimientos.Show vbModal
            Set frmCN_Movimientos = Nothing
        Case "ELIMINAR"
            If GridEX1.RowCount = 0 Then Exit Sub
            Load frmCN_Movimientos
            frmCN_Movimientos.sCod_Empresa = vemp
            frmCN_Movimientos.sCod_Sucursal = sCod_Sucursal
            frmCN_Movimientos.bFlg_ConversionMoneda = bConversionMoneda
'            frmCN_Movimientos.TxtCod_TipoDiario = GridEX1.Value(GridEX1.Columns("COD_TIPODIARIO").Index)
'            frmCN_Movimientos.TxtDes_TipoDiario = GridEX1.Value(GridEX1.Columns("DES_TIPODIARIO").Index)
            frmCN_Movimientos.TxtAno = GridEX1.Value(GridEX1.Columns("ANO").Index)
            frmCN_Movimientos.TxtPeriodo = GridEX1.Value(GridEX1.Columns("PERIODO").Index)
            frmCN_Movimientos.TxtNum_Registro = GridEX1.Value(GridEX1.Columns("NUM_REGISTRO").Index)
            frmCN_Movimientos.DTPFecha = GridEX1.Value(GridEX1.Columns("FEC_TRANSACCION").Index)
            frmCN_Movimientos.txtTipo_Cambio = GridEX1.Value(GridEX1.Columns("TIPO_CAMBIO").Index)
            frmCN_Movimientos.txtTipo_Cambio_Otros = GridEX1.Value(GridEX1.Columns("TIPO_CAMBIO_OTROS").Index)
            frmCN_Movimientos.txtCod_Moneda = GridEX1.Value(GridEX1.Columns("COD_MONEDA_DEFAULT").Index)
            frmCN_Movimientos.txtNom_Moneda = GridEX1.Value(GridEX1.Columns("NOM_MONEDA").Index)
            frmCN_Movimientos.txtGlosa = GridEX1.Value(GridEX1.Columns("GLOSA").Index)
            frmCN_Movimientos.txtCod_UsuarioCreacion = GridEX1.Value(GridEX1.Columns("COD_USUARIO_ULTMOD").Index)
            frmCN_Movimientos.txtCod_Estación = GridEX1.Value(GridEX1.Columns("COD_ESTACION_ULTMOD").Index)
            frmCN_Movimientos.dtpFechaCreacion = GridEX1.Value(GridEX1.Columns("FEC_ULTMODIFICACION").Index)
            frmCN_Movimientos.TxtCod_SubDiario = GridEX1.Value(GridEX1.Columns("COD_tipoDIARIO").Index)
            frmCN_Movimientos.TxtDes_SubDiario = GridEX1.Value(GridEX1.Columns("DES_tipoDIARIO").Index)
            
            frmCN_Movimientos.bRegistroAdicionado = True
            frmCN_Movimientos.dNum_Transaccion = GridEX1.Value(GridEX1.Columns("num_transaccion").Index)
            frmCN_Movimientos.dNum_Registro = frmCN_Movimientos.TxtNum_Registro
            frmCN_Movimientos.sCod_TipoDiario = frmCN_Movimientos.TxtCod_SubDiario
            frmCN_Movimientos.sAno_Registro = frmCN_Movimientos.TxtAno
            frmCN_Movimientos.sPeriodo_Registro = frmCN_Movimientos.TxtPeriodo
            frmCN_Movimientos.sCalendarioAjuste = sCalendarioAjuste
            frmCN_Movimientos.sAno_Registro = frmCN_Movimientos.TxtAno
            frmCN_Movimientos.sPeriodo_Registro = frmCN_Movimientos.TxtPeriodo
            
            frmCN_Movimientos.fraDatosPrincipales.Enabled = False
            Set frmCN_Movimientos.oParent = Me
            frmCN_Movimientos.FunctButt1.Visible = False
            frmCN_Movimientos.acbOkCancel.Visible = True
            frmCN_Movimientos.sACCION = "D"
            frmCN_Movimientos.Buscar
            frmCN_Movimientos.Show vbModal
            Set frmCN_Movimientos = Nothing

        Case "CONSULTAR"
            If GridEX1.RowCount = 0 Then Exit Sub
            Load frmCN_Movimientos
            frmCN_Movimientos.sCod_Empresa = vemp
            frmCN_Movimientos.sCod_Sucursal = sCod_Sucursal
            frmCN_Movimientos.bFlg_ConversionMoneda = bConversionMoneda
'            frmCN_Movimientos.TxtCod_TipoDiario = GridEX1.Value(GridEX1.Columns("COD_TIPODIARIO").Index)
'            frmCN_Movimientos.TxtDes_TipoDiario = GridEX1.Value(GridEX1.Columns("DES_TIPODIARIO").Index)
            frmCN_Movimientos.TxtAno = GridEX1.Value(GridEX1.Columns("ANO").Index)
            frmCN_Movimientos.TxtPeriodo = GridEX1.Value(GridEX1.Columns("PERIODO").Index)
            frmCN_Movimientos.TxtNum_Registro = GridEX1.Value(GridEX1.Columns("NUM_REGISTRO").Index)
            frmCN_Movimientos.DTPFecha = GridEX1.Value(GridEX1.Columns("FEC_TRANSACCION").Index)
            frmCN_Movimientos.txtTipo_Cambio = GridEX1.Value(GridEX1.Columns("TIPO_CAMBIO").Index)
            frmCN_Movimientos.txtTipo_Cambio_Otros = GridEX1.Value(GridEX1.Columns("TIPO_CAMBIO_OTROS").Index)
            frmCN_Movimientos.txtCod_Moneda = GridEX1.Value(GridEX1.Columns("COD_MONEDA_DEFAULT").Index)
            frmCN_Movimientos.txtNom_Moneda = GridEX1.Value(GridEX1.Columns("NOM_MONEDA").Index)
            frmCN_Movimientos.txtGlosa = GridEX1.Value(GridEX1.Columns("GLOSA").Index)
            frmCN_Movimientos.txtCod_UsuarioCreacion = GridEX1.Value(GridEX1.Columns("COD_USUARIO_ULTMOD").Index)
            frmCN_Movimientos.txtCod_Estación = GridEX1.Value(GridEX1.Columns("COD_ESTACION_ULTMOD").Index)
            frmCN_Movimientos.dtpFechaCreacion = GridEX1.Value(GridEX1.Columns("FEC_ULTMODIFICACION").Index)
            frmCN_Movimientos.TxtCod_SubDiario = GridEX1.Value(GridEX1.Columns("COD_tipoDIARIO").Index)
            frmCN_Movimientos.TxtDes_SubDiario = GridEX1.Value(GridEX1.Columns("DES_tipoDIARIO").Index)
            
            frmCN_Movimientos.bRegistroAdicionado = True
            frmCN_Movimientos.dNum_Transaccion = GridEX1.Value(GridEX1.Columns("num_transaccion").Index)
            frmCN_Movimientos.dNum_Registro = frmCN_Movimientos.TxtNum_Registro
            frmCN_Movimientos.sCod_TipoDiario = frmCN_Movimientos.TxtCod_SubDiario
            frmCN_Movimientos.sAno_Registro = frmCN_Movimientos.TxtAno
            frmCN_Movimientos.sPeriodo_Registro = frmCN_Movimientos.TxtPeriodo
            frmCN_Movimientos.sCalendarioAjuste = sCalendarioAjuste
            frmCN_Movimientos.sAno_Registro = frmCN_Movimientos.TxtAno
            frmCN_Movimientos.sPeriodo_Registro = frmCN_Movimientos.TxtPeriodo
            
            frmCN_Movimientos.fraDatosPrincipales.Enabled = False
            Set frmCN_Movimientos.oParent = Me
            frmCN_Movimientos.sACCION = ""
            frmCN_Movimientos.Buscar
            frmCN_Movimientos.Show vbModal
            Set frmCN_Movimientos = Nothing
        Case "IMPRIMIR"
            If GridEX1.RowCount = 0 Then Exit Sub
            Dim vResp As Variant
            vResp = MsgBox("Desea Imprimir en Microsoft Excel ? ", vbYesNo + vbQuestion, "Confirmación")
            If vResp = vbYes Then
                Imprimir_Excel
            Else
                Imprimir_OO
            End If
        Case "GENERARDBF"
            Generar
        Case "REVERTIRDBF"
            Revertir
        Case "ANULAR"
            Anular
        Case "SALIR"
            Unload Me
    End Select
End Sub

Private Sub FunctButt2_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Buscar
End Sub


Public Function Buscar() As Boolean
On Error GoTo errores
Dim sSQL As String
Dim vBookmark As Variant
sSQL = "CN_MUESTRA_MOVIMIENTOS '$','$','$',$,'$','$','$','$','$','$','$','$'"
sSQL = VBsprintf(sSQL, TxtCod_SubDiario.Text, TxtAno.Text, TxtPeriodo.Text, Val(TxtNum_Registro.Text), txtNum_Importacion.Text, sopcion, txtCuenta.Text, txtRuc.Text, "", Me.txtCod_TipoOri.Text, Me.txtNumCorre.Text, vusu)

vBookmark = GridEX1.Row
GridEX1.ClearFields

Set GridEX1.ADORecordset = CargarRecordSetDesconectado(sSQL, cCONNECT)

GridEX1.Row = vBookmark

'If GridEX1.RowCount > 0 Then
'    txtDebe = Format(GridEX1.Value(GridEX1.Columns("TOTAL_DEBE").Index), "###,##0.00")
'    txtHaber = Format(GridEX1.Value(GridEX1.Columns("TOTAL_HABER").Index), "###,##0.00")
'End If

'GridEX1.Columns("IMPORTE").Format = "###,##0.00"


GridEX1.Columns("DES_TIPODIARIO").Visible = False
If sopcion = 1 Then
    GridEX1.Columns("COD_TIPODIARIO").Visible = False
    GridEX1.Columns("ANO").Visible = False
    GridEX1.Columns("PERIODO").Visible = False
Else
    GridEX1.Columns("COD_TIPODIARIO").Visible = True
    GridEX1.Columns("COD_TIPODIARIO").Width = 800
    GridEX1.Columns("ANO").Visible = True
    GridEX1.Columns("ANO").Width = 800
    GridEX1.Columns("PERIODO").Visible = True
    GridEX1.Columns("PERIODO").Width = 500
End If
GridEX1.Columns("NUM_REGISTRO").Width = 585
GridEX1.Columns("FEC_TRANSACCION").Width = 1020
GridEX1.Columns("NUM_COMPROBANTE").Width = 945
GridEX1.Columns("COD_MONEDA_DEFAULT").Width = 465
GridEX1.Columns("NOM_MONEDA").Width = 690
GridEX1.Columns("GLOSA").Width = 930
GridEX1.Columns("FLG_STATUS_CUADRE").Width = 390
GridEX1.Columns("TIPO_CAMBIO").Width = 705

GridEX1.ContinuousScroll = True

GridEX1.FrozenColumns = 2
Exit Function

errores:
    errores err.Number
End Function

Private Sub GridEX1_BeforeColEdit(ByVal ColIndex As Integer, ByVal Cancel As GridEX20.JSRetBoolean)
Cancel = True
End Sub

Private Sub optAnexo_Click()
    sopcion = "7"
    txtCod_TipAne.SetFocus
End Sub

Private Sub optDiario_Click()
    sopcion = "1"
End Sub

Private Sub optCorre_Click()
    sopcion = "5"
    txtCod_TipoOri.SetFocus
End Sub

Private Sub OptFecha_Click()
    sopcion = "2"
End Sub

Private Sub Option1_Click()
    sopcion = "3"
    txtNum_Importacion.SetFocus
End Sub

Private Sub optImportacion_Click()
    sopcion = "3"
End Sub

Private Sub txtAno_Anexo_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        FunctButt2.SetFocus
    Else
        Call SoloNumeros(txtAno_Anexo, KeyAscii, False, 0, 4)
    End If
End Sub

Private Sub TxtCod_Anexo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Buscar_Anexos 1
    End If
End Sub

Private Sub txtCod_TipAne_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        If Trim(txtCod_TipAne.Text) <> "" Then
            Call BUSCA_TIPO_ANEXO(1, 1)
        Else
            Call BUSCA_TIPO_ANEXO(2, 1)
        End If
    End If
End Sub

Private Sub TxtCod_SubDiario_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    Call Busca_SubDiario("1")
End If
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

Private Sub txtDes_Anexo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Buscar_Anexos 2
    End If
End Sub

Private Sub txtRuc_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Buscar_Anexos 3
    Else
        Call SoloNumeros(txtRuc, KeyAscii, False, 0, 11)
    End If
End Sub

Private Sub TxtDes_SubDiario_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    Call Busca_SubDiario("2")
End If
End Sub

Sub Busca_SubDiario(Tipo As String)
Dim oTipo As New frmBusqGeneral3
Dim iCol As Long

Set oTipo.oParent = Me

If Tipo = "1" Then
    strSQL = "SELECT cod_tipodiario as Codigo, Des_TipoDiario as Descripcion, flg_canjefacturasporpagarconletras as Flg from cn_tipodiario where cod_tipodiario like '" & Trim(TxtCod_SubDiario.Text) & "%'"
Else
    strSQL = "SELECT cod_tipodiario as Codigo, Des_TipoDiario as Descripcion, flg_canjefacturasporpagarconletras as Flg from cn_tipodiario where des_tipodiario like '%" & Trim(TxtDes_SubDiario.Text) & "%'"
End If
With oTipo
    Set .oParent = Me
    .sQuery = strSQL
    .CARGAR_DATOS
    .Caption = "Selccionar SubDiario"
    Codigo = ".."
    Set rstAux = .gexLista.ADORecordset
    
    .gexLista.Columns("Codigo").Width = 700
    .gexLista.Columns("Descripcion").Width = 5000

'    For iCol = 3 To .gexLista.Columns.count
'        .gexLista.Columns(iCol).Visible = False
'    Next iCol
    
    If rstAux.RecordCount = 1 Then
        Codigo = Trim(rstAux!Codigo)
        Descripcion = Trim(rstAux!Descripcion)
    End If
    
    If rstAux.RecordCount > 1 Then .Show vbModal
    
    If Codigo <> "" And rstAux.RecordCount > 0 Then
        TxtCod_SubDiario = Codigo
        TxtDes_SubDiario = Descripcion
'        If DevuelveCampo("select Flg_ConversionMoneda from cn_tipodiario where cod_tipodiario ='" & TxtCod_TipoDiario & "'", cCONNECT) = "S" Then
'        'select Flg_ConversionMoneda from cn_tipodiario where cod_tipodiario ='16'
'            bConversionMoneda = True
'        Else
            bConversionMoneda = True
'        End If
        
        TxtAno.SetFocus
    End If
End With

Codigo = "": Descripcion = ""
Unload oTipo
Set oTipo = Nothing
rstAux.Close
Set rstAux = Nothing
End Sub

Private Sub txtAno_GotFocus()
SelectionText TxtAno
End Sub

Private Sub TxtAno_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    SendKeys "{TAB}"
End If
End Sub


Private Sub TxtNum_Registro_GotFocus()
    SelectionText TxtNum_Registro
End Sub

Private Sub txtNum_Registro_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        FunctButt2.SetFocus
    End If
End Sub


Private Sub txtNumCorre_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    Me.txtNumCorre.Text = LPad(Me.txtNumCorre.Text, 12, "0")
    Me.FunctButt2.SetFocus
End If
End Sub

Private Sub txtPeriodo_GotFocus()
    SelectionText TxtPeriodo
End Sub

Private Sub txtPeriodo_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        If TxtPeriodo.Text <> "" Then
            TxtPeriodo = StrZero(TxtPeriodo, 2)
            TxtNum_Registro.SetFocus
        Else
            BUSCA_PERIODOS_TRABAJO
        End If
    End If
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

Private Sub TxtNum_Importacion_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    If Len(RTrim(txtNum_Importacion)) = 2 Then
        txtNum_Importacion.Text = StrZero(RTrim(txtNum_Importacion), 5)
    Else
        txtNum_Importacion.Text = StrZero(RTrim(txtNum_Importacion), 8)
    End If
    
    FunctButt2.SetFocus
End If
End Sub


Private Sub Generar()
On Error GoTo errx
Dim sSQL As String

sSQL = "cn_genera_movim_detalle '" & GridEX1.Value(GridEX1.Columns("COD_TIPODIARIO").Index) & "','" & GridEX1.Value(GridEX1.Columns("ANO").Index) & "','" & GridEX1.Value(GridEX1.Columns("periodo").Index) & "'," & CStr(GridEX1.Value(GridEX1.Columns("num_registro").Index)) & ""
Call ExecuteSQL(cCONNECT, sSQL)

Aviso "Información Generada Satisfactoriamente", 2

Exit Sub
errx:
    errores err.Number
End Sub

Private Sub Revertir()
On Error GoTo errx
Dim sSQL As String

sSQL = "cn_revierte_movim_detalle '" & GridEX1.Value(GridEX1.Columns("COD_TIPODIARIO").Index) & "','" & GridEX1.Value(GridEX1.Columns("ANO").Index) & "','" & GridEX1.Value(GridEX1.Columns("periodo").Index) & "'," & CStr(GridEX1.Value(GridEX1.Columns("num_registro").Index)) & ""
Call ExecuteSQL(cCONNECT, sSQL)

Aviso "Información Revertida Satisfactoriamente", 2

Exit Sub
errx:
    errores err.Number
End Sub

Private Sub Anular()
On Error GoTo errx
Dim sSQL As String
Dim vResp As Variant

vResp = MsgBox("Confirma ANULACION DE VOUCHER SELECCIONADO ? ", vbYesNo + vbExclamation, "CONFIRMACION")
If vResp = vbNo Then Exit Sub

sSQL = "cn_Anular_movim " & GridEX1.Value(GridEX1.Columns("NUM_TRANSACCION").Index) & ",'" & vusu & "','" & ComputerName() & "'"
Call ExecuteSQL(cCONNECT, sSQL)

Aviso "VOUCHER ANULADO Satisfactoriamente", 2
Buscar

Exit Sub
errx:
    errores err.Number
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
            FunctButt2.SetFocus
        End If
    End If
    
End Sub


Private Sub BUSCA_CUENTACONTABLE(Tipo As Integer)
On Error GoTo errx
Dim strSQL  As String

    Select Case Tipo
    Case 1:
        strSQL = "SELECT COD_CTACONT as 'Código', DES_CTACONT as 'Descripción' " & _
                 "FROM CN_PLANCONTABLE WHERE ANO = '" & TxtAno & "' AND  COD_CTACONT like '" & Trim(txtCuenta.Text) & "%' ORDER BY COD_CTACONT "
                
    Case 2, 3:
            strSQL = "SELECT DES_CTACONT AS 'Código', " & _
            " DES_CTACONT as 'Descripción' " & _
            "FROM CN_PLANCONTABLE " & _
            "WHERE ANO = '" & TxtAno & "' AND DES_CTACONT LIKE '%" & Trim(Me.txtDes_Cuenta.Text) _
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
            FunctButt2.SetFocus
            Codigo = "": Descripcion = ""
        End If
    End With
    Unload frmBusqGeneral3
    Set frmBusqGeneral3 = Nothing
    Exit Sub
    
errx:
    errores err.Number
End Sub

Private Sub BUSCA_PERIODOS_TRABAJO()
On Error GoTo errx
Dim strSQL  As String

    strSQL = " CN_MUESTRA_PERIODOS_TRABAJO '" & TxtAno.Text & "'"
                    
    With frmBusqGeneral3
        .Caption = "Buscar Cuenta"
        .sQuery = strSQL
        .CARGAR_DATOS
        Set .oParent = Me
        
        .gexLista.Columns("Periodo").Caption = "Periodo"
        .gexLista.Columns("Nom_Periodo").Caption = "Nomre de Periodo"
        
        .gexLista.Columns("Nom_Periodo").Width = 4800
                
        If .gexLista.RowCount > 1 Then
            .Show vbModal
        Else
            Codigo = .gexLista.Value(.gexLista.Columns("Periodo").Index)
            Descripcion = .gexLista.Value(.gexLista.Columns("Nom_Periodo").Index)
        End If
            
        
        If .gexLista.RowCount > 0 And Not .bCancel Then
            TxtPeriodo = Codigo
            FunctButt2.SetFocus
            Codigo = "": Descripcion = ""
        End If
    End With
    Unload frmBusqGeneral3
    Set frmBusqGeneral3 = Nothing
    Exit Sub
    
errx:
    errores err.Number
End Sub

Public Function HabilitaColumnas()

GridEX1.Columns("COD_TIPODIARIO").Visible = True
GridEX1.Columns("DES_TIPODIARIO").Visible = True
GridEX1.Columns("ANO").Visible = True
GridEX1.Columns("PERIODO").Visible = True

End Function


Private Sub Imprimir_Excel()
Dim oo As Object
Dim Ruta As String
Dim sModoEjecutarTransaccion As String
Dim strSQL As String
On Error GoTo errReporte

Dim sEmpresa  As String
sEmpresa = DevuelveCampo("SELECT Des_Empresa From SEGURIDAD..SEG_EMPRESAS WHERE Cod_Empresa = '" & vemp & "'", cCONNECT)

Ruta = vRuta & "\RptVoucherContabilidadNew.XLT"
Set oo = CreateObject("excel.application")
oo.workbooks.Open Ruta
oo.Visible = False
oo.DisplayAlerts = False
oo.run "Reporte", cCONNECT, GridEX1.Value(GridEX1.Columns("NUM_TRANSACCION").Index)
Set oo = Nothing

Exit Sub
errReporte:
    MsgBox err.Description, vbCritical, "Print Voucher Finanzas"
End Sub

Private Sub Imprimir_OO()
Dim oo As Object
Dim Ruta As String
Dim sModoEjecutarTransaccion As String
Dim strSQL As String
On Error GoTo errReporte

Dim sEmpresa  As String
sEmpresa = DevuelveCampo("SELECT Des_Empresa From SEGURIDAD..SEG_EMPRESAS WHERE Cod_Empresa = '" & vemp & "'", cCONNECT)

Ruta = vRuta & "\RptVoucherContabilidadNew.OTS"
Set oo = CreateObject("ooBusiness.Calc")
oo.OfficeTemplateSheet = Ruta
oo.OfficeDocumentSheet = Replace(Ruta, ".OTS", Format(Now, "YYYYMMDDHHMMSSMM") & ".ods")
oo.MacroLibraryName = "Library1"
oo.MacroModuleName = "Module1"
oo.MacroName = "Reporte"
oo.run cCONNECT, GridEX1.Value(GridEX1.Columns("NUM_TRANSACCION").Index), sEmpresa
Set oo = Nothing

Exit Sub
errReporte:
    MsgBox err.Description, vbCritical, "Print Voucher Finanzas"
End Sub

Sub MUESTRA_TIPO_ORIGEN(Tipo As Integer)
Dim strSQL As String
    Select Case Tipo
        Case 1:
                strSQL = "SELECT DES_TIPOORI from CN_TIPO_ORIGEN where COD_TIPOORI = '" & txtCod_TipoOri.Text & "'"
                txtDes_TipoOri.Text = Trim(DevuelveCampo(strSQL, cCONNECT))
                txtNumCorre.SetFocus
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
                    txtNumCorre.SetFocus
                End If
                Codigo = "": Descripcion = ""
                Set oTipo = Nothing
                Set Rs = Nothing
    End Select
End Sub

Sub BUSCA_TIPO_ANEXO(Tipo As Integer, Ubic As Integer)
Dim strSQL As String
    Select Case Tipo
        Case 1:
                If Ubic = 1 Then
                    strSQL = "SELECT DES_TIPANEX FROM CN_TipoAnexoContable WHERE COD_TIPANEX = '" & txtCod_TipAne.Text & "'"
                    txtCod_Anexo.SetFocus
                Else
                End If
        Case 2:
                Dim oTipo As New frmBusqGeneral
                Dim Rs As New ADODB.Recordset
                Set oTipo.oParent = Me
                If Ubic = 1 Then
                    oTipo.sQuery = "SELECT COD_TIPANEX as Código, DES_TIPANEX as Descripción FROM CN_TipoAnexoContable "
                Else
                End If
                oTipo.CARGAR_DATOS
                oTipo.Show 1
                If Codigo <> "" Then
                    If Ubic = 1 Then
                        txtCod_TipAne.Text = Trim(Codigo)
                        txtCod_Anexo.SetFocus
                    Else
                    End If
                End If
                Set oTipo = Nothing
                Set Rs = Nothing
                
    End Select

End Sub

Private Sub Buscar_Anexos(opcion As Integer)
On Error GoTo Fin
Dim rstAux As ADODB.Recordset, strSQL As String
    
    Select Case opcion
    Case 1: strSQL = "select Cod_Anxo,Des_Anexo,Num_Ruc from CN_ANEXOSCONTABLES where Cod_TipAnEX LIKE '%" & Trim(txtCod_TipAne.Text) & "%' AND Cod_Anxo like '%" & txtCod_Anexo.Text & "%'"
    Case 2: strSQL = "select Cod_Anxo,Des_Anexo,Num_Ruc from CN_ANEXOSCONTABLES where Cod_TipAnEX LIKE '%" & Trim(txtCod_TipAne.Text) & "%' AND Des_Anexo like '%" & txtDes_Anexo.Text & "%'"
    Case 3: strSQL = "select Cod_Anxo,Des_Anexo,Num_Ruc from CN_ANEXOSCONTABLES where Cod_TipAnEX LIKE '%" & Trim(txtCod_TipAne.Text) & "%' AND Num_Ruc like '%" & txtRuc.Text & "%'"
    End Select
    
    With frmBusqGeneral
        Set .oParent = Me
        .sQuery = strSQL
        .CARGAR_DATOS
        .DGridLista.Columns("Cod_Anxo").Width = 1000
        .DGridLista.Columns("Des_Anexo").Width = 4000
        .DGridLista.Columns("Num_Ruc").Width = 1500
        .DGridLista.Columns("Cod_Anxo").Caption = "Cod. Anexo"
        .DGridLista.Columns("Des_Anexo").Caption = "Anexo"
        .DGridLista.Columns("Num_Ruc").Caption = "RUC"
        
        Me.Codigo = ""
        Set rstAux = .DGridLista.ADORecordset
        If rstAux.RecordCount > 1 Then
          .Show vbModal
        ElseIf rstAux.RecordCount = 1 Then
            Codigo = Trim(rstAux!Cod_Anxo)
            Descripcion = Trim(rstAux!Des_Anexo)
            TipoAdd = Trim(rstAux!Num_Ruc)
        Else
        
          Me.Codigo = ".."
        End If
        
        If Me.Codigo <> "" And rstAux.RecordCount > 0 Then
            txtCod_Anexo.Text = Trim(Codigo)
            txtDes_Anexo.Text = Trim(Descripcion)
            txtRuc.Text = Trim(TipoAdd)
            
            strSQL = "SELECT Cod_TipAnEX FROM CN_ANEXOSCONTABLES WHERE Cod_Anxo = '" & Trim(txtCod_Anexo.Text) & "' AND Num_Ruc = '" & Trim(txtRuc.Text) & "'"
            txtCod_TipAne.Text = Trim(DevuelveCampo(strSQL, cCONNECT))
            
            Select Case opcion
            Case 1: txtAno_Anexo.SetFocus
            Case 2: txtAno_Anexo.SetFocus
            Case 3: txtAno_Anexo.SetFocus
            End Select
        Else
            SendKeys "{TAB}"
        End If
        
    End With
    Unload frmBusqGeneral
    Set frmBusqGeneral = Nothing
    rstAux.Close
    Set rstAux = Nothing
Exit Sub
Resume
Fin:
On Error Resume Next
    Unload frmBusqGeneral
    Set frmBusqGeneral = Nothing
    rstAux.Close
    Set rstAux = Nothing
    MsgBox err.Description & ", No se puede Continuar", vbExclamation + vbOKOnly
End Sub


'Sub BUSCA_ANEXO(Tipo As Integer, Ubic As Integer)
'Dim strSQL As String
'Dim iLen As Integer
'    Select Case Tipo
'        Case 1:
'                If Ubic = 1 Then
'                    strSQL = "SELECT MIN(DATALENGTH(COD_ANXO)) FROM CN_AnexosContables"
'                    iLen = Trim(DevuelveCampo(strSQL, cCONNECT))
'
'                    txtCod_Anexo.Text = Right(Repl("0", iLen) & txtCod_Anexo, iLen)
'
'                     strSQL = "SELECT Des_Anexo FROM CN_AnexosContables WHERE Cod_TipAnEX = '" & txtCod_TipAne.Text & "' AND Cod_Anxo = '" & txtCod_Anexo.Text & "'"
'                     txtDes_Anexo.Text = Trim(DevuelveCampo(strSQL, cCONNECT))
'                     ''''unctBuscar.SetFocus
'                     txtAno_Anexo.SetFocus
'                Else
'                End If
'        Case 2:
'                Dim oTipo As New frmBusqGeneral
'                Dim rs As New ADODB.Recordset
'                Set oTipo.oParent = Me
'                If Ubic = 1 Then
'                    oTipo.sQuery = "SELECT Cod_Anxo as Código, Des_Anexo as Descripción FROM CN_AnexosContables WHERE Cod_TipAnEX = '" & txtCod_TipAne.Text & "' AND Des_Anexo like '%" & Trim(txtDes_Anexo.Text) & "%'"
'                Else
'                End If
'                oTipo.CARGAR_DATOS
'                oTipo.Top = txtDes_Anexo.Top + txtDes_Anexo.Height
'                oTipo.Left = txtDes_Anexo.Left
'                oTipo.DGridLista.Columns(1).Width = 4000
'                oTipo.Show 1
'                If codigo <> "" Then
'                    If Ubic = 1 Then
'                        txtCod_Anexo.Text = Trim(codigo)
'                        txtDes_Anexo.Text = Trim(descripcion)
'                        '''FunctBuscar.SetFocus
'                        txtAno_Anexo.SetFocus
'                    Else
'                    End If
'                End If
'                Set oTipo = Nothing
'                Set rs = Nothing
'
'    End Select
'End Sub

