VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{144A86C7-1AF0-44BA-9AA8-AF3AAF6043B8}#1.0#0"; "NumBox.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.ocx"
Begin VB.Form frmCN_Movimientos 
   Caption         =   "Movimientos Contables"
   ClientHeight    =   9045
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   11865
   LinkTopic       =   "Form1"
   ScaleHeight     =   9045
   ScaleWidth      =   11865
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      Enabled         =   0   'False
      Height          =   1950
      Left            =   60
      TabIndex        =   35
      Top             =   6405
      Width           =   10410
      Begin VB.TextBox txtTipo_Cambio_Det 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   7710
         Locked          =   -1  'True
         TabIndex        =   60
         Top             =   1470
         Width           =   795
      End
      Begin VB.TextBox txtTipo_Cambio_Otros_Det 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   9480
         Locked          =   -1  'True
         TabIndex        =   59
         Top             =   1470
         Width           =   825
      End
      Begin VB.TextBox txtGlosaDet 
         Height          =   285
         Left            =   4875
         Locked          =   -1  'True
         TabIndex        =   56
         Top             =   1005
         Width           =   5445
      End
      Begin VB.TextBox txtCod_CenCosto 
         Height          =   285
         Left            =   7755
         Locked          =   -1  'True
         TabIndex        =   53
         Top             =   255
         Width           =   765
      End
      Begin VB.TextBox txtDes_CenCosto 
         Height          =   300
         Left            =   8550
         Locked          =   -1  'True
         TabIndex        =   52
         Top             =   255
         Width           =   1800
      End
      Begin VB.TextBox txtAnalisisAdicional 
         Height          =   285
         Left            =   7755
         Locked          =   -1  'True
         TabIndex        =   51
         Top             =   645
         Width           =   2565
      End
      Begin VB.TextBox txtSer_Docum 
         Enabled         =   0   'False
         Height          =   285
         Left            =   1080
         Locked          =   -1  'True
         TabIndex        =   45
         Top             =   1425
         Width           =   495
      End
      Begin VB.TextBox txtNum_Docum 
         Enabled         =   0   'False
         Height          =   285
         Left            =   2385
         Locked          =   -1  'True
         TabIndex        =   44
         Top             =   1425
         Width           =   1755
      End
      Begin VB.TextBox txtDes_TipDoc 
         Height          =   285
         Left            =   1725
         Locked          =   -1  'True
         TabIndex        =   43
         Top             =   975
         Width           =   2415
      End
      Begin VB.TextBox txtDoc_Sunat 
         Height          =   285
         Left            =   1080
         Locked          =   -1  'True
         TabIndex        =   42
         Top             =   975
         Width           =   495
      End
      Begin VB.TextBox txtCod_TipAnex 
         Enabled         =   0   'False
         Height          =   285
         Left            =   1080
         Locked          =   -1  'True
         TabIndex        =   39
         Top             =   600
         Width           =   345
      End
      Begin VB.TextBox txtCod_Anxo 
         Enabled         =   0   'False
         Height          =   285
         Left            =   1575
         Locked          =   -1  'True
         TabIndex        =   38
         Top             =   585
         Width           =   705
      End
      Begin VB.TextBox txtDes_Anexo 
         Height          =   285
         Left            =   2430
         Locked          =   -1  'True
         TabIndex        =   37
         Top             =   225
         Width           =   4485
      End
      Begin VB.TextBox txtNum_Ruc 
         Height          =   285
         Left            =   1080
         Locked          =   -1  'True
         TabIndex        =   36
         Top             =   225
         Width           =   1290
      End
      Begin NumBoxProject.NumBox txtFec_VenDoc 
         Height          =   300
         Left            =   4875
         TabIndex        =   46
         Top             =   1455
         Width           =   1215
         _ExtentX        =   2143
         _ExtentY        =   529
         TypeVal         =   3
         Mask            =   "99/99/9999"
         Formato         =   "dd/MM/yyyy"
         AllowedMask     =   -1
         MaskLen         =   10
         Aling           =   2
         Text            =   ""
         CanEmpty        =   -1
         ShowError       =   0
         Locked          =   -1  'True
         Enabled         =   0   'False
         BackColor       =   -2147483633
         ForeColor       =   -2147483630
         DecimalNumber   =   0
      End
      Begin VB.Label Label26 
         Caption         =   "T/Cambio Dólares"
         Height          =   480
         Left            =   6990
         TabIndex        =   62
         Top             =   1410
         Width           =   750
      End
      Begin VB.Label Label25 
         Caption         =   "T/Cambio Otra Moneda"
         Height          =   420
         Left            =   8520
         TabIndex        =   61
         Top             =   1410
         Width           =   945
      End
      Begin VB.Label Label23 
         AutoSize        =   -1  'True
         Caption         =   "Glosa"
         Height          =   195
         Left            =   4275
         TabIndex        =   57
         Top             =   1065
         Width           =   405
      End
      Begin VB.Label Label22 
         Caption         =   "Centro Costos"
         Height          =   450
         Left            =   6990
         TabIndex        =   55
         Top             =   195
         Width           =   795
      End
      Begin VB.Label Label21 
         Caption         =   "Análisis Adicional"
         Height          =   450
         Left            =   6990
         TabIndex        =   54
         Top             =   615
         Width           =   795
      End
      Begin VB.Label Label20 
         Caption         =   "Número Docum"
         Height          =   375
         Left            =   1725
         TabIndex        =   50
         Top             =   1395
         Width           =   615
      End
      Begin VB.Label Label19 
         Caption         =   "Serie Docum"
         Height          =   375
         Left            =   75
         TabIndex        =   49
         Top             =   1380
         Width           =   630
      End
      Begin VB.Label Label18 
         AutoSize        =   -1  'True
         Caption         =   "Documento"
         Height          =   195
         Left            =   75
         TabIndex        =   48
         Top             =   1035
         Width           =   825
      End
      Begin VB.Label Label17 
         Caption         =   "Fecha Vencim"
         Height          =   375
         Left            =   4230
         TabIndex        =   47
         Top             =   1455
         Width           =   960
      End
      Begin VB.Label Label16 
         AutoSize        =   -1  'True
         Caption         =   "Anexo"
         Height          =   195
         Left            =   75
         TabIndex        =   41
         Top             =   660
         Width           =   450
      End
      Begin VB.Label Label10 
         Caption         =   "R.U.C./ Análisis"
         Height          =   390
         Left            =   75
         TabIndex        =   40
         Top             =   195
         Width           =   840
      End
   End
   Begin VB.Frame fraDatos 
      Caption         =   "Argumentos de Búsqueda"
      Height          =   2205
      Left            =   45
      TabIndex        =   13
      Top             =   15
      Width           =   7050
      Begin VB.TextBox txtTipo_Cambio_Otros 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   6030
         Locked          =   -1  'True
         TabIndex        =   26
         Top             =   1230
         Width           =   825
      End
      Begin VB.TextBox txtNom_Moneda 
         Height          =   285
         Left            =   1830
         TabIndex        =   24
         Top             =   1230
         Width           =   1635
      End
      Begin VB.TextBox txtCod_Moneda 
         Height          =   285
         Left            =   1110
         TabIndex        =   23
         Top             =   1230
         Width           =   615
      End
      Begin VB.TextBox txtGlosa 
         Height          =   285
         Left            =   1110
         TabIndex        =   25
         Top             =   1635
         Width           =   5745
      End
      Begin VB.TextBox txtTipo_Cambio 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   4260
         Locked          =   -1  'True
         TabIndex        =   22
         Top             =   1230
         Width           =   795
      End
      Begin VB.Frame fraDatosPrincipales 
         Height          =   960
         Left            =   75
         TabIndex        =   14
         Top             =   195
         Width           =   6915
         Begin VB.TextBox TxtCod_SubDiario 
            Enabled         =   0   'False
            Height          =   285
            Left            =   1050
            TabIndex        =   64
            Top             =   165
            Width           =   495
         End
         Begin VB.TextBox TxtDes_SubDiario 
            Enabled         =   0   'False
            Height          =   285
            Left            =   1650
            TabIndex        =   63
            Top             =   165
            Width           =   5120
         End
         Begin VB.TextBox TxtPeriodo 
            Enabled         =   0   'False
            Height          =   285
            Left            =   1890
            TabIndex        =   17
            Top             =   555
            Width           =   375
         End
         Begin VB.TextBox TxtAno 
            Enabled         =   0   'False
            Height          =   285
            Left            =   1050
            TabIndex        =   16
            Top             =   540
            Width           =   735
         End
         Begin VB.TextBox TxtNum_Registro 
            Alignment       =   1  'Right Justify
            Enabled         =   0   'False
            Height          =   285
            Left            =   3480
            TabIndex        =   15
            Top             =   540
            Width           =   645
         End
         Begin MSComCtl2.DTPicker DTPFecha 
            Height          =   300
            Left            =   5445
            TabIndex        =   18
            Top             =   540
            Width           =   1350
            _ExtentX        =   2381
            _ExtentY        =   529
            _Version        =   393216
            Format          =   95223809
            CurrentDate     =   38325
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "Sub diario"
            Height          =   195
            Left            =   60
            TabIndex        =   65
            Top             =   210
            Width           =   705
         End
         Begin VB.Label Label3 
            AutoSize        =   -1  'True
            Caption         =   "Fecha Comprob."
            Height          =   195
            Left            =   4230
            TabIndex        =   21
            Top             =   615
            Width           =   1170
         End
         Begin VB.Label Label4 
            AutoSize        =   -1  'True
            Caption         =   "Año/Período"
            Height          =   195
            Left            =   75
            TabIndex        =   20
            Top             =   600
            Width           =   930
         End
         Begin VB.Label Label2 
            AutoSize        =   -1  'True
            Caption         =   "Nro Asiento"
            Height          =   195
            Left            =   2490
            TabIndex        =   19
            Top             =   600
            Width           =   825
         End
      End
      Begin VB.Label Label24 
         Caption         =   "T/Cambio Otra Moneda"
         Height          =   420
         Left            =   5070
         TabIndex        =   58
         Top             =   1170
         Width           =   945
      End
      Begin VB.Label Label5 
         Caption         =   "Moneda Principal"
         Height          =   405
         Left            =   150
         TabIndex        =   29
         Top             =   1230
         Width           =   690
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         Caption         =   "Glosa"
         Height          =   195
         Left            =   165
         TabIndex        =   28
         Top             =   1710
         Width           =   405
      End
      Begin VB.Label Label11 
         Caption         =   "T/Cambio Dólares"
         Height          =   480
         Left            =   3510
         TabIndex        =   27
         Top             =   1170
         Width           =   750
      End
   End
   Begin VB.Frame fraDatosAdic 
      Caption         =   "Información Adicional"
      Enabled         =   0   'False
      Height          =   2205
      Left            =   7110
      TabIndex        =   0
      Top             =   30
      Width           =   4695
      Begin VB.TextBox txtCod_Estación 
         Height          =   285
         Left            =   930
         TabIndex        =   33
         Top             =   1830
         Width           =   1470
      End
      Begin VB.TextBox txtCod_UsuarioCreacion 
         Height          =   285
         Left            =   930
         TabIndex        =   5
         Top             =   1410
         Width           =   1440
      End
      Begin VB.TextBox txtTotalCargosSoles 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   1170
         TabIndex        =   4
         Top             =   330
         Width           =   1140
      End
      Begin VB.TextBox txtTotalAbonosSoles 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   3405
         TabIndex        =   3
         Top             =   330
         Width           =   1140
      End
      Begin VB.TextBox txtTotalCargosDolares 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   1170
         TabIndex        =   2
         Top             =   855
         Width           =   1140
      End
      Begin VB.TextBox txtTotalAbonosDolares 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   3405
         TabIndex        =   1
         Top             =   855
         Width           =   1140
      End
      Begin MSComCtl2.DTPicker dtpFechaCreacion 
         Height          =   300
         Left            =   3405
         TabIndex        =   6
         Top             =   1425
         Width           =   1215
         _ExtentX        =   2143
         _ExtentY        =   529
         _Version        =   393216
         Format          =   95223809
         CurrentDate     =   38325
      End
      Begin VB.Label Label8 
         Caption         =   "Estación"
         Height          =   270
         Left            =   135
         TabIndex        =   34
         Top             =   1845
         Width           =   810
      End
      Begin VB.Label Label7 
         Caption         =   "Usuario"
         Height          =   270
         Left            =   135
         TabIndex        =   12
         Top             =   1440
         Width           =   810
      End
      Begin VB.Label Label9 
         Caption         =   "Fecha Creación"
         Height          =   375
         Left            =   2430
         TabIndex        =   11
         Top             =   1395
         Width           =   1110
      End
      Begin VB.Label Label12 
         Caption         =   "Total Cargos Soles"
         Height          =   390
         Left            =   120
         TabIndex        =   10
         Top             =   390
         Width           =   930
      End
      Begin VB.Label Label13 
         Caption         =   "Total Abonos Soles"
         Height          =   495
         Left            =   2355
         TabIndex        =   9
         Top             =   390
         Width           =   990
      End
      Begin VB.Label Label14 
         Caption         =   "Total Cargos USD"
         Height          =   420
         Left            =   120
         TabIndex        =   8
         Top             =   915
         Width           =   975
      End
      Begin VB.Label Label15 
         Caption         =   "Total Abonos USD"
         Height          =   375
         Left            =   2385
         TabIndex        =   7
         Top             =   915
         Width           =   975
      End
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   4065
      Left            =   45
      TabIndex        =   30
      Top             =   2310
      Width           =   10410
      _ExtentX        =   18362
      _ExtentY        =   7170
      Version         =   "2.0"
      AutomaticSort   =   -1  'True
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      MethodHoldFields=   -1  'True
      Options         =   8
      RecordsetType   =   1
      GroupByBoxVisible=   0   'False
      ImageCount      =   1
      ImagePicture1   =   "frmCN_Movimientos.frx":0000
      DataMode        =   1
      ColumnHeaderHeight=   285
      ColumnsCount    =   4
      Column(1)       =   "frmCN_Movimientos.frx":0352
      Column(2)       =   "frmCN_Movimientos.frx":041A
      Column(3)       =   "frmCN_Movimientos.frx":04BE
      Column(4)       =   "frmCN_Movimientos.frx":0562
      FormatStylesCount=   8
      FormatStyle(1)  =   "frmCN_Movimientos.frx":063E
      FormatStyle(2)  =   "frmCN_Movimientos.frx":0776
      FormatStyle(3)  =   "frmCN_Movimientos.frx":0826
      FormatStyle(4)  =   "frmCN_Movimientos.frx":08DA
      FormatStyle(5)  =   "frmCN_Movimientos.frx":09B2
      FormatStyle(6)  =   "frmCN_Movimientos.frx":0A6A
      FormatStyle(7)  =   "frmCN_Movimientos.frx":0B4A
      FormatStyle(8)  =   "frmCN_Movimientos.frx":1002
      ImageCount      =   1
      ImagePicture(1) =   "frmCN_Movimientos.frx":144E
      PrinterProperties=   "frmCN_Movimientos.frx":17A0
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   6570
      Left            =   10515
      TabIndex        =   31
      Top             =   2280
      Width           =   1245
      _ExtentX        =   2196
      _ExtentY        =   11589
      Custom          =   $"frmCN_Movimientos.frx":1978
      Orientacion     =   1
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1200
      ControlHeigth   =   550
      ControlSeparator=   50
   End
   Begin FunctionsButtons.FunctButt acbOkCancel 
      Height          =   480
      Left            =   4845
      TabIndex        =   32
      Top             =   8475
      Visible         =   0   'False
      Width           =   2130
      _ExtentX        =   3757
      _ExtentY        =   847
      Custom          =   $"frmCN_Movimientos.frx":1D7F
      Orientacion     =   0
      Style           =   1
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1000
      ControlHeigth   =   450
      ControlSeparator=   80
   End
End
Attribute VB_Name = "frmCN_Movimientos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public oParent As Object
Public sCod_Empresa As String
Public sCod_Sucursal As String
Public sCod_TipoDiario As String
Public sAno_Registro As String
Public sPeriodo_Registro As String
Public dNum_Registro As Long
Public sACCION As String
Public bRegistroAdicionado As Boolean
Public sCalendarioAjuste As String
Public Codigo As String
Public Descripcion As String
Public dNum_Transaccion As Long
Public bFlg_ConversionMoneda As Boolean

Dim rstAux As ADODB.Recordset
Dim strSQL As String

Public Function Buscar() As Boolean
On Error GoTo errores
Dim sSQL As String
Dim vBookmark As Variant

sSQL = "CN_SEL_MOVIMIENTO_DETALLE $"
sSQL = VBsprintf(sSQL, dNum_Transaccion)

vBookmark = GridEX1.Row
GridEX1.ClearFields

LimpiaDatosConsulta

Set GridEX1.ADORecordset = CargarRecordSetDesconectado(sSQL, cCONNECT)

GridEX1.Row = vBookmark

GridEX1.Columns("Cod_ctaCont").Width = 1200
GridEX1.Columns("Des_CtaCont").Width = 2235
GridEX1.Columns("Flg_DebeHaber").Width = 390
GridEX1.Columns("Cod_TipDoc").Width = 405
GridEX1.Columns("Des_TipDoc").Width = 1335
GridEX1.Columns("Ser_Docum").Width = 645
GridEX1.Columns("Num_Docum").Width = 1500
GridEX1.Columns("Cod_Anxo").Width = 855
GridEX1.Columns("Analisis").Width = 2250
GridEX1.Columns("Tot_Debe_Soles").Visible = False
GridEX1.Columns("Tot_Haber_Soles").Visible = False
GridEX1.Columns("Tot_Debe_Dolares").Visible = False
GridEX1.Columns("Tot_Haber_Dolares").Visible = False

GridEX1.Columns("Imp_Debe_Soles").Width = 1200
GridEX1.Columns("Imp_Haber_Soles").Width = 1200
GridEX1.Columns("Imp_Debe_Dolares").Width = 1200
GridEX1.Columns("Imp_Haber_Dolares").Width = 1200


GridEX1.Columns("Glosa").Width = 3210
GridEX1.Columns("Fec_VenDoc").Width = 1500
GridEX1.Columns("Cod_CenCosto").Width = 1500
GridEX1.Columns("Des_Cencosto").Width = 1500
GridEX1.Columns("Cod_TipAnex").Width = 1500
GridEX1.Columns("Des_TipAnex").Width = 1500
GridEX1.Columns("Num_Corre").Width = 1500
GridEX1.Columns("DOC_SUNAT").Width = 1500
GridEX1.Columns("COD_MONEDA").Width = 1500
GridEX1.Columns("NOM_MONEDA").Width = 1500
GridEX1.Columns("TIPO_CAMBIO").Width = 1500
GridEX1.Columns("Imp_Certificado").Width = 1785
GridEX1.Columns("NUM_CORRE_CERTIFICADO").Width = 1770
GridEX1.Columns("Secuencia").Caption = "Secuencia"
GridEX1.Columns("Cod_ctaCont").Caption = "Cod_ctaCont"
GridEX1.Columns("Des_CtaCont").Caption = "Des_CtaCont"
GridEX1.Columns("Flg_DebeHaber").Caption = "Flg_DebeHaber"
GridEX1.Columns("Cod_TipDoc").Caption = "Cod_TipDoc"
GridEX1.Columns("Des_TipDoc").Caption = "Des_TipDoc"
GridEX1.Columns("Ser_Docum").Caption = "Ser_Docum"
GridEX1.Columns("Num_Docum").Caption = "Num_Docum"
GridEX1.Columns("Cod_Anxo").Caption = "Cod_Anxo"
GridEX1.Columns("Analisis").Caption = "Analisis"
GridEX1.Columns("Tot_Debe_Soles").Caption = "Tot_Debe_Soles"
GridEX1.Columns("Tot_Haber_Soles").Caption = "Tot_Haber_Soles"
GridEX1.Columns("Tot_Debe_Dolares").Caption = "Tot_Debe_Dolares"
GridEX1.Columns("Tot_Haber_Dolares").Caption = "Tot_Haber_Dolares"

GridEX1.Columns("Imp_Debe_Soles").Caption = "Imp.Debe Soles"
GridEX1.Columns("Imp_Haber_Soles").Caption = "Imp.Haber Soles"
GridEX1.Columns("Imp_Debe_Dolares").Caption = "Imp.Debe Dolares"
GridEX1.Columns("Imp_Haber_Dolares").Caption = "Imp.Haber Dolares"

GridEX1.Columns("Glosa").Caption = "Glosa"
GridEX1.Columns("Fec_VenDoc").Caption = "Fec_VenDoc"
GridEX1.Columns("Cod_CenCosto").Caption = "CenCosto"
GridEX1.Columns("Des_Cencosto").Caption = "Descrip.Cencosto"
GridEX1.Columns("Cod_TipAnex").Caption = "Cod_TipAnex"
GridEX1.Columns("Des_TipAnex").Caption = "Des_TipAnex"
GridEX1.Columns("Num_Corre").Caption = "Num_Corre"
GridEX1.Columns("DOC_SUNAT").Caption = "DOC_SUNAT"
GridEX1.Columns("COD_MONEDA").Caption = "COD_MONEDA"
GridEX1.Columns("NOM_MONEDA").Caption = "NOM_MONEDA"
GridEX1.Columns("TIPO_CAMBIO").Caption = "TIPO_CAMBIO"
GridEX1.Columns("Imp_Certificado").Caption = "Imp_Certificado"
GridEX1.Columns("NUM_CORRE_CERTIFICADO").Caption = "NUM_CORRE_CERTIFICADO"

GridEX1.Columns("secuencia").Width = 500
GridEX1.Columns("secuencia").Caption = "Sec"

txtTotalCargosSoles = Format(FixNulos(GridEX1.Value(GridEX1.Columns("TOT_DEBE_SOLES").Index), vbDouble), "###,###,###.00")
txtTotalAbonosSoles = Format(FixNulos(GridEX1.Value(GridEX1.Columns("TOT_HABER_SOLES").Index), vbDouble), "###,###,###.00")
txtTotalCargosDolares = Format(FixNulos(GridEX1.Value(GridEX1.Columns("TOT_DEBE_DOLARES").Index), vbDouble), "###,###,###.00")
txtTotalAbonosDolares = Format(FixNulos(GridEX1.Value(GridEX1.Columns("TOT_HABER_DOLARES").Index), vbDouble), "###,###,###.00")

GridEX1.ContinuousScroll = True

GridEX1.FrozenColumns = 2
Exit Function

errores:
    errores err.Number
End Function

Private Sub acbOkCancel_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "ACEPTAR"
            EliminacionVoucherCompleto
        Case "CANCELAR"
            Unload Me
    End Select
End Sub

Private Sub DTPFecha_CallbackKeyDown(ByVal KeyCode As Integer, ByVal Shift As Integer, ByVal CallbackField As String, CallbackDate As Date)
    If KeyCode = vbKeyReturn Then
        txtCod_Moneda.SetFocus
    End If
End Sub

Private Sub DTPFecha_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyReturn Then
        txtCod_Moneda.SetFocus
    End If
    
End Sub

Private Sub DTPFecha_LostFocus()
    txtTipo_Cambio.Text = DevuelveCampo("SELECT TIPO_VENTA FROM CN_TIPOCAMBIO WHERE FECHA = '" & DTPFecha & "'", cCONNECT)
    txtTipo_Cambio_Otros.Text = DevuelveCampo("SELECT dbo.FI_ObtieneTipoCambio_venta('" & DTPFecha.Value & "','EUR" & "')", cCONNECT)
    If Val(txtTipo_Cambio.Text) = 0 Then
        Aviso "No existe tipo de Cambio registrado para la Fecha " & DTPFecha.Value, 1
        DTPFecha.SetFocus
    End If
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "ADICIONAR"
            If TxtNum_Registro = "" Then Exit Sub
            txtGlosa_KeyPress vbKeyReturn
            Load frmMovimientos
            Set frmMovimientos.oParent = Me
            frmMovimientos.sACCION = "I"
            frmMovimientos.bFlg_ConversionMoneda = bFlg_ConversionMoneda
            frmMovimientos.sCod_TipoDiario = sCod_TipoDiario
            frmMovimientos.dNum_Transaccion = dNum_Transaccion
            frmMovimientos.sAno = sAno_Registro
            frmMovimientos.sFec_Comprob = DTPFecha.Value
            frmMovimientos.speriodo = sPeriodo_Registro
            frmMovimientos.dNum_Registro = Val(TxtNum_Registro.Text)
            frmMovimientos.txtTipo_Cambio = Val(txtTipo_Cambio.Text)
            frmMovimientos.txtTipo_Cambio_Otros = Val(txtTipo_Cambio_Otros.Text)
            frmMovimientos.txtCod_Moneda.Text = txtCod_Moneda.Text
            frmMovimientos.DTPFecha = frmMovimientos.sFec_Comprob
            
            frmMovimientos.TxtCod_SubDiario = frmMovimientos.sCod_TipoDiario
            frmMovimientos.TxtDes_SubDiario = TxtDes_SubDiario.Text
            frmMovimientos.TxtAno = frmMovimientos.sAno
            frmMovimientos.TxtPeriodo = frmMovimientos.speriodo
            frmMovimientos.TxtNum_Registro = frmMovimientos.dNum_Registro
            frmMovimientos.txtGlosa = RTrim(txtGlosa.Text)
            frmMovimientos.Show vbModal
            Set frmMovimientos = Nothing
        Case "MODIFICAR"
            If GridEX1.RowCount = 0 Then Exit Sub
            
            If GridEX1.Value(GridEX1.Columns("FLG_EDITABLE").Index) = "N" And ComputerName <> "JCACERES" Then
                Aviso "ESTE REGISTRO NO SE PERMITE MODIFICAR.", 1
                Exit Sub
            End If
            txtGlosa_KeyPress vbKeyReturn
            
            Load frmMovimientos
            Set frmMovimientos.oParent = Me
            frmMovimientos.sACCION = "U"
            frmMovimientos.bFlg_ConversionMoneda = bFlg_ConversionMoneda
            frmMovimientos.sCod_TipoDiario = sCod_TipoDiario
            frmMovimientos.sAno = sAno_Registro
            frmMovimientos.dNum_Transaccion = dNum_Transaccion
            frmMovimientos.speriodo = sPeriodo_Registro
            frmMovimientos.dNum_Registro = TxtNum_Registro.Text
            frmMovimientos.sFec_Comprob = DTPFecha.Value
            
            frmMovimientos.TxtCod_SubDiario = frmMovimientos.sCod_TipoDiario
            frmMovimientos.TxtDes_SubDiario = TxtDes_SubDiario.Text
            frmMovimientos.DTPFecha = frmMovimientos.sFec_Comprob
            frmMovimientos.TxtAno = frmMovimientos.sAno
            frmMovimientos.TxtPeriodo = frmMovimientos.speriodo
            frmMovimientos.TxtNum_Registro = frmMovimientos.dNum_Registro
            
            CompletaDatos
            DisabledFrameData2
            frmMovimientos.Show vbModal
            Set frmMovimientos = Nothing
            
        Case "ELIMINAR"
            If GridEX1.RowCount = 0 Then Exit Sub
            If GridEX1.Value(GridEX1.Columns("FLG_EDITABLE").Index) = "N" Then
                Aviso "ESTE REGISTRO NO SE PERMITE MODIFICAR.", 1
                Exit Sub
            End If
            
            txtGlosa_KeyPress vbKeyReturn
            
            Load frmMovimientos
            Set frmMovimientos.oParent = Me
            frmMovimientos.sACCION = "D"
            frmMovimientos.sCod_TipoDiario = sCod_TipoDiario
            frmMovimientos.bFlg_ConversionMoneda = bFlg_ConversionMoneda
            frmMovimientos.sAno = sAno_Registro
            frmMovimientos.dNum_Transaccion = dNum_Transaccion
            frmMovimientos.speriodo = sPeriodo_Registro
            frmMovimientos.dNum_Registro = TxtNum_Registro.Text
            frmMovimientos.sFec_Comprob = DTPFecha.Value
            
            frmMovimientos.TxtCod_SubDiario = frmMovimientos.sCod_TipoDiario
            frmMovimientos.TxtDes_SubDiario = TxtDes_SubDiario.Text
            frmMovimientos.DTPFecha = frmMovimientos.sFec_Comprob
            frmMovimientos.TxtAno = frmMovimientos.sAno
            frmMovimientos.TxtPeriodo = frmMovimientos.speriodo
            frmMovimientos.TxtNum_Registro = frmMovimientos.dNum_Registro
            
            CompletaDatos
            frmMovimientos.fraData1.Enabled = False
            'frmMovimientos.fraData2.Enabled = False
            DisabledFrameData2
            
            frmMovimientos.fraData3.Enabled = False
            frmMovimientos.fraData4.Enabled = False
            
            frmMovimientos.Show vbModal
            Set frmMovimientos = Nothing

        Case "CONSULTAR"
            If GridEX1.RowCount = 0 Then Exit Sub
            
            txtGlosa_KeyPress vbKeyReturn
            
            Load frmMovimientos
            Set frmMovimientos.oParent = Me
            frmMovimientos.sACCION = "U"
            frmMovimientos.sCod_TipoDiario = sCod_TipoDiario
            frmMovimientos.bFlg_ConversionMoneda = bFlg_ConversionMoneda
            frmMovimientos.sAno = sAno_Registro
            frmMovimientos.dNum_Transaccion = dNum_Transaccion
            frmMovimientos.speriodo = sPeriodo_Registro
            frmMovimientos.dNum_Registro = TxtNum_Registro.Text
            frmMovimientos.sFec_Comprob = DTPFecha.Value
            
            frmMovimientos.TxtCod_SubDiario = frmMovimientos.sCod_TipoDiario
            frmMovimientos.TxtDes_SubDiario = TxtDes_SubDiario.Text
            frmMovimientos.DTPFecha = frmMovimientos.sFec_Comprob
            frmMovimientos.TxtAno = frmMovimientos.sAno
            frmMovimientos.TxtPeriodo = frmMovimientos.speriodo
            frmMovimientos.TxtNum_Registro = frmMovimientos.dNum_Registro
            
            CompletaDatos
            frmMovimientos.fraData1.Enabled = False
            frmMovimientos.fraData2.Enabled = False
            frmMovimientos.fraData3.Enabled = False
            frmMovimientos.fraData4.Enabled = False
            
            frmMovimientos.acbOkCancel.ChangeProperty "ENABLED", 0, False
            
            frmMovimientos.Show vbModal
            Set frmMovimientos = Nothing

        Case "GENERARCERTIFICADO"
            GenerarCertificados
        Case "REVERTIRCERTIFICADO"
            RevertirCertificados
        Case "REEMPLAZARCERTIFICADO"
            ReemplazarCertificados
        Case "IMPRIMIR"
            If GridEX1.RowCount = 0 Then Exit Sub
            Dim vResp As Variant
            vResp = MsgBox("Desea Imprimir en Microsoft Excel ? ", vbYesNo + vbQuestion, "Confirmación")
            If vResp = vbYes Then
                Imprimir_Excel
            Else
                Imprimir_OO
            End If
        Case "ASOCIARDOC"
            If GridEX1.RowCount = 0 Then Exit Sub
            If GridEX1.Value(GridEX1.Columns("FLG_EDITABLE").Index) = "N" Then
                Aviso "ESTE REGISTRO NO SE PERMITE MODIFICAR.", 1
                Exit Sub
            End If
            If RTrim(frmAsocDocumAdministr.txtNum_Corre.Text) <> "" Then
                Aviso "esta opción es únicamente cuando no se tiene asociado Documento Administrativo.", 1
                Exit Sub
            End If
            txtGlosa_KeyPress vbKeyReturn
            
            Load frmAsocDocumAdministr
            Set frmAsocDocumAdministr.oParent = Me
            frmAsocDocumAdministr.sCancelaCtaCte = "S"
            frmAsocDocumAdministr.sACCION = "U"
            frmAsocDocumAdministr.sCod_TipoDiario = sCod_TipoDiario
            frmAsocDocumAdministr.sAno = sAno_Registro
            frmAsocDocumAdministr.dNum_Transaccion = dNum_Transaccion
            frmAsocDocumAdministr.speriodo = sPeriodo_Registro
            frmAsocDocumAdministr.dNum_Registro = TxtNum_Registro.Text
            frmAsocDocumAdministr.sFec_Comprob = DTPFecha.Value
            frmAsocDocumAdministr.sSecuencia = RTrim(GridEX1.Value(GridEX1.Columns("SECUENCIA").Index))
            
            frmAsocDocumAdministr.sFlg_TipMondoc = RTrim(GridEX1.Value(GridEX1.Columns("FLG_TIPMONDOC_ASOCIADA").Index))
        
            frmAsocDocumAdministr.txtNum_Corre = RTrim(GridEX1.Value(GridEX1.Columns("NUM_CORRE").Index))
            frmAsocDocumAdministr.txtSec_Corre = RTrim(GridEX1.Value(GridEX1.Columns("SEC_CORRE").Index))
                    
            CompletaDatosAsocDocum
            frmAsocDocumAdministr.Show vbModal
            Set frmAsocDocumAdministr = Nothing
            
        Case "ASOCDOCSINCTACTE"
            If GridEX1.RowCount = 0 Then Exit Sub
            If GridEX1.Value(GridEX1.Columns("FLG_EDITABLE").Index) = "N" Then
                Aviso "ESTE REGISTRO NO SE PERMITE MODIFICAR.", 1
                Exit Sub
            End If
            If RTrim(frmAsocDocumAdministr.txtNum_Corre.Text) <> "" Then
                Aviso "esta opción es únicamente cuando no se tiene asociado Documento Administrativo.", 1
                Exit Sub
            End If
            txtGlosa_KeyPress vbKeyReturn
            
            Load frmAsocDocumAdministr
            frmAsocDocumAdministr.sCancelaCtaCte = "N"
            Set frmAsocDocumAdministr.oParent = Me
            frmAsocDocumAdministr.sACCION = "U"
            frmAsocDocumAdministr.sCod_TipoDiario = sCod_TipoDiario
            frmAsocDocumAdministr.sAno = sAno_Registro
            frmAsocDocumAdministr.dNum_Transaccion = dNum_Transaccion
            frmAsocDocumAdministr.speriodo = sPeriodo_Registro
            frmAsocDocumAdministr.dNum_Registro = TxtNum_Registro.Text
            frmAsocDocumAdministr.sFec_Comprob = DTPFecha.Value
            frmAsocDocumAdministr.sSecuencia = RTrim(GridEX1.Value(GridEX1.Columns("SECUENCIA").Index))
            
            frmAsocDocumAdministr.sFlg_TipMondoc = RTrim(GridEX1.Value(GridEX1.Columns("FLG_TIPMONDOC_ASOCIADA").Index))
        
            frmAsocDocumAdministr.txtNum_Corre = RTrim(GridEX1.Value(GridEX1.Columns("NUM_CORRE").Index))
            frmAsocDocumAdministr.txtSec_Corre = RTrim(GridEX1.Value(GridEX1.Columns("SEC_CORRE").Index))
                    
            CompletaDatosAsocDocum
            frmAsocDocumAdministr.Show vbModal
            Set frmAsocDocumAdministr = Nothing
        
        Case "SALIR"
            Unload Me
    End Select
End Sub

Private Sub GridEX1_BeforeColEdit(ByVal ColIndex As Integer, ByVal Cancel As GridEX20.JSRetBoolean)
    Cancel = True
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

Private Sub GridEX1_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
    If GridEX1.RowCount > 0 And GridEX1.Columns.Count > 2 Then
        txtNum_Ruc = GridEX1.Value(GridEX1.Columns("ANALISIS").Index)
        txtDes_Anexo = GridEX1.Value(GridEX1.Columns("DES_ANEXO").Index)
        txtCod_TipAnex = GridEX1.Value(GridEX1.Columns("COD_TIPANEX").Index)
        txtCod_Anxo = GridEX1.Value(GridEX1.Columns("COD_ANXO").Index)
        txtDoc_Sunat = GridEX1.Value(GridEX1.Columns("DOC_SUNAT").Index)
        txtDes_TipDoc = GridEX1.Value(GridEX1.Columns("DES_TIPDOC").Index)
        txtSer_Docum = GridEX1.Value(GridEX1.Columns("SER_DOCUM").Index)
        txtNum_Docum = GridEX1.Value(GridEX1.Columns("NUM_DOCUM").Index)
        txtFec_VenDoc.Text = FixNulos(GridEX1.Value(GridEX1.Columns("FEC_VENDOC").Index), vbString)
        txtGlosaDet = GridEX1.Value(GridEX1.Columns("GLOSA").Index)
        txtCod_CenCosto = GridEX1.Value(GridEX1.Columns("COD_CENCOSTO").Index)
        txtDes_CenCosto = GridEX1.Value(GridEX1.Columns("DES_CENCOSTO").Index)
        txtAnalisisAdicional = GridEX1.Value(GridEX1.Columns("Analisis_Adicional").Index)
        txtTipo_Cambio_Det.Text = GridEX1.Value(GridEX1.Columns("TIPO_CAMBIO").Index)
        txtTipo_Cambio_Otros_Det.Text = GridEX1.Value(GridEX1.Columns("TIPO_CAMBIO_OTROS").Index)
    End If
End Sub

Private Sub TxtCod_SubDiario_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    Call Busca_SubDiario2("1")
End If
End Sub






Private Sub TxtDes_SubDiario_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    Call Busca_SubDiario2("2")
End If
End Sub

Sub Busca_SubDiario2(Tipo As String)
Dim oTipo As New frmBusqGeneral3
Dim iCol As Long

Set oTipo.oParent = Me

If Tipo = "1" Then
    strSQL = "SELECT Cod_SubDiario as Codigo, Des_SubDiario as Descripcion from cn_subdiario where Cod_SubDiario like '" & Trim(TxtCod_SubDiario.Text) & "%'"
Else
    strSQL = "SELECT Cod_SubDiario as Codigo, Des_SubDiario as Descripcion from cn_subdiario where Des_SubDiario like '%" & Trim(TxtDes_SubDiario.Text) & "%'"
End If
With oTipo
    Set .oParent = Me
    .sQuery = strSQL
    .CARGAR_DATOS
    .Caption = "Selccionar SubDiario"
    Codigo = ".."
    Set rstAux = .gexLista.ADORecordset
    If rstAux.RecordCount = 0 Then DTPFecha.SetFocus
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
        DTPFecha.SetFocus
    End If
End With

Codigo = "": Descripcion = ""
Unload oTipo
Set oTipo = Nothing
rstAux.Close
Set rstAux = Nothing
End Sub




Private Sub txtGlosa_KeyPress(KeyAscii As Integer)
On Error GoTo errx
Dim sSQL As String
Dim mRs As ADODB.Recordset
Dim sNum_Comprobante As String

    If KeyAscii = vbKeyReturn And (sACCION = "I" Or sACCION = "U" Or sACCION = "D") Then
            sSQL = "exec CN_MOVIMIENTO_MAN '$',$,'$','$','$',$ , '$','$','$','$','$',$,$,'$','$','$',$,'$',$,$,'$'"
            sSQL = VBsprintf(sSQL, sACCION, dNum_Transaccion, _
                TxtCod_SubDiario.Text, sAno_Registro, sPeriodo_Registro, _
                Val(TxtNum_Registro.Text), _
                sNum_Comprobante, DTPFecha.Value, _
                txtGlosa.Text, vusu, ComputerName(), Val(txtTipo_Cambio.Text), Val(txtTipo_Cambio_Otros.Text), _
                sCalendarioAjuste, txtCod_Moneda.Text, "S", 1, "S", 0, 0, "")
            Set mRs = GetRecordset(cCONNECT, sSQL)
            If Not mRs Is Nothing Then
                If sACCION = "I" Then
                    dNum_Transaccion = mRs!Num_Transaccion
                    TxtNum_Registro = mRs!Num_Registro
                    dNum_Registro = mRs!Num_Registro
                End If
                oParent.Buscar
                txtCod_UsuarioCreacion.Text = mRs!Cod_Usuario_UltMod
                txtCod_Estación.Text = mRs!Cod_Estacion_UltMod
                mRs.Close
                Set mRs = Nothing
                Me.fraDatosPrincipales.Enabled = False

                If Not bRegistroAdicionado Then
                    sACCION = "U"
                    bRegistroAdicionado = True
                End If

                FunctButt1.SetFocus
            End If
    End If
    Exit Sub
errx:
    errores err.Number
End Sub

Private Sub TxtCod_Moneda_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    If Trim(txtCod_Moneda.Text) = "" Then
         Call MUESTRA_MONEDAS(3)
    Else
        Call MUESTRA_MONEDAS(1)
    End If
End If

End Sub

Sub MUESTRA_MONEDAS(Tipo As Integer)
    Select Case Tipo
        Case 1:
                strSQL = "SELECT NOM_MONEDA from TG_MONEDA where Flg_Registro_Contable = 'S' AND COD_MONEDA = '" & txtCod_Moneda.Text & "'"
                txtNom_Moneda.Text = Trim(DevuelveCampo(strSQL, cCONNECT))
                txtGlosa.SetFocus
        Case 2, 3:
                Dim oTipo As New frmBusqGeneral
                Dim Rs As New ADODB.Recordset
                Set oTipo.oParent = Me
                
                If Tipo = 2 Then
                    oTipo.sQuery = "SELECT cod_moneda as Código, NOM_MONEDA as Descripción FROM TG_MONEDA  WHERE Flg_Registro_Contable = 'S' AND  NOM_MONEDA LIKE '" & Trim(txtNom_Moneda.Text) & "%'"
                Else
                    oTipo.sQuery = "SELECT cod_moneda as Código, NOM_MONEDA as Descripción FROM TG_MONEDA WHERE Flg_Registro_Contable = 'S' "
                End If
                
                oTipo.CARGAR_DATOS
                oTipo.Show 1
                If Codigo <> "" Then
                    txtCod_Moneda.Text = Trim(Codigo)
                    txtNom_Moneda.Text = Trim(Descripcion)
                    txtGlosa.SetFocus
                End If
                Codigo = "": Descripcion = ""
                Set oTipo = Nothing
                Set Rs = Nothing
    End Select
End Sub


Private Sub EliminacionVoucherCompleto()
On Error GoTo errx
Dim vMsg As Variant
Dim sSQL As String

If GridEX1.RowCount > 0 Then
    MsgBox "VOUCHER CONTIENE " & GridEX1.RowCount & " ITEMS. SI CONFIRMA SE ELIMINARAN TODO EL ASIENTO CONTABLE", vbExclamation, "MESAJE DE ADVERTENCIA"
End If

vMsg = MsgBox("Confirma Eliminación de Asiento ? ", vbYesNo)

If vMsg = vbYes Then
    
        sSQL = "exec CN_MOVIMIENTO_MAN '$',$,'$','$','$',$ , '$','$','$','$','$',$,$,'$','$','$',$"
        sSQL = VBsprintf(sSQL, sACCION, dNum_Transaccion, _
            sCod_TipoDiario, sAno_Registro, sPeriodo_Registro, _
            Val(TxtNum_Registro.Text), _
            "", DTPFecha.Value, _
            txtGlosa.Text, vusu, ComputerName(), Val(txtTipo_Cambio.Text), Val(txtTipo_Cambio_Otros.Text), _
            sCalendarioAjuste, txtCod_Moneda.Text, "S", 1)

    ExecuteSQL cCONNECT, sSQL
    oParent.Buscar
    Unload Me
End If

Exit Sub
errx:
    MsgBox err.Description, vbCritical, "Error"
End Sub



Private Sub GenerarCertificados()
Dim vMsg As Variant
Dim vMsg2 As Variant
Dim sSQL As String
Dim sUsarCertifReservado As String

vMsg = MsgBox("Confirma Generación de Certificados de Retención IGV ? ", vbYesNo)

If vMsg = vbYes Then
   
   vMsg2 = MsgBox("Desea utilizar Certificados de IGV Reservados ? ", vbYesNo)
   If vMsg2 = vbYes Then
     sUsarCertifReservado = "S"
   Else
     sUsarCertifReservado = "N"
   End If
     
    sSQL = "CN_Generar_Certificados '$','$','$','$','$',$,'$'"
    
    sSQL = VBsprintf(sSQL, sCod_Empresa, sCod_Sucursal, _
        sCod_TipoDiario, sAno_Registro, sPeriodo_Registro, _
        Val(TxtNum_Registro.Text), sUsarCertifReservado)
        
    ExecuteSQL cCONNECT, sSQL
    oParent.Buscar
    Unload Me
End If

End Sub

Private Sub RevertirCertificados()
Dim vMsg As Variant
Dim sSQL As String

vMsg = MsgBox("Confirma Reversión de Certificados de Retención IGV ? ", vbYesNo)

If vMsg = vbYes Then
   
    sSQL = "CN_Revertir_Certificados '$','$','$','$','$',$"
    
    sSQL = VBsprintf(sSQL, sCod_Empresa, sCod_Sucursal, _
        sCod_TipoDiario, sAno_Registro, sPeriodo_Registro, _
        Val(TxtNum_Registro.Text))
    
    ExecuteSQL cCONNECT, sSQL
    oParent.Buscar
    Unload Me
End If

End Sub


Private Sub ReemplazarCertificados()
Dim vMsg As Variant
Dim sSQL As String

vMsg = MsgBox("Confirma Anular/ Reemplazar Certificados de Retención IGV ? ", vbYesNo)

If vMsg = vbYes Then
    vMsg = MsgBox("ESTE PROCESO ES IRREVERSIBLE : Confirma Anular/ Reemplazar Certificados de Retención IGV ? ", vbYesNo)
    
    If vMsg = vbYes Then
        sSQL = "CN_Reemplaza_Certificados '$','$','$','$','$',$,'$'"
        
        sSQL = VBsprintf(sSQL, sCod_Empresa, sCod_Sucursal, _
            sCod_TipoDiario, sAno_Registro, sPeriodo_Registro, _
            Val(TxtNum_Registro.Text), vusu)
            
        ExecuteSQL cCONNECT, sSQL
        oParent.Buscar
        Unload Me
    End If
End If

End Sub

Private Sub CompletaDatos()
    frmMovimientos.txtSEcuencia = GridEX1.Value(GridEX1.Columns("SECUENCIA").Index)
    frmMovimientos.txtCuenta = RTrim(GridEX1.Value(GridEX1.Columns("COD_CTACONT").Index))
    frmMovimientos.txtDes_Cuenta = RTrim(GridEX1.Value(GridEX1.Columns("DES_CTACONT").Index))
    frmMovimientos.txtNum_Ruc = RTrim(GridEX1.Value(GridEX1.Columns("ANALISIS").Index))
    frmMovimientos.txtDes_Anexo = RTrim(GridEX1.Value(GridEX1.Columns("DES_ANEXO").Index))
    frmMovimientos.txtCod_TipAnex = RTrim(GridEX1.Value(GridEX1.Columns("COD_TIPANEX").Index))
    frmMovimientos.txtCod_Anxo = RTrim(GridEX1.Value(GridEX1.Columns("COD_ANXO").Index))
    frmMovimientos.txtTipo_Cambio = RTrim(GridEX1.Value(GridEX1.Columns("TIPO_CAMBIO").Index))
    frmMovimientos.txtCod_Moneda = RTrim(GridEX1.Value(GridEX1.Columns("COD_MONEDA").Index))
    frmMovimientos.txtNom_Moneda = RTrim(GridEX1.Value(GridEX1.Columns("NOM_MONEDA").Index))
    frmMovimientos.sFlg_TipMondoc = RTrim(GridEX1.Value(GridEX1.Columns("FLG_TIPMONDOC_ASOCIADA").Index))

    frmMovimientos.txtNum_Corre = RTrim(GridEX1.Value(GridEX1.Columns("NUM_CORRE").Index))
    frmMovimientos.txtSec_Corre = RTrim(GridEX1.Value(GridEX1.Columns("SEC_CORRE").Index))
    frmMovimientos.txtTipo_Cambio_Otros = RTrim(GridEX1.Value(GridEX1.Columns("TIPO_CAMBIO_OTROS").Index))

    If GridEX1.Value(GridEX1.Columns("flg_DEBEHABER").Index) = "D" Then
        frmMovimientos.txtDebeSol = RTrim(GridEX1.Value(GridEX1.Columns("Imp_Debe_Soles").Index))
        frmMovimientos.txtDebeDol = RTrim(GridEX1.Value(GridEX1.Columns("Imp_Debe_Dolares").Index))
        frmMovimientos.txtDebeOtros = RTrim(GridEX1.Value(GridEX1.Columns("Imp_Otros").Index))
    Else
        frmMovimientos.txtHaberSol = RTrim(GridEX1.Value(GridEX1.Columns("Imp_Haber_Soles").Index))
        frmMovimientos.txtHaberDol = RTrim(GridEX1.Value(GridEX1.Columns("Imp_Haber_Dolares").Index))
        frmMovimientos.txtHaberOtros = RTrim(GridEX1.Value(GridEX1.Columns("Imp_Otros").Index))
    End If
    frmMovimientos.txtFec_VenDoc.Text = FixNulos(GridEX1.Value(GridEX1.Columns("Fec_VenDoc").Index), vbString)
    frmMovimientos.txtCod_CenCosto.Text = RTrim(GridEX1.Value(GridEX1.Columns("Cod_CenCosto").Index))
    frmMovimientos.txtDes_CenCosto.Text = RTrim(GridEX1.Value(GridEX1.Columns("Des_CenCosto").Index))
    frmMovimientos.txtAnalisisAdicional.Text = RTrim(GridEX1.Value(GridEX1.Columns("Analisis_Adicional").Index))
    frmMovimientos.txtGlosa.Text = RTrim(GridEX1.Value(GridEX1.Columns("Glosa").Index))
    
    frmMovimientos.optCtaCteSistemaAdministrativo.Value = True
    
    If RTrim(frmMovimientos.txtNum_Corre.Text) <> "" Then 'And RTrim(GridEX1.Value(GridEX1.Columns("FLG_CTACTE_CONTABLE").Index)) = "N" Then
        frmMovimientos.optCtaCteSistemaAdministrativo.Value = True
        frmMovimientos.txtCod_Moneda.Enabled = False
    Else
        frmMovimientos.optDocumentoContable.Value = True
        frmMovimientos.txtCod_Moneda.Enabled = True
    End If
    
    If RTrim(frmMovimientos.txtNum_Corre.Text) <> "" Then
        frmMovimientos.txtNum_Corre = RTrim(GridEX1.Value(GridEX1.Columns("NUM_CORRE").Index))
        frmMovimientos.txtSec_Corre = RTrim(GridEX1.Value(GridEX1.Columns("SEC_CORRE").Index))
    End If
    
    frmMovimientos.optCtaCteSistemaAdministrativo.Enabled = False
    'frmMovimientos.optDocumentoContable.Enabled = False
    
    If frmMovimientos.optDocumentoContable.Value = True Then
        frmMovimientos.txtDoc_Sunat.Enabled = True 'CA
        frmMovimientos.txtDes_TipDoc.Enabled = True 'CA
    Else
        frmMovimientos.txtDoc_Sunat.Enabled = False 'CA
        frmMovimientos.txtDes_TipDoc.Enabled = False  'CA
    End If
    
    frmMovimientos.txtDoc_Sunat = RTrim(GridEX1.Value(GridEX1.Columns("DOC_SUNAT").Index))
    frmMovimientos.sCod_tipdoc = RTrim(GridEX1.Value(GridEX1.Columns("COD_TIPDOC").Index))
    frmMovimientos.sFlg_Anticipos = RTrim(DevuelveCampo("SELECT FLG_ANTICIPOS FROM CN_TIPOSDOCUM WHERE COD_TIPDOC = '" & frmMovimientos.sCod_tipdoc & "'", cCONNECT))
    frmMovimientos.txtDes_TipDoc = RTrim(GridEX1.Value(GridEX1.Columns("DES_TIPDOC").Index))
    frmMovimientos.txtSer_Docum = RTrim(GridEX1.Value(GridEX1.Columns("SER_DOCUM").Index))
    frmMovimientos.txtNum_Docum = RTrim(GridEX1.Value(GridEX1.Columns("NUM_DOCUM").Index))
    
    frmMovimientos.txtCod_TipoOri.Text = RTrim(GridEX1.Value(GridEX1.Columns("Cod_TipoOri").Index))
    
    If frmMovimientos.optDocumentoContable.Value = True Then
        frmMovimientos.txtNum_Ruc.Enabled = True 'ca
        frmMovimientos.txtDes_Anexo.Enabled = True 'ca
    Else
        frmMovimientos.txtNum_Ruc.Enabled = False 'ca
        frmMovimientos.txtDes_Anexo.Enabled = False  'ca
    End If
    frmMovimientos.cmdNuevoDocum.Enabled = False
    
    frmMovimientos.txtCod_Moneda_Asociada.Text = RTrim(GridEX1.Value(GridEX1.Columns("COD_MONEDA_ASOCIADA").Index))
    frmMovimientos.txtNom_Moneda_Asociada.Text = RTrim(GridEX1.Value(GridEX1.Columns("NOM_MONEDA_ASOCIADA").Index))
    
    If frmMovimientos.sFlg_TipMondoc = "1" Then
        If Val(frmMovimientos.txtDebeSol.Text) <> 0 Then
            frmMovimientos.txtDebeSol.TabIndex = 0
        Else
            frmMovimientos.txtHaberSol.TabIndex = 0
        End If
    End If
    
    If frmMovimientos.sFlg_TipMondoc = "2" Then
        If Val(frmMovimientos.txtDebeDol.Text) <> 0 Then
            frmMovimientos.txtDebeDol.TabIndex = 0
        Else
            frmMovimientos.txtHaberDol.TabIndex = 0
        End If
    
    End If
    
    If frmMovimientos.sFlg_TipMondoc = "" Then
        If Val(frmMovimientos.txtDebeOtros.Text) <> 0 Then
            frmMovimientos.txtDebeOtros.TabIndex = 0
        Else
            frmMovimientos.txtHaberOtros.TabIndex = 0
        End If
    End If
    
End Sub


Private Sub LimpiaDatosConsulta()
    txtNum_Ruc = ""
    txtDes_Anexo = ""
    txtCod_TipAnex = ""
    txtCod_Anxo = ""
    txtDoc_Sunat = ""
    txtDes_TipDoc = ""
    txtSer_Docum = ""
    txtNum_Docum = ""
    txtFec_VenDoc.Text = ""
    txtGlosaDet = ""
    txtCod_CenCosto = ""
    txtDes_CenCosto = ""
    txtAnalisisAdicional = ""
End Sub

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

Dim sEmpresa As String
sEmpresa = DevuelveCampo("SELECT Des_Empresa From SEGURIDAD..SEG_EMPRESAS WHERE Cod_Empresa = '" & vemp & "'", cCONNECT)

Ruta = vRuta & "\RptVoucherContabilidadNew.OTS"
Set oo = CreateObject("ooBusiness.Calc")
oo.OfficeTemplateSheet = Ruta
oo.OfficeDocumentSheet = Replace(Ruta, ".OTS", Format(Now, "YYYYMMDDHHMMSSMM") & ".ods")
oo.MacroLibraryName = "Library1"
oo.MacroModuleName = "Module1"
oo.MacroName = "Reporte"
oo.run cCONNECT, GridEX1.Value(GridEX1.Columns("NUM_TRANSACCION").Index)
Set oo = Nothing

Exit Sub
errReporte:
    MsgBox err.Description, vbCritical, "Print Voucher Finanzas"
End Sub

Private Sub CompletaDatosAsocDocum()
    frmAsocDocumAdministr.sFlg_TipMondoc = RTrim(GridEX1.Value(GridEX1.Columns("FLG_TIPMONDOC_ASOCIADA").Index))

    frmAsocDocumAdministr.txtNum_Corre = RTrim(GridEX1.Value(GridEX1.Columns("NUM_CORRE").Index))
    frmAsocDocumAdministr.txtSec_Corre = RTrim(GridEX1.Value(GridEX1.Columns("SEC_CORRE").Index))
   
    frmAsocDocumAdministr.optCtaCteSistemaAdministrativo.Value = True
    
    frmAsocDocumAdministr.optCtaCteSistemaAdministrativo.Value = True
   
    frmAsocDocumAdministr.txtDoc_Sunat.Enabled = True 'CA
    frmAsocDocumAdministr.txtDes_TipDoc.Enabled = True 'CA
    
    frmAsocDocumAdministr.txtDoc_Sunat = RTrim(GridEX1.Value(GridEX1.Columns("DOC_SUNAT").Index))
    frmAsocDocumAdministr.sCod_tipdoc = RTrim(GridEX1.Value(GridEX1.Columns("COD_TIPDOC").Index))
    frmAsocDocumAdministr.sFlg_Anticipos = RTrim(DevuelveCampo("SELECT FLG_ANTICIPOS FROM CN_TIPOSDOCUM WHERE COD_TIPDOC = '" & frmMovimientos.sCod_tipdoc & "'", cCONNECT))
    frmAsocDocumAdministr.txtDes_TipDoc = RTrim(GridEX1.Value(GridEX1.Columns("DES_TIPDOC").Index))
    frmAsocDocumAdministr.txtSer_Docum = RTrim(GridEX1.Value(GridEX1.Columns("SER_DOCUM").Index))
    frmAsocDocumAdministr.txtNum_Docum = RTrim(GridEX1.Value(GridEX1.Columns("NUM_DOCUM").Index))
    
    
    frmAsocDocumAdministr.txtCod_TipoOri.Text = RTrim(GridEX1.Value(GridEX1.Columns("Cod_TipoOri").Index))
    
    
    frmAsocDocumAdministr.txtCod_Moneda_Asociada.Text = RTrim(GridEX1.Value(GridEX1.Columns("COD_MONEDA_ASOCIADA").Index))
    frmAsocDocumAdministr.txtNom_Moneda_Asociada.Text = RTrim(GridEX1.Value(GridEX1.Columns("NOM_MONEDA_ASOCIADA").Index))
    
    frmAsocDocumAdministr.sCod_TipAnex = RTrim(GridEX1.Value(GridEX1.Columns("cod_tipanex").Index))
    frmAsocDocumAdministr.sCod_Anxo = RTrim(GridEX1.Value(GridEX1.Columns("cod_anxo").Index))
    frmAsocDocumAdministr.sFlg_TipMondoc = RTrim(GridEX1.Value(GridEX1.Columns("FLG_TIPMONDOC_ASOCIADA").Index))
    
End Sub



Private Sub DisabledFrameData2()
frmMovimientos.optCtaCteSistemaAdministrativo.Enabled = False
frmMovimientos.optDocumentoContable.Enabled = False
frmMovimientos.txtCod_TipoOri.Enabled = False
frmMovimientos.txtDes_TipoOri.Enabled = False
frmMovimientos.txtDoc_Sunat.Enabled = False
frmMovimientos.txtDes_TipDoc.Enabled = False
frmMovimientos.cmdNuevoDocum.Enabled = False
frmMovimientos.txtSer_Docum.Enabled = False
frmMovimientos.txtNum_Docum.Enabled = False
frmMovimientos.txtFec_VenDoc.Enabled = False
frmMovimientos.txtNum_Corre.Enabled = False
frmMovimientos.txtSec_Corre.Enabled = False

If frmMovimientos.txtCod_Moneda_Asociada.Text <> "SOL" Then
    frmMovimientos.txtCod_Moneda_Asociada.Enabled = True
    frmMovimientos.txtNom_Moneda_Asociada.Enabled = True
End If


End Sub




