VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Begin VB.Form FrmReq_sunat 
   Caption         =   "Reportes Contables"
   ClientHeight    =   7140
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   7710
   LinkTopic       =   "Form1"
   ScaleHeight     =   7140
   ScaleWidth      =   7710
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame FraTipos 
      Caption         =   "Tipos Formatos"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   3600
      Left            =   0
      TabIndex        =   49
      Top             =   0
      Width           =   7572
      Begin VB.OptionButton OptMayor_Cierre 
         Caption         =   "Mayor Auxiliar Cierre"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00008000&
         Height          =   255
         Left            =   3960
         TabIndex        =   65
         Top             =   720
         Width           =   2295
      End
      Begin VB.OptionButton OptDiario_Cierre 
         Caption         =   "Diario Auxiliar Cierre"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00008000&
         Height          =   255
         Left            =   1200
         TabIndex        =   64
         Top             =   1080
         Width           =   2175
      End
      Begin VB.OptionButton optRegCompras 
         Caption         =   "Registro de Compras"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00008000&
         Height          =   255
         Left            =   3960
         TabIndex        =   63
         Top             =   3240
         Width           =   2295
      End
      Begin VB.OptionButton OptVentas 
         Caption         =   "Registro de Ventas"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00008000&
         Height          =   255
         Left            =   1200
         TabIndex        =   62
         Top             =   3240
         Width           =   2295
      End
      Begin VB.OptionButton OptDiarioAuxiliar 
         Caption         =   "Resumen Diario Auxiliar"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   1200
         TabIndex        =   61
         Top             =   360
         Value           =   -1  'True
         Width           =   2655
      End
      Begin VB.OptionButton OptDiario 
         Caption         =   "Diario Auxiliar"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00008000&
         Height          =   255
         Left            =   1200
         TabIndex        =   60
         Top             =   720
         Width           =   1935
      End
      Begin VB.OptionButton OptMayorAuxiliar 
         Caption         =   "Mayor Auxiliar"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00008000&
         Height          =   255
         Left            =   3960
         TabIndex        =   59
         Top             =   360
         Width           =   1815
      End
      Begin VB.OptionButton OptMayorGeneral 
         Caption         =   "Mayor General"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   3960
         TabIndex        =   58
         Top             =   1080
         Width           =   1935
      End
      Begin VB.OptionButton OptDiarioGeneral 
         Caption         =   "Diario General"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   1200
         TabIndex        =   57
         Top             =   1440
         Width           =   1695
      End
      Begin VB.OptionButton OptAnalitico 
         Caption         =   "Mayor Análitico"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   3960
         TabIndex        =   56
         Top             =   1440
         Width           =   1935
      End
      Begin VB.OptionButton optBalanceGeneral 
         Caption         =   "Balance General"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   1200
         TabIndex        =   55
         Top             =   1800
         Width           =   2655
      End
      Begin VB.OptionButton optBalanceComprob 
         Caption         =   "Balance Comprobacion"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   3960
         TabIndex        =   54
         Top             =   1800
         Width           =   2535
      End
      Begin VB.OptionButton OptGanyPer 
         Caption         =   "Estado de ganancias y pérdidas por función"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   1200
         TabIndex        =   53
         Top             =   2160
         Width           =   4260
      End
      Begin VB.OptionButton OptGanyPerDet 
         Caption         =   "Estado de ganancias y pérdidas por función detallado"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   1200
         TabIndex        =   52
         Top             =   2520
         Width           =   5580
      End
      Begin VB.OptionButton optLibroBancos 
         Caption         =   "Libro Bancos"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   1200
         TabIndex        =   51
         Top             =   2880
         Width           =   1935
      End
      Begin VB.OptionButton optcajabanco 
         Caption         =   "Libro de Caja y Bancos"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   3960
         TabIndex        =   50
         Top             =   2520
         Width           =   3255
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Parámetros"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   2940
      Left            =   0
      TabIndex        =   13
      Top             =   3600
      Width           =   7572
      Begin VB.Frame FraAnalitica 
         Caption         =   "Cuenta"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   615
         Left            =   120
         TabIndex        =   39
         Top             =   1800
         Visible         =   0   'False
         Width           =   7215
         Begin VB.TextBox TxtDes_CtaAnalitica 
            BackColor       =   &H80000014&
            Height          =   285
            Left            =   2160
            TabIndex        =   41
            Top             =   240
            Width           =   4920
         End
         Begin VB.TextBox TxtCod_CtaAnalitica 
            BackColor       =   &H80000014&
            Height          =   285
            Left            =   720
            TabIndex        =   40
            Top             =   240
            Width           =   1440
         End
         Begin VB.Label Label7 
            AutoSize        =   -1  'True
            Caption         =   "Cuenta"
            Height          =   195
            Left            =   120
            TabIndex        =   42
            Tag             =   "Document Type"
            Top             =   240
            Width           =   510
         End
      End
      Begin VB.Frame FraCtas 
         Caption         =   "Cuentas"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   615
         Left            =   120
         TabIndex        =   32
         Top             =   1800
         Visible         =   0   'False
         Width           =   7332
         Begin VB.TextBox TxtCod_CtaINicial 
            BackColor       =   &H80000014&
            Height          =   285
            Left            =   600
            TabIndex        =   36
            Top             =   240
            Width           =   480
         End
         Begin VB.TextBox TxtDes_CtaInicial 
            BackColor       =   &H80000014&
            Height          =   285
            Left            =   1080
            TabIndex        =   35
            Top             =   240
            Width           =   2520
         End
         Begin VB.TextBox TxtCod_CtaFinal 
            BackColor       =   &H80000014&
            Height          =   285
            Left            =   4080
            TabIndex        =   34
            Top             =   240
            Width           =   480
         End
         Begin VB.TextBox TxtDes_CtaFinal 
            BackColor       =   &H80000014&
            Height          =   285
            Left            =   4560
            TabIndex        =   33
            Top             =   240
            Width           =   2640
         End
         Begin VB.Label Label3 
            AutoSize        =   -1  'True
            Caption         =   "Inicial"
            Height          =   195
            Left            =   120
            TabIndex        =   38
            Tag             =   "Document Type"
            Top             =   240
            Width           =   405
         End
         Begin VB.Label Label4 
            AutoSize        =   -1  'True
            Caption         =   "Final"
            Height          =   195
            Left            =   3720
            TabIndex        =   37
            Tag             =   "Document Type"
            Top             =   240
            Width           =   330
         End
      End
      Begin VB.TextBox txtPeriodo 
         BackColor       =   &H80000014&
         Height          =   285
         Left            =   2415
         MaxLength       =   2
         TabIndex        =   31
         Top             =   240
         Width           =   360
      End
      Begin VB.TextBox txtAno 
         BackColor       =   &H80000014&
         Height          =   285
         Left            =   1800
         MaxLength       =   4
         TabIndex        =   30
         Top             =   240
         Width           =   540
      End
      Begin VB.TextBox TxtDes_Periodo 
         BackColor       =   &H80000014&
         Height          =   285
         Left            =   2880
         TabIndex        =   29
         Top             =   240
         Width           =   3720
      End
      Begin VB.TextBox TxtNom_Moneda 
         BackColor       =   &H80000014&
         Height          =   285
         Left            =   2400
         TabIndex        =   28
         Text            =   "SOLES"
         Top             =   1160
         Width           =   4200
      End
      Begin VB.TextBox TxtCod_Moneda 
         BackColor       =   &H80000014&
         Height          =   285
         Left            =   1800
         MaxLength       =   4
         TabIndex        =   27
         Text            =   "SOL"
         Top             =   1160
         Width           =   540
      End
      Begin VB.TextBox TxtFilas 
         Alignment       =   1  'Right Justify
         BackColor       =   &H80000014&
         Height          =   285
         Left            =   7100
         MaxLength       =   4
         TabIndex        =   26
         Text            =   "70"
         Top             =   2520
         Visible         =   0   'False
         Width           =   345
      End
      Begin VB.TextBox TxtFolio 
         Alignment       =   1  'Right Justify
         BackColor       =   &H80000014&
         Height          =   285
         Left            =   1200
         MaxLength       =   4
         TabIndex        =   25
         Text            =   "1"
         Top             =   2520
         Visible         =   0   'False
         Width           =   345
      End
      Begin VB.Frame FraOpciones 
         BorderStyle     =   0  'None
         Height          =   255
         Left            =   120
         TabIndex        =   22
         Top             =   1545
         Visible         =   0   'False
         Width           =   7215
         Begin VB.OptionButton OptCuenta 
            Caption         =   "Cuenta Analítica"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Left            =   3720
            TabIndex        =   24
            Top             =   0
            Width           =   1815
         End
         Begin VB.OptionButton OptRango 
            Caption         =   "Rango Cuenta 2 digitos"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Left            =   960
            TabIndex        =   23
            Top             =   0
            Value           =   -1  'True
            Width           =   2415
         End
      End
      Begin VB.Frame fraPeriodoFinal 
         BorderStyle     =   0  'None
         Height          =   450
         Left            =   120
         TabIndex        =   18
         Top             =   600
         Visible         =   0   'False
         Width           =   7215
         Begin VB.TextBox TxtDes_PeriodoFinal 
            BackColor       =   &H80000014&
            Height          =   285
            Left            =   2760
            TabIndex        =   20
            Top             =   120
            Width           =   3720
         End
         Begin VB.TextBox txtPeriodoFinal 
            BackColor       =   &H80000014&
            Height          =   285
            Left            =   2295
            MaxLength       =   2
            TabIndex        =   19
            Top             =   120
            Width           =   360
         End
         Begin VB.Label Label5 
            Caption         =   "Período Final:"
            Height          =   420
            Left            =   1695
            TabIndex        =   21
            Tag             =   "Document Type"
            Top             =   0
            Width           =   660
         End
      End
      Begin VB.TextBox txtNro_Digitos 
         Height          =   285
         Left            =   2640
         MaxLength       =   2
         TabIndex        =   17
         Text            =   "3"
         Top             =   2520
         Visible         =   0   'False
         Width           =   456
      End
      Begin VB.CheckBox chkAnterirores 
         Caption         =   "Incluye Anteriores"
         Height          =   375
         Left            =   3240
         TabIndex        =   16
         Top             =   2440
         Visible         =   0   'False
         Width           =   1095
      End
      Begin VB.CheckBox chkPaginacion 
         Caption         =   "Incluye Paginación"
         Height          =   372
         Left            =   4320
         TabIndex        =   15
         Top             =   2440
         Width           =   1092
      End
      Begin VB.CheckBox chkGeneraArchivo 
         Caption         =   "Generar archivo"
         Height          =   345
         Left            =   5580
         TabIndex        =   14
         Top             =   2490
         Visible         =   0   'False
         Width           =   1485
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Año / Período:"
         Height          =   195
         Left            =   225
         TabIndex        =   47
         Tag             =   "Document Type"
         Top             =   315
         Width           =   1065
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Moneda:"
         Height          =   195
         Left            =   360
         TabIndex        =   46
         Tag             =   "Document Type"
         Top             =   1160
         Width           =   630
      End
      Begin VB.Label LblFilas 
         AutoSize        =   -1  'True
         Caption         =   "# de Filas por Pagina:"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   228
         Left            =   5400
         TabIndex        =   45
         Tag             =   "Document Type"
         Top             =   2520
         Visible         =   0   'False
         Width           =   1680
      End
      Begin VB.Label LblFolio 
         AutoSize        =   -1  'True
         Caption         =   "Desde Folio:"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   120
         TabIndex        =   44
         Tag             =   "Document Type"
         Top             =   2520
         Visible         =   0   'False
         Width           =   1050
      End
      Begin VB.Label lbNro_Digitos 
         AutoSize        =   -1  'True
         Caption         =   "Nro Digitos"
         Height          =   192
         Left            =   1680
         TabIndex        =   43
         Top             =   2520
         Visible         =   0   'False
         Width           =   780
      End
   End
   Begin VB.Frame Frame2 
      Caption         =   "Parámetros"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1815
      Left            =   0
      TabIndex        =   0
      Top             =   3600
      Visible         =   0   'False
      Width           =   7575
      Begin VB.TextBox Text1 
         BackColor       =   &H80000014&
         Height          =   285
         Left            =   3015
         TabIndex        =   9
         Top             =   240
         Width           =   3720
      End
      Begin VB.TextBox Text2 
         BackColor       =   &H80000014&
         Height          =   285
         Left            =   1935
         MaxLength       =   4
         TabIndex        =   8
         Top             =   240
         Width           =   540
      End
      Begin VB.TextBox Text3 
         BackColor       =   &H80000014&
         Height          =   285
         Left            =   2550
         MaxLength       =   2
         TabIndex        =   7
         Top             =   240
         Width           =   360
      End
      Begin VB.Frame Frame3 
         Caption         =   "Tipo de Reporte"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   465
         Left            =   1763
         TabIndex        =   4
         Top             =   600
         Width           =   4095
         Begin VB.OptionButton optexcel 
            Caption         =   "Excel "
            Height          =   195
            Left            =   480
            TabIndex        =   6
            Top             =   210
            Value           =   -1  'True
            Width           =   1215
         End
         Begin VB.OptionButton opttexto 
            Caption         =   "Modo Texto"
            Height          =   195
            Left            =   2400
            TabIndex        =   5
            Top             =   210
            Width           =   1215
         End
      End
      Begin VB.TextBox txtnum 
         Alignment       =   1  'Right Justify
         BackColor       =   &H80000014&
         Height          =   285
         Left            =   7155
         MaxLength       =   4
         TabIndex        =   3
         Text            =   "50"
         Top             =   1470
         Width           =   345
      End
      Begin VB.TextBox txtCod_Moneda2 
         BackColor       =   &H80000014&
         Height          =   285
         Left            =   1890
         MaxLength       =   4
         TabIndex        =   2
         Text            =   "SOL"
         Top             =   1140
         Width           =   540
      End
      Begin VB.TextBox TxtNom_Moneda2 
         BackColor       =   &H80000014&
         Height          =   285
         Left            =   2490
         TabIndex        =   1
         Text            =   "SOLES"
         Top             =   1140
         Width           =   4200
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         Caption         =   "Año / Período:"
         Height          =   195
         Left            =   360
         TabIndex        =   12
         Tag             =   "Document Type"
         Top             =   315
         Width           =   1065
      End
      Begin VB.Label Label8 
         AutoSize        =   -1  'True
         Caption         =   "Nº de lineas por Pag."
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   5400
         TabIndex        =   11
         Tag             =   "Document Type"
         Top             =   1500
         Width           =   1740
      End
      Begin VB.Label Label9 
         AutoSize        =   -1  'True
         Caption         =   "Moneda:"
         Height          =   195
         Left            =   480
         TabIndex        =   10
         Tag             =   "Document Type"
         Top             =   1140
         Visible         =   0   'False
         Width           =   630
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   2040
      TabIndex        =   48
      Top             =   6600
      Width           =   3735
      _ExtentX        =   6588
      _ExtentY        =   900
      Custom          =   $"FrmReq_sunat.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   360
      Top             =   4320
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "FrmReq_sunat"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim strSQL As String
Public codigo As String, descripcion As String
Dim i As Long, vCadena_Diario As String
Dim sFam As String
Dim ssRuc As String, SDESEMPRESA As String
Dim sRutaLogo As String

Private Sub chkPaginacion_Click()
    If Me.chkPaginacion Then
        Me.TxtFilas.Visible = True
        LblFilas.Visible = True
    Else
        Me.TxtFilas.Visible = False
        LblFilas.Visible = False
    End If
End Sub

Private Sub Form_Load()
Frame1.Visible = True
Frame2.Visible = False
txtAno = sAnoContableVigente
txtPeriodo = sPeriodoContableVigente
TxtDes_Periodo = DevuelveCampo("select nom_periodo from cn_periodos where periodo ='" & txtPeriodo & "'", cCONNECT)
txtPeriodoFinal = 12
TxtDes_PeriodoFinal = DevuelveCampo("select nom_periodo from cn_periodos where periodo ='" & txtPeriodoFinal & "'", cCONNECT)
Text2.Text = sAnoContableVigente
Text3.Text = sPeriodoContableVigente
Text1.Text = DevuelveCampo("select nom_periodo from cn_periodos where periodo ='" & txtPeriodo & "'", cCONNECT)

chkPaginacion.Visible = False
End Sub





Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Dim strSQL1 As String
    Dim xRs As ADODB.Recordset
    
    Select Case ActionName
''''''        Case "GENERAR"
''''''            If Me.OptDiario Or Me.OptDiarioAuxiliar Or Me.OptDiarioGeneral Then
''''''                Load frmSelecFamilias
''''''                frmSelecFamilias.carga_lista
''''''                frmSelecFamilias.Show vbModal
''''''                sFam = frmSelecFamilias.sFam
''''''                Unload frmSelecFamilias
''''''                If Trim(sFam) = "" Then Exit Sub
''''''                Call Reporte
''''''            ElseIf optBalanceComprob Then
''''''                Reporte_Bal_Comp
''''''                If chkGeneraArchivo Then GeneraArchivo
''''''
''''''            ElseIf Me.OptGanyPer Then
''''''                Reporte_GanyPer
''''''            ElseIf Me.OptGanyPerDet Then
''''''                Reporte_GanyPerDet
''''''            ElseIf Me.optLibroBancos Then
''''''                Reporte_LibroBanco
''''''            ElseIf Me.optcajabanco And Me.opttexto Then
''''''                GENERA_TXT
''''''            ElseIf Me.optcajabanco And Me.optexcel Then
''''''                GENERA_excel
''''''            ElseIf OptVentas Then
''''''                    strSQL1 = "exec CN_REQ_SUNAT_GENERA_Registro_Ventas '" & txtAno & "','T'"
''''''                    Set xRs = GetRecordset(cCONNECT, strSQL1)
''''''                    Open "c:\Ventas.txt" For Output As #1
''''''                    Do While Not xRs.EOF
''''''                        Plin xRs!Datos
''''''                        xRs.MoveNext
''''''                    Loop
''''''                    xRs.Close
''''''                    Set xRs = Nothing
''''''
''''''                    Close #1
''''''                    Call MsgBox("Proceso termino satisfactoriamente", vbInformation, "Generacion")
''''''            ElseIf optRegCompras Then
''''''                strSQL1 = "exec CN_REQ_SUNAT_GENERA_Registro_COMPRAS '" & txtAno & "','T'"
''''''                    Set xRs = GetRecordset(cCONNECT, strSQL1)
''''''                    Open "c:\COMPRAS.txt" For Output As #1
''''''                    Do While Not xRs.EOF
''''''                        Plin xRs!Datos
''''''                        xRs.MoveNext
''''''                    Loop
''''''                    xRs.Close
''''''                    Set xRs = Nothing
''''''
''''''                    Close #1
''''''                    Call MsgBox("Proceso termino satisfactoriamente", vbInformation, "Generacion")
''''''            Else
''''''                Call ReporteAdd
''''''            End If
                
    Case "GENERAR"
            If OptDiario Then
                     Load frmSelecFamilias
                    frmSelecFamilias.carga_lista
                    frmSelecFamilias.Show vbModal
                    sFam = frmSelecFamilias.sFam
                    Unload frmSelecFamilias
                    If Trim(sFam) = "" Then Exit Sub
                        
                    strSQL1 = "exec CN_REQ_SUNAT_GENERA_REPORTE_DIARIO '" & txtAno & "','" & sFam & "','T'"
                    Set xRs = GetRecordset(cCONNECT, strSQL1)
                    Open "c:\Diario.txt" For Output As #1
                    Do While Not xRs.EOF
                        Plin xRs!Datos
                        xRs.MoveNext
                    Loop
                    xRs.Close
                    Set xRs = Nothing
        
                    Close #1
                    Call MsgBox("Proceso termino satisfactoriamente", vbInformation, "Generacion")
            ElseIf OptDiario_Cierre Then
                    Load frmSelecFamilias
                    frmSelecFamilias.carga_lista
                    frmSelecFamilias.Show vbModal
                    sFam = frmSelecFamilias.sFam
                    Unload frmSelecFamilias
                    If Trim(sFam) = "" Then Exit Sub
                    
                    strSQL1 = "exec CN_REQ_SUNAT_GENERA_REPORTE_DIARIO_CIERRE '" & txtAno & "','" & sFam & "','T'"
                    Set xRs = GetRecordset(cCONNECT, strSQL1)
                    ''Open "c:\Diario_Cierre.txt" For Output As #1
                    Open "c:\Diario-Cierre.txt" For Output As #1
                    Do While Not xRs.EOF
                        Plin xRs!Datos
                        xRs.MoveNext
                    Loop
                    xRs.Close
                    Set xRs = Nothing
        
                    Close #1
                    Call MsgBox("Proceso termino satisfactoriamente", vbInformation, "Generacion")
            ElseIf OptMayorAuxiliar Then
                    strSQL1 = "exec CN_REQ_SUNAT_GENERA_REPORTE_MAYOR_AUXILIAR '" & txtAno & "','" & txtPeriodo & "','" & TxtCod_CtaINicial & "','" & TxtCod_CtaFinal & "','" & TxtCod_Moneda & "','T','" & TxtCod_CtaAnalitica & "','" & txtPeriodoFinal & "'"
                    Set xRs = GetRecordset(cCONNECT, strSQL1)
                    Open "c:\Mayor.txt" For Output As #1
                    Do While Not xRs.EOF
                        Plin xRs!Datos
                        xRs.MoveNext
                    Loop
                    xRs.Close
                    Set xRs = Nothing
        
                    Close #1
                    Call MsgBox("Proceso termino satisfactoriamente", vbInformation, "Generacion")
            
            ElseIf OptMayor_Cierre Then
                    strSQL1 = "exec CN_REQ_SUNAT_GENERA_REPORTE_MAYOR_AUXILIAR_CIERRE '" & txtAno & "','" & txtPeriodo & "','" & TxtCod_CtaINicial & "','" & TxtCod_CtaFinal & "','" & TxtCod_Moneda & "','T','" & TxtCod_CtaAnalitica & "','" & txtPeriodoFinal & "'"
                    Set xRs = GetRecordset(cCONNECT, strSQL1)
                    Open "c:\Mayor-Cierre.txt" For Output As #1
                    Do While Not xRs.EOF
                        Plin xRs!Datos
                        xRs.MoveNext
                    Loop
                    xRs.Close
                    Set xRs = Nothing
        
                    Close #1
                    Call MsgBox("Proceso termino satisfactoriamente", vbInformation, "Generacion")
            ElseIf OptVentas Then
                    strSQL1 = "exec CN_REQ_SUNAT_GENERA_Registro_Ventas '" & txtAno & "','T'"
                    Set xRs = GetRecordset(cCONNECT, strSQL1)
                    Open "c:\Ventas.txt" For Output As #1
                    Do While Not xRs.EOF
                        Plin xRs!Datos
                        xRs.MoveNext
                    Loop
                    xRs.Close
                    Set xRs = Nothing
        
                    Close #1
                    Call MsgBox("Proceso termino satisfactoriamente", vbInformation, "Generacion")
            ElseIf optRegCompras Then
                strSQL1 = "exec CN_REQ_SUNAT_GENERA_Registro_COMPRAS '" & txtAno & "','T'"
                    Set xRs = GetRecordset(cCONNECT, strSQL1)
                    Open "c:\COMPRAS.txt" For Output As #1
                    Do While Not xRs.EOF
                        Plin xRs!Datos
                        xRs.MoveNext
                    Loop
                    xRs.Close
                    Set xRs = Nothing
        
                    Close #1
                    Call MsgBox("Proceso termino satisfactoriamente", vbInformation, "Generacion")
            End If
                
        Case "IMPRIMIR"
            Dim TITULO As String
            Dim RS As New ADODB.Recordset

        
            If OptDiario.Value = True Then
                 TITULO = OptDiario.Caption
                    Load frmSelecFamilias
                    frmSelecFamilias.carga_lista
                    frmSelecFamilias.Show vbModal
                    sFam = frmSelecFamilias.sFam
                    Unload frmSelecFamilias
                    If Trim(sFam) = "" Then Exit Sub
                        
                 strSQL1 = "exec CN_REQ_SUNAT_GENERA_REPORTE_DIARIO '" & txtAno & "','" & sFam & "','X','" & txtPeriodo.Text & "'"
                 
            ElseIf OptDiario_Cierre.Value = True Then
                    TITULO = OptDiario_Cierre.Caption
                    Load frmSelecFamilias
                    frmSelecFamilias.carga_lista
                    frmSelecFamilias.Show vbModal
                    sFam = frmSelecFamilias.sFam
                    Unload frmSelecFamilias
                    If Trim(sFam) = "" Then Exit Sub
                        
                strSQL1 = "exec CN_REQ_SUNAT_GENERA_REPORTE_DIARIO_CIERRE '" & txtAno & "','" & sFam & "','X'"
                
            ElseIf OptMayorAuxiliar.Value = True Then
                TITULO = OptMayorAuxiliar.Caption
                ''''strSQL1 = "exec CN_REQ_SUNAT_GENERA_REPORTE_MAYOR_AUXILIAR '2010','','','','SOL','X',''"
                  strSQL1 = "exec CN_REQ_SUNAT_GENERA_REPORTE_MAYOR_AUXILIAR '" & txtAno & "','" & txtPeriodo & "','" & TxtCod_CtaINicial & "','" & TxtCod_CtaFinal & "','" & TxtCod_Moneda & "','X','" & TxtCod_CtaAnalitica & "','" & txtPeriodoFinal & "'"
            ElseIf OptMayor_Cierre.Value = True Then
                TITULO = OptMayor_Cierre.Caption
                ''''''strSQL1 = "exec CN_REQ_SUNAT_GENERA_REPORTE_MAYOR_AUXILIAR_CIERRE '2010','','','','SOL','X',''"
                strSQL1 = "exec CN_REQ_SUNAT_GENERA_REPORTE_MAYOR_AUXILIAR_CIERRE '" & txtAno & "','" & txtPeriodo & "','" & TxtCod_CtaINicial & "','" & TxtCod_CtaFinal & "','" & TxtCod_Moneda & "','X','" & TxtCod_CtaAnalitica & "','" & txtPeriodoFinal & "'"

            
            ElseIf OptVentas.Value = True Then
                TITULO = OptVentas.Caption
                strSQL1 = "exec CN_REQ_SUNAT_GENERA_Registro_Ventas '" & txtAno & "','X'"
            ElseIf optRegCompras.Value = True Then
                TITULO = optRegCompras.Caption
                strSQL1 = "exec CN_REQ_SUNAT_GENERA_Registro_COMPRAS '" & txtAno & "','X'"
            End If
                            
            Set RS = CargarRecordSetDesconectado(strSQL1, cCONNECT)
            Call Frm_Toolbar.Reporte(TITULO, RS)
                        
        Case "SALIR"
            Unload Me
    End Select

End Sub


Private Sub GENERA_excel()
Dim SRUC As String, sEmpresa As String, sAno As String
Dim oo As Object, RS As New ADODB.Recordset
Dim Ruta As String, sSQL As String
    
    sAno = Mid(Trim(Text1.Text), 1, 3) & Mid(Trim(Text2.Text), 3, 4)
    
    strSQL = "SELECT NUM_RUC FROM SEGURIDAD..SEG_EMPRESAS WHERE COD_EMPRESA='" & vemp & "'"
    SRUC = Trim(DevuelveCampo(strSQL, cCONNECT))
    
    strSQL = "SELECT DES_EMPRESA FROM SEGURIDAD..SEG_EMPRESAS WHERE COD_EMPRESA='" & vemp & "'"
    sEmpresa = Trim(DevuelveCampo(strSQL, cCONNECT))
    
    strSQL = "SELECT Ruta_Logo = ISNULL(Ruta_Logo, '') From SEGURIDAD..SEG_EMPRESAS WHERE Cod_Empresa = '" & vemp & "'"
    sRutaLogo = DevuelveCampo(strSQL, cCONNECT)
    
    Screen.MousePointer = vbHourglass
    
    sSQL = "CN_REPORTE_CAJA_Y_BANCOS '" & Trim(Text2.Text) & "','" & Trim(Text3.Text) & "','" & txtCod_Moneda2.Text & "'"
    
    If MsgBox("Desea imprimir usando Microsoft Excel?", vbYesNo + vbQuestion, "Libro") = vbYes Then
        Ruta = vRuta & "\RptLibro.XLT"
        Set oo = CreateObject("excel.application")
        oo.Workbooks.Open Ruta
        oo.Visible = True
        oo.DisplayAlerts = False
        oo.Run "Reporte", sSQL, cCONNECT, Trim(Text2.Text), Trim(Text3.Text), txtCod_Moneda2.Text, txtnum.Text, SRUC, sEmpresa, sAno & " MONEDA : " & txtCod_Moneda2.Text, sRutaLogo
    Else
        Ruta = vRuta & "\RptLibro.OTS"
        Set oo = CreateObject("ooBusiness.Calc")
        oo.OfficeTemplateSheet = Ruta
        oo.OfficeDocumentSheet = Replace(Ruta, ".OTS", Format(Now, "YYYYMMDDHHMMSSMM") & ".ods")
        oo.MacroLibraryName = "Library1"
        oo.MacroModuleName = "Module1"
        oo.MacroName = "Reporte"
        
        oo.Run sSQL, cCONNECT, Trim(Text2.Text), Trim(Text3.Text), txtCod_Moneda2.Text, txtnum.Text, SRUC, sEmpresa, sAno & " MONEDA : " & txtCod_Moneda2.Text, sRutaLogo
    End If
    Set oo = Nothing
    Screen.MousePointer = vbDefault
End Sub

Sub GENERA_TXT()
Dim vMsg As Variant
Dim oPrint As LibraryVB.clsPrintFile
Dim i As Integer, sAno As String, ccont As Integer
Dim ssuma1 As Double, ssuma2 As Double, ssuma3 As Double, ssuma4 As Double, ssuma5 As Double, ssuma6 As Double, ssuma7 As Double, ssuma8 As Double
Dim ssuma9 As Double, ssuma10 As Double, ssuma11 As Double, ssuma12 As Double, ssuma13 As Double, ssuma14 As Double, ssuma15 As Double, ssuma16 As Double
Dim sEmpresa As String, SRUC As String
Set oPrint = New clsPrintFile
ccont = 1
      strSQL = "SELECT NUM_RUC FROM SEGURIDAD..SEG_EMPRESAS WHERE COD_EMPRESA='" & vemp & "'"
      SRUC = Trim(DevuelveCampo(strSQL, cCONNECT))
      
      strSQL = "SELECT DES_EMPRESA FROM SEGURIDAD..SEG_EMPRESAS WHERE COD_EMPRESA='" & vemp & "'"
      sEmpresa = Trim(DevuelveCampo(strSQL, cCONNECT))
      
sAno = Mid(Trim(Text1.Text), 1, 3) & Mid(Trim(Text2.Text), 3, 4)

On Error GoTo errx
Dim mRs As ADODB.Recordset
Set mRs = GetRecordset(cCONNECT, "CN_REPORTE_CAJA_Y_BANCOS '" & Trim(Text2.Text) & "','" & Trim(Text3.Text) & "','" & txtCod_Moneda2.Text & "'")

If mRs.EOF Then
    Aviso "No se ha encontrado información", 2
    Exit Sub
End If

Close #1


'sruc = getRUC("001")
Open "c:\CajaBanco.txt" For Output As #1
    Plin Chr(15)
    Plin Space(11) & Chr(14) & sEmpresa
    Plin Space(11) & Chr(14) & "MES: " & Trim(sAno) & " MONEDA : " & txtCod_Moneda2.Text
    Plin Space(105) & Chr(14) & "LIBRO DE CAJA Y BANCOS"
    Plin Chr(15)
    Plin Space(11) & "R.U.C.  No.  " & SRUC & Space(220) & "Folio: " & ccont
    Plin Space(11) & "CT VARIOS HABER.      CTA.77H.      CTA.16H.     CTA.12H.    CAJ.BCO.DEB   BANCO    COMP   DD       GLOSA.               DOCUMENTO      BANCO.      .CAJ.BCO.HAB.     CTA.12D.    CTA40/1/6D.     CTA.42D.      CTA.63D.      CTA.67D.     VARIOS DEBE      CT  "
    Plin Space(11) & "----------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------"
Do While Not mRs.EOF

If i <= txtnum.Text Then
    
    ssuma1 = ssuma1 + mRs!IMP_VARIOS_HABER
    ssuma2 = ssuma2 + mRs!IMP_77_HABER
    ssuma3 = ssuma3 + mRs!IMP_16_HABER
    ssuma4 = ssuma4 + mRs!IMP_12_HABER
    ssuma5 = ssuma5 + mRs!IMP_10_DEBE
    ssuma6 = ssuma6 + mRs!IMP_10_HABER
    ssuma7 = ssuma7 + mRs!IMP_12_DEBE
    ssuma8 = ssuma8 + mRs!IMP_40_41_46_DEBE
    ssuma9 = ssuma9 + mRs!IMP_42_DEBE
    ssuma10 = ssuma10 + mRs!IMP_63_DEBE
    ssuma11 = ssuma11 + mRs!IMP_67_DEBE
    ssuma12 = ssuma12 + mRs!IMP_VARIOS_DEBE

    
    Plin Space(11) & FormateaLetrasConEspacios(mRs!CTA_VARIOS_HABER, 2) & " " _
    & FormateaNumeroConEspacios(mRs!IMP_VARIOS_HABER, 2, 13, False) _
    & " " & FormateaNumeroConEspacios(mRs!IMP_77_HABER, 2, 13, False) _
    & " " & FormateaNumeroConEspacios(mRs!IMP_16_HABER, 2, 13, False) _
    & " " & FormateaNumeroConEspacios(mRs!IMP_12_HABER, 2, 13, False) _
    & " " & FormateaNumeroConEspacios(mRs!IMP_10_DEBE, 2, 13, False) _
    & " " & FormateaLetrasConEspacios(mRs!NOM_BANCO_DEBE, 10) & "  " _
    & FormateaLetrasConEspacios(mRs!Num_Registro, 4) & "  " _
    & FormateaNumeroConEspacios(mRs!DIA, 0, 2, False) & "  " & FormateaLetrasConEspacios(Mid(mRs!Glosa, 1, 23), 23) _
    & "  " & FormateaLetrasConEspacios(mRs!NUM_DOCUM, 15) & " " & FormateaLetrasConEspacios(mRs!NOM_BANCO_HABER, 10) _
    & " " & FormateaNumeroConEspacios(mRs!IMP_10_HABER, 2, 13, False) & " " _
    & FormateaNumeroConEspacios(mRs!IMP_12_DEBE, 2, 13, False) & " " _
    & FormateaNumeroConEspacios(mRs!IMP_40_41_46_DEBE, 2, 13, False) & " " _
    & FormateaNumeroConEspacios(mRs!IMP_42_DEBE, 2, 13, False) & " " _
    & FormateaNumeroConEspacios(mRs!IMP_63_DEBE, 2, 13, False) _
    & " " & FormateaNumeroConEspacios(mRs!IMP_67_DEBE, 2, 13, False) _
    & " " & FormateaNumeroConEspacios(mRs!IMP_VARIOS_DEBE, 2, 13, False) & "        " & mRs!CTA_VARIOS_DEBE & ""
    i = i + 1

Else
'    Plin "-----------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------"
'    Plin FormateaNumeroConEspacios(ssuma1, 2, 20, False) & "  " & FormateaNumeroConEspacios(ssuma2, 2, 15, False) & "  " & FormateaNumeroConEspacios(ssuma3, 2, 15, False) & "  " & FormateaNumeroConEspacios(ssuma4, 2, 15, False) & "  " & FormateaNumeroConEspacios(ssuma5, 2, 15, False) & "            " & FormateaLetrasConEspacios("<--Van-->", 145) & "  " & FormateaNumeroConEspacios(ssuma6, 2, 15, False) & "  " & FormateaNumeroConEspacios(ssuma7, 2, 15, False) & "  " & FormateaNumeroConEspacios(ssuma8, 2, 15, False) & "  " _
'        & FormateaNumeroConEspacios(ssuma9, 2, 15, False) & "  " & FormateaNumeroConEspacios(ssuma10, 2, 15, False) & "  " & FormateaNumeroConEspacios(ssuma11, 2, 15, False) & "  " & FormateaNumeroConEspacios(ssuma12, 2, 15, False) & "        "
    Plin Space(11) & "----------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------"
    Plin Space(11) & FormateaNumeroConEspacios(ssuma1, 2, 16, True) _
    & " " & FormateaNumeroConEspacios(ssuma2, 2, 13, True) _
    & " " & FormateaNumeroConEspacios(ssuma3, 2, 13, True) _
    & " " & FormateaNumeroConEspacios(ssuma4, 2, 13, True) _
    & " " & FormateaNumeroConEspacios(ssuma5, 2, 13, True) _
    & "            " & FormateaLetrasConEspacios("<--Van-->", 62) _
    & " " & FormateaNumeroConEspacios(ssuma6, 2, 13, True) & " " _
    & FormateaNumeroConEspacios(ssuma7, 2, 13, True) & " " _
    & FormateaNumeroConEspacios(ssuma8, 2, 13, True) & " " _
    & FormateaNumeroConEspacios(ssuma9, 2, 13, True) & " " _
    & FormateaNumeroConEspacios(ssuma10, 2, 13, True) _
    & " " & FormateaNumeroConEspacios(ssuma11, 2, 13, True) _
    & " " & FormateaNumeroConEspacios(ssuma12, 2, 13, True) & ""
    ccont = ccont + 1
    Plin Chr(12)
    Plin Chr(14)
    Plin Space(11) & Chr(14) & sEmpresa
    Plin Space(11) & Chr(14) & "MES: " & Trim(sAno)
'    Plin space(11) & SEMPRESA
    Plin Space(105) & Chr(14) & "LIBRO DE CAJA Y BANCOS"
    'Plin "                                                                                                            " & "LIBRO  DE  CAJA  Y  BANCOS"
    Plin Chr(15)
    Plin Space(11) & "R.U.C.  No.  " & SRUC & Space(220) & "Folio: " & ccont
    Plin Space(11) & "CT VARIOS HABER.      CTA.77H.      CTA.16H.     CTA.12H.    CAJ.BCO.DEB   BANCO    COMP   DD       GLOSA.               DOCUMENTO      BANCO.      .CAJ.BCO.HAB.     CTA.12D.    CTA40/1/6D.     CTA.42D.      CTA.63D.      CTA.67D.     VARIOS DEBE      CT  "
    Plin Space(11) & "----------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------"
'    Plin FormateaNumeroConEspacios(ssuma1, 2, 20, False) & "  " & FormateaNumeroConEspacios(ssuma2, 2, 15, False) & "  " & FormateaNumeroConEspacios(ssuma3, 2, 15, False) & "  " & FormateaNumeroConEspacios(ssuma4, 2, 15, False) & "  " & FormateaNumeroConEspacios(ssuma5, 2, 15, False) & "            " & FormateaLetrasConEspacios("<--Vienen-->", 145) & "  " & FormateaNumeroConEspacios(ssuma6, 2, 15, False) & "  " & FormateaNumeroConEspacios(ssuma7, 2, 15, False) & "  " & FormateaNumeroConEspacios(ssuma8, 2, 15, False) & "  " _
'        & FormateaNumeroConEspacios(ssuma9, 2, 15, False) & "  " & FormateaNumeroConEspacios(ssuma10, 2, 15, False) & "  " & FormateaNumeroConEspacios(ssuma11, 2, 15, False) & "  " & FormateaNumeroConEspacios(ssuma12, 2, 15, False) & "        "
    Plin Space(11) & FormateaNumeroConEspacios(ssuma1, 2, 16, True) _
    & " " & FormateaNumeroConEspacios(ssuma2, 2, 13, True) _
    & " " & FormateaNumeroConEspacios(ssuma3, 2, 13, True) _
    & " " & FormateaNumeroConEspacios(ssuma4, 2, 13, True) _
    & " " & FormateaNumeroConEspacios(ssuma5, 2, 13, True) _
    & "            " & FormateaLetrasConEspacios("<--Vienen-->", 62) _
    & " " & FormateaNumeroConEspacios(ssuma6, 2, 13, True) & " " _
    & FormateaNumeroConEspacios(ssuma7, 2, 13, True) & " " _
    & FormateaNumeroConEspacios(ssuma8, 2, 13, True) & " " _
    & FormateaNumeroConEspacios(ssuma9, 2, 13, True) & " " _
    & FormateaNumeroConEspacios(ssuma10, 2, 13, True) _
    & " " & FormateaNumeroConEspacios(ssuma11, 2, 13, True) _
    & " " & FormateaNumeroConEspacios(ssuma12, 2, 13, True) & ""

    ssuma1 = ssuma1 + mRs!IMP_VARIOS_HABER
    ssuma2 = ssuma2 + mRs!IMP_77_HABER
    ssuma3 = ssuma3 + mRs!IMP_16_HABER
    ssuma4 = ssuma4 + mRs!IMP_12_HABER
    ssuma5 = ssuma5 + mRs!IMP_10_DEBE
    ssuma6 = ssuma6 + mRs!IMP_10_HABER
    ssuma7 = ssuma7 + mRs!IMP_12_DEBE
    ssuma8 = ssuma8 + mRs!IMP_40_41_46_DEBE
    ssuma9 = ssuma9 + mRs!IMP_42_DEBE
    ssuma10 = ssuma10 + mRs!IMP_63_DEBE
    ssuma11 = ssuma11 + mRs!IMP_67_DEBE
    ssuma12 = ssuma12 + mRs!IMP_VARIOS_DEBE
    
        Plin Space(11) & FormateaLetrasConEspacios(mRs!CTA_VARIOS_HABER, 2) & " " _
    & FormateaNumeroConEspacios(mRs!IMP_VARIOS_HABER, 2, 13, False) _
    & " " & FormateaNumeroConEspacios(mRs!IMP_77_HABER, 2, 13, False) _
    & " " & FormateaNumeroConEspacios(mRs!IMP_16_HABER, 2, 13, False) _
    & " " & FormateaNumeroConEspacios(mRs!IMP_12_HABER, 2, 13, False) _
    & " " & FormateaNumeroConEspacios(mRs!IMP_10_DEBE, 2, 13, False) _
    & " " & FormateaLetrasConEspacios(mRs!NOM_BANCO_DEBE, 10) & "  " _
    & FormateaLetrasConEspacios(mRs!Num_Registro, 4) & "  " _
    & FormateaNumeroConEspacios(mRs!DIA, 0, 2, False) & "  " & FormateaLetrasConEspacios(Mid(mRs!Glosa, 1, 23), 23) _
    & "  " & FormateaLetrasConEspacios(mRs!NUM_DOCUM, 15) & " " & FormateaLetrasConEspacios(mRs!NOM_BANCO_HABER, 10) _
    & " " & FormateaNumeroConEspacios(mRs!IMP_10_HABER, 2, 13, False) & " " _
    & FormateaNumeroConEspacios(mRs!IMP_12_DEBE, 2, 13, False) & " " _
    & FormateaNumeroConEspacios(mRs!IMP_40_41_46_DEBE, 2, 13, False) & " " _
    & FormateaNumeroConEspacios(mRs!IMP_42_DEBE, 2, 13, False) & " " _
    & FormateaNumeroConEspacios(mRs!IMP_63_DEBE, 2, 13, False) _
    & " " & FormateaNumeroConEspacios(mRs!IMP_67_DEBE, 2, 13, False) _
    & " " & FormateaNumeroConEspacios(mRs!IMP_VARIOS_DEBE, 2, 13, False) & "        " & mRs!CTA_VARIOS_DEBE & ""

'
'    Plin mRS!CTA_VARIOS_HABER & "  " & FormateaNumeroConEspacios(mRS!IMP_VARIOS_HABER, 2, 15, False) & "  " & FormateaNumeroConEspacios(mRS!IMP_77_HABER, 2, 15, False) & "  " & FormateaNumeroConEspacios(mRS!IMP_16_HABER, 2, 15, False) & "  " & FormateaNumeroConEspacios(mRS!IMP_12_HABER, 2, 15, False) & "  " & FormateaNumeroConEspacios(mRS!IMP_10_DEBE, 2, 15, False) & "      " & FormateaLetrasConEspacios(mRS!NOM_BANCO_DEBE, 10) & "  " & FormateaNumeroConEspacios(mRS!Num_Registro, 0, 6, False) & "  " & FormateaNumeroConEspacios(mRS!DIA, 0, 6, False) & "  " & FormateaLetrasConEspacios(Mid(mRS!Glosa, 1, 90), 90) & "  " & FormateaLetrasConEspacios(mRS!NUM_DOCUM, 20) & "  " & FormateaLetrasConEspacios(mRS!NOM_BANCO_HABER, 10) & "  " & FormateaNumeroConEspacios(mRS!IMP_10_HABER, 2, 15, False) & "  " & FormateaNumeroConEspacios(mRS!IMP_12_DEBE, 2, 15, False) & "  " & FormateaNumeroConEspacios(mRS!IMP_40_41_46_DEBE, 2, 15, False) & "  " _
'    & FormateaNumeroConEspacios(mRS!IMP_42_DEBE, 2, 15, False) & "  " & FormateaNumeroConEspacios(mRS!IMP_63_DEBE, 2, 15, False) & "  " & FormateaNumeroConEspacios(mRS!IMP_67_DEBE, 2, 15, False) & "  " & FormateaNumeroConEspacios(mRS!IMP_VARIOS_DEBE, 2, 15, False) & "        " & mRS!CTA_VARIOS_DEBE & ""
    i = 1
End If
      mRs.MoveNext
Loop

mRs.Close
Set mRs = Nothing
'
'Plin "-----------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------"
'Plin FormateaNumeroConEspacios(ssuma1, 2, 20, False) & "  " & FormateaNumeroConEspacios(ssuma2, 2, 15, False) & "  " & FormateaNumeroConEspacios(ssuma3, 2, 15, False) & "  " & FormateaNumeroConEspacios(ssuma4, 2, 15, False) & "  " & FormateaNumeroConEspacios(ssuma5, 2, 15, False) & "            " & FormateaLetrasConEspacios("<--Total General-->", 145) & "  " & FormateaNumeroConEspacios(ssuma6, 2, 15, False) & "  " & FormateaNumeroConEspacios(ssuma7, 2, 15, False) & "  " & FormateaNumeroConEspacios(ssuma8, 2, 15, False) & "  " _
'        & FormateaNumeroConEspacios(ssuma9, 2, 15, False) & "  " & FormateaNumeroConEspacios(ssuma10, 2, 15, False) & "  " & FormateaNumeroConEspacios(ssuma11, 2, 15, False) & "  " & FormateaNumeroConEspacios(ssuma12, 2, 15, False) & "        "
'Plin "-----------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------"
    
Plin Space(11) & "----------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------"
    Plin Space(11) & FormateaNumeroConEspacios(ssuma1, 2, 16, True) _
    & " " & FormateaNumeroConEspacios(ssuma2, 2, 13, True) _
    & " " & FormateaNumeroConEspacios(ssuma3, 2, 13, True) _
    & " " & FormateaNumeroConEspacios(ssuma4, 2, 13, True) _
    & " " & FormateaNumeroConEspacios(ssuma5, 2, 13, True) _
    & "            " & FormateaLetrasConEspacios("<--Total General-->", 62) _
    & " " & FormateaNumeroConEspacios(ssuma6, 2, 13, True) & " " _
    & FormateaNumeroConEspacios(ssuma7, 2, 13, True) & " " _
    & FormateaNumeroConEspacios(ssuma8, 2, 13, True) & " " _
    & FormateaNumeroConEspacios(ssuma9, 2, 13, True) & " " _
    & FormateaNumeroConEspacios(ssuma10, 2, 13, True) _
    & " " & FormateaNumeroConEspacios(ssuma11, 2, 13, True) _
    & " " & FormateaNumeroConEspacios(ssuma12, 2, 13, True) & ""
 Plin Space(11) & "----------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------"
 Plin ""
 ssuma13 = ssuma1 + ssuma2 + ssuma3 + ssuma4 + ssuma6
 ssuma14 = ssuma5 + ssuma7 + ssuma8 + ssuma9 + ssuma10 + ssuma11 + ssuma12
 Plin Space(100) & "TOTAL MOVIMIENTO" & Space(29) & "DEBE S/. " & ssuma13 & "    " & "HABER S/. " & ssuma14
 ccont = ccont + 1
 Plin Chr(12)
 Plin Chr(14)
    Plin Space(11) & Chr(14) & sEmpresa
    Plin Space(11) & Chr(14) & "MES: " & Trim(sAno)
'    Plin space(11) & SEMPRESA
    Plin Space(105) & Chr(14) & "LIBRO DE CAJA Y BANCOS"
    'Plin "                                                                                                            " & "LIBRO  DE  CAJA  Y  BANCOS"
    Plin Chr(15)
    Plin Space(11) & "R.U.C.  No.  " & SRUC & Space(220) & "Folio: " & ccont
    Plin Space(11) & "CT VARIOS HABER.      CTA.77H.      CTA.16H.     CTA.12H.    CAJ.BCO.DEB   BANCO    COMP   DD       GLOSA.               DOCUMENTO      BANCO.      .CAJ.BCO.HAB.     CTA.12D.    CTA40/1/6D.     CTA.42D.      CTA.63D.      CTA.67D.     VARIOS DEBE      CT  "
    Plin Space(11) & "----------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------"
    Plin ""
    Plin ""
    Plin ""
    Plin Space(100) & "TOTAL MOVIMIENTO" & Space(29) & "DEBE S/. " & ssuma13 & "    " & "HABER S/. " & ssuma14
     Plin ""
     Plin ""
     
On Error GoTo errx
Dim mRS1 As ADODB.Recordset
Set mRS1 = GetRecordset(cCONNECT, "CN_REPORTE_CAJA_Y_BANCOS_RESUMEN '" & Trim(Text2.Text) & "','" & Trim(Text3.Text) & "','" & txtCod_Moneda2.Text & "'")

If mRS1.EOF Then
    Exit Sub
End If

Do While Not mRS1.EOF

    
    Plin Space(100) & FormateaLetrasConEspacios(mRS1!Des_CtaCont, 50) & " " _
    & FormateaNumeroConEspacios(mRS1!Imp_Debe, 2, 15, True) & Space(9) & " " _
    & " " & FormateaNumeroConEspacios(mRS1!Imp_Haber, 2, 15, True)
    
    ssuma15 = ssuma15 + mRS1!Imp_Debe
    ssuma16 = ssuma16 + mRS1!Imp_Haber
      mRS1.MoveNext
Loop

mRS1.Close
Set mRS1 = Nothing

Plin Space(153) & "--------------" & Space(12) & "--------------"
Plin Space(151) & FormateaNumeroConEspacios(ssuma15, 2, 15, True) & Space(12) & FormateaNumeroConEspacios(ssuma16, 2, 15, True)
Plin Space(153) & "--------------" & Space(12) & "--------------"
Plin Chr(12)
Close #1
Shell "notepad.exe c:\CajaBanco.txt", vbMaximizedFocus
vMsg = MsgBox("Desea Imprimir ? ", vbYesNo)

If vMsg = vbYes Then
    oPrint.SendPrint "c:\CajaBanco.txt"
    Set oPrint = Nothing
End If

Call MsgBox(vbCrLf + "Proceso termino satisfactoriamente", vbInformation, "Generacion RTPS")
'Unload Me


Exit Sub
errx:
    'errores err.Number
    ErrorHandler err, "Generacion Interfases"
End Sub

Private Sub Reporte_Bal_Comp()
Dim oo As Object, RS As New ADODB.Recordset
Dim Ruta As String, sSQL As String
On Error GoTo errReporte
    
    Screen.MousePointer = VBRUN.MousePointerConstants.vbHourglass
    
    strSQL = "SELECT Ruta_Logo = ISNULL(Ruta_Logo, '') From SEGURIDAD..SEG_EMPRESAS WHERE Cod_Empresa = '" & vemp & "'"
    sRutaLogo = DevuelveCampo(strSQL, cCONNECT)
    sSQL = "CN_Muestra_Balance_ComprobacionPrincipal '" & txtAno & "','" & txtPeriodo & "','" & TxtCod_Moneda & "','" & txtNro_Digitos & "','" & vusu & "'"
    
    Set RS = CargarRecordSetDesconectado(sSQL, cCONNECT)
    
    Screen.MousePointer = VBRUN.MousePointerConstants.vbDefault
    
    If RS.BOF Or RS.EOF Then
        Screen.MousePointer = vbDefault
        MsgBox "No hay Registro q imprimir", vbInformation, "AVISO"
        Exit Sub
    End If
    
    If MsgBox("Desea imprimir utilizando Microsoft Excel?", vbYesNo + vbQuestion, _
    "Balance de Comprbacion Final") = vbYes Then
        Ruta = vRuta & "\RptBalanceComprobacionFinal.XLT"
        Set oo = CreateObject("excel.application")
        oo.Workbooks.Open Ruta
        oo.Visible = False
        oo.DisplayAlerts = False
        oo.Run "Reporte", RS, "BALANCE COMPROBACION " & Trim(txtAno.Text) & " / " & Trim(txtPeriodo.Text) & " - " & Trim(TxtNom_Moneda.Text), CDate("01/" & IIf(CInt(txtPeriodo) + 1 = 13, 1, CInt(txtPeriodo) + 1) & "/" & txtAno) - 1, sRutaLogo
        oo.Visible = True
    Else
        Ruta = vRuta & "\RptBalanceComprobacionFinal.OTS"
        Set oo = CreateObject("ooBusiness.Calc")
        oo.OfficeTemplateSheet = Ruta
        oo.OfficeDocumentSheet = Replace(Ruta, ".OTS", Format(Now, "YYYYMMDDHHMMSSMM") & ".ods")
        oo.MacroLibraryName = "Library1"
        oo.MacroModuleName = "Module1"
        oo.MacroName = "Reporte"
        oo.Run sSQL, "BALANCE COMPROBACION " & Trim(txtAno.Text) & " / " & Trim(txtPeriodo.Text) & " - " & Trim(TxtNom_Moneda.Text), CDate("01/" & IIf(CInt(txtPeriodo) + 1 = 13, 1, CInt(txtPeriodo) + 1) & "/" & txtAno) - 1, sRutaLogo, cCONNECT
        oo.Visible = True
    End If
    Set oo = Nothing
Exit Sub
errReporte:
    Screen.MousePointer = vbDefault
    MsgBox err.Description, vbCritical, "Print Voucher Finanzas"
End Sub


Public Function GetRecordset(ByVal Connect As String, ByVal SQL As String) As Object 'ADOR.Recordset
  On Error GoTo ehGetRecordset
  Dim objADORs As Object ' New ADODB.RecordSet '
  Dim objAdoCn As Object ' New ADODB.Connection '
  
 
  Set objADORs = CreateObject("ADODB.Recordset") 'New ADODB.RecordSet '
  Set objAdoCn = CreateObject("ADODB.Connection") ' New ADODB.Connection  '
  objAdoCn.CursorLocation = 3
  objAdoCn.Open Connect
  objAdoCn.CommandTimeout = 900
  objADORs.Open SQL, objAdoCn, 3, 4 ', 4  'adOpenStatic= 3 ,  adLockBatchOptimistic = 4  (orignal)  'cambio desde 24/07/2000 ' 1 adLockReadOnly , ' 4 adCmdStoredProc
  Set GetRecordset = objADORs
  Set GetRecordset.ActiveConnection = objAdoCn
  Set objADORs.ActiveConnection = Nothing
  objAdoCn.Close
  Set objAdoCn = Nothing
 
Exit Function
ehGetRecordset:
  err.Raise err.Number, err.Source, err.Description
  MsgBox err.Description
End Function

Sub GeneraArchivo()

On Error GoTo errReporte
Dim mRs As ADODB.Recordset

Screen.MousePointer = vbHourglass
Dim sSQL As String
sSQL = "CN_Muestra_Balance_ComprobacionPrincipal '" & txtAno & "','" & txtPeriodo & "','" & TxtCod_Moneda & "','" & txtNro_Digitos & "','" & vusu & "'"

Set mRs = GetRecordset(cCONNECT, sSQL)

If mRs.EOF Then
    Aviso "No se ha encontrado información", 2
    Exit Sub
End If

Close #1

Dim SRUC As String
SRUC = "20418108151"
Open "c:\0662" + SRUC + txtAno.Text + ".txt" For Output As #1

Do While Not mRs.EOF
    Plin mRs!Datos
    mRs.MoveNext
Loop
mRs.Close
Set mRs = Nothing

Close #1
Call MsgBox("Proceso termino satisfactoriamente, se genero el arhivo en " + "c:\0660" + SRUC + txtAno.Text + ".txt", vbInformation, "Generacion Archivo")

Screen.MousePointer = vbDefault
Exit Sub
errReporte:
    Screen.MousePointer = vbDefault
    MsgBox err.Description, vbCritical, "Print Generacion Archivo"
End Sub



Private Sub OptAnalitico_Click()
Label1.Visible = True
TxtCod_Moneda.Visible = True
TxtNom_Moneda.Visible = True
Label9.Visible = True
Frame1.Visible = True
Frame2.Visible = False
FraOpciones.Visible = True
FraCtas.Visible = True
LblFilas.Visible = False
TxtFilas.Visible = False
OptRango.Value = True
OptCuenta.Enabled = False
TxtFolio.Visible = False
LblFolio.Visible = False
fraPeriodoFinal.Visible = False
lbNro_Digitos.Visible = False
txtNro_Digitos.Visible = False
chkAnterirores.Visible = False

chkPaginacion.Visible = False
chkGeneraArchivo.Visible = False
End Sub

Private Sub optBalanceComprob_Click()
Frame1.Visible = True
Label1.Visible = True
TxtCod_Moneda.Visible = True
TxtNom_Moneda.Visible = True
Label9.Visible = True
Frame2.Visible = False
FraOpciones.Visible = False
FraCtas.Visible = False
LblFilas.Visible = False
TxtFilas.Visible = False
TxtFolio.Visible = False
LblFolio.Visible = False
fraPeriodoFinal.Visible = False
lbNro_Digitos.Visible = True
txtNro_Digitos.Visible = True
chkAnterirores.Visible = False
chkGeneraArchivo.Visible = True
chkPaginacion.Visible = False

End Sub

Private Sub optBalanceGeneral_Click()
Frame1.Visible = True
Frame2.Visible = False
FraOpciones.Visible = False
FraCtas.Visible = False
LblFilas.Visible = False
TxtFilas.Visible = False
TxtFolio.Visible = False
LblFolio.Visible = False
fraPeriodoFinal.Visible = False
lbNro_Digitos.Visible = True
txtNro_Digitos.Visible = True
chkAnterirores.Visible = False
chkGeneraArchivo.Visible = False
chkPaginacion.Visible = False
chkGeneraArchivo.Visible = False

TxtCod_Moneda.Visible = True
TxtNom_Moneda.Visible = True
Label9.Visible = True
Label1.Visible = True
End Sub

Private Sub optcajabanco_Click()
Frame1.Visible = False
Frame2.Visible = True
Label1.Visible = True
TxtCod_Moneda.Visible = True
TxtNom_Moneda.Visible = True
Label9.Visible = True
End Sub

Private Sub OptCuenta_Click()
FraAnalitica.Visible = True
FraCtas.Visible = False
End Sub

Private Sub optDiario_Click()
Frame1.Visible = True
Frame2.Visible = False
FraOpciones.Visible = False
FraCtas.Visible = False
LblFilas.Visible = False
TxtFilas.Visible = False
TxtFolio.Visible = False
LblFolio.Visible = False
fraPeriodoFinal.Visible = False
lbNro_Digitos.Visible = False
txtNro_Digitos.Visible = False
chkAnterirores.Visible = False
chkGeneraArchivo.Visible = False
chkPaginacion.Visible = False

TxtCod_Moneda.Visible = True
TxtNom_Moneda.Visible = True
Label9.Visible = True
Label1.Visible = True
End Sub

Private Sub OptDiarioAuxiliar_Click()
Frame1.Visible = True
Frame2.Visible = False
FraOpciones.Visible = False
FraCtas.Visible = False
LblFilas.Visible = False
TxtFilas.Visible = False
TxtFolio.Visible = False
LblFolio.Visible = False
fraPeriodoFinal.Visible = False
lbNro_Digitos.Visible = False
txtNro_Digitos.Visible = False
chkAnterirores.Visible = False
chkGeneraArchivo.Visible = False
chkPaginacion.Visible = False

TxtCod_Moneda.Visible = True
TxtNom_Moneda.Visible = True
Label9.Visible = True
Label1.Visible = True
End Sub

Private Sub OptDiarioGeneral_Click()
Frame1.Visible = True
Frame2.Visible = False
FraOpciones.Visible = False
FraCtas.Visible = False
LblFilas.Visible = True
TxtFilas.Visible = True
TxtFolio.Visible = True
LblFolio.Visible = True
fraPeriodoFinal.Visible = False
lbNro_Digitos.Visible = True
txtNro_Digitos.Visible = True
txtNro_Digitos.Text = DevuelveCampo("SELECT MAX(LEN(COD_CTACONT)) FROM dbo.CN_PlanContable  WHERE ANO = '" & Text2 & "'", cCONNECT)
chkAnterirores.Visible = False
chkGeneraArchivo.Visible = False
chkPaginacion.Visible = False

TxtCod_Moneda.Visible = True
TxtNom_Moneda.Visible = True
Label9.Visible = True
Label1.Visible = True
End Sub

Private Sub Option1_Click()
FraAnalitica.Visible = False
FraCtas.Visible = False
End Sub

Private Sub OptGanyPer_Click()
Frame1.Visible = True
Frame2.Visible = False
fraPeriodoFinal.Visible = False
FraOpciones.Visible = False
FraCtas.Visible = False
LblFilas.Visible = False
TxtFilas.Visible = False
OptCuenta.Enabled = False
TxtFolio.Visible = False
LblFolio.Visible = False
fraPeriodoFinal.Visible = False
lbNro_Digitos.Visible = False
txtNro_Digitos.Visible = False
chkAnterirores.Visible = True
chkGeneraArchivo.Visible = False
chkPaginacion.Visible = False

TxtCod_Moneda.Visible = True
TxtNom_Moneda.Visible = True
Label9.Visible = True
Label1.Visible = True
End Sub

Private Sub OptGanyPerDet_Click()
FraOpciones.Visible = False
FraCtas.Visible = False
LblFilas.Visible = False
TxtFilas.Visible = False
OptCuenta.Enabled = False
TxtFolio.Visible = False
LblFolio.Visible = False
Frame1.Visible = True
Frame2.Visible = False
fraPeriodoFinal.Visible = True
chkAnterirores.Visible = False
chkGeneraArchivo.Visible = False
Label1.Visible = True
TxtCod_Moneda.Visible = True
TxtNom_Moneda.Visible = True
Label9.Visible = True
lbNro_Digitos.Visible = False
txtNro_Digitos.Visible = False
chkPaginacion.Visible = False
End Sub

Private Sub optLibroBancos_Click()
Frame2.Visible = False
FraOpciones.Visible = False
FraCtas.Visible = False
LblFilas.Visible = False
TxtFilas.Visible = False
TxtFolio.Visible = False
LblFolio.Visible = False
fraPeriodoFinal.Visible = False
lbNro_Digitos.Visible = False
txtNro_Digitos.Visible = False
chkAnterirores.Visible = False
'FraCtas.Visible = True
Me.FraAnalitica.Visible = True
Label1.Visible = True
chkPaginacion.Visible = False
TxtCod_Moneda.Visible = False
TxtNom_Moneda.Visible = False
Label1.Visible = False
chkGeneraArchivo.Visible = False
End Sub

Private Sub OptMayor_Cierre_Click()
Frame1.Visible = True
Frame2.Visible = False
FraOpciones.Visible = True
FraCtas.Visible = True
LblFilas.Visible = False
TxtFilas.Visible = False
OptCuenta.Enabled = True
TxtFolio.Visible = False
LblFolio.Visible = False
fraPeriodoFinal.Visible = True
lbNro_Digitos.Visible = False
txtNro_Digitos.Visible = False
chkAnterirores.Visible = False
chkPaginacion.Visible = True
chkGeneraArchivo.Visible = False
Label1.Visible = True
TxtCod_Moneda.Visible = True
TxtNom_Moneda.Visible = True
Label9.Visible = True
Label1.Visible = True
End Sub

Private Sub OptMayorAuxiliar_Click()
Frame1.Visible = True
Frame2.Visible = False
FraOpciones.Visible = True
FraCtas.Visible = True
LblFilas.Visible = False
TxtFilas.Visible = False
OptCuenta.Enabled = True
TxtFolio.Visible = False
LblFolio.Visible = False
fraPeriodoFinal.Visible = True
lbNro_Digitos.Visible = False
txtNro_Digitos.Visible = False
chkAnterirores.Visible = False
chkPaginacion.Visible = True
chkGeneraArchivo.Visible = False
Label1.Visible = True
TxtCod_Moneda.Visible = True
TxtNom_Moneda.Visible = True
Label9.Visible = True
Label1.Visible = True
End Sub

Private Sub OptMayorGeneral_Click()

TxtCod_Moneda.Visible = True
TxtNom_Moneda.Visible = True
Label9.Visible = True
Frame1.Visible = True
Frame2.Visible = False
FraOpciones.Visible = True
FraCtas.Visible = True
LblFilas.Visible = False
TxtFilas.Visible = False
OptRango.Value = True
OptCuenta.Enabled = False
TxtFolio.Visible = True
LblFolio.Visible = True
fraPeriodoFinal.Visible = False
lbNro_Digitos.Visible = False
txtNro_Digitos.Visible = False
chkAnterirores.Visible = False
Label1.Visible = True
chkPaginacion.Visible = False
chkGeneraArchivo.Visible = False
End Sub

Private Sub OptRango_Click()
FraAnalitica.Visible = False
FraCtas.Visible = True
End Sub

Private Sub Text2_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    SendKeys "{TAB}"
Else
    Call SoloNumeros(txtAno, KeyAscii, False)
End If
End Sub

Private Sub Text3_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    Call Busca_Periodo2
End If
End Sub

Sub Busca_Periodo2()
Dim oTipo As New frmBusqGeneral
    Dim RS As New ADODB.Recordset
    Set oTipo.oParent = Me
    oTipo.sQuery = "CN_MUESTRA_PERIODOS_TRABAJO '" & Text2.Text & "','" & Text3.Text & "'"
    oTipo.CARGAR_DATOS
    oTipo.Show 1
    If codigo <> "" Then
        Text3.Text = codigo
        Text1.Text = descripcion
        FunctButt1.SetFocus
    End If
    Set oTipo = Nothing
    Set RS = Nothing
End Sub

Private Sub txtAno_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    SendKeys "{TAB}"
Else
    Call SoloNumeros(txtAno, KeyAscii, False)
End If
End Sub

Private Sub TxtCod_CtaAnalitica_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    If Len(TxtCod_CtaAnalitica) < 2 Then
        MsgBox "Debe ingresar dos caracteres como mínimo", vbCritical
        Exit Sub
    End If
    Call Busca_Cuenta(1, TxtCod_CtaAnalitica, TxtDes_CtaAnalitica)
End If
End Sub

Private Sub TxtCod_CtaFinal_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    Call Busca_CuentaPrincipal(1, TxtCod_CtaFinal, TxtDes_CtaFinal)
    FunctButt1.SetFocus
End If
End Sub

Private Sub TxtCod_CtaINicial_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    Call Busca_CuentaPrincipal(1, TxtCod_CtaINicial, Me.TxtDes_CtaInicial)
    TxtCod_CtaFinal.SetFocus
End If
End Sub

'Private Sub GridEX1_BeforeColEdit(ByVal ColIndex As Integer, ByVal Cancel As GridEX20.JSRetBoolean)
'If ColIndex = GridEX1.Columns("Sel.").Index Then
'    Cancel = False
'Else
'    Cancel = True
'End If
'End Sub

Private Sub TxtCod_Moneda_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    Call MUESTRA_MONEDAS(1)
End If
End Sub

Private Sub TxtCod_Moneda2_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    Call MUESTRA_MONEDAS2(1)
End If
End Sub


Private Sub TxtDes_CtaAnalitica_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    Call Busca_Cuenta(2, TxtCod_CtaAnalitica, TxtDes_CtaAnalitica)
End If
End Sub

Private Sub TxtDes_CtaFinal_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    Call Busca_CuentaPrincipal(2, TxtCod_CtaFinal, TxtDes_CtaFinal)
    FunctButt1.SetFocus
End If
End Sub

Private Sub TxtDes_CtaInicial_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    Call Busca_CuentaPrincipal(2, TxtCod_CtaINicial, Me.TxtDes_CtaInicial)
    TxtCod_CtaFinal.SetFocus
End If
End Sub


Private Sub TxtFilas_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    SendKeys "{TAB}"
Else
    Call SoloNumeros(TxtFilas, KeyAscii, False)
End If
End Sub

Private Sub TxtFolio_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    SendKeys "{TAB}"
Else
    Call SoloNumeros(TxtFolio, KeyAscii, False)
End If
End Sub

Private Sub txtNom_Moneda_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    Call MUESTRA_MONEDAS(2)
End If
End Sub

Private Sub txtNom_Moneda2_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    Call MUESTRA_MONEDAS2(2)
End If
End Sub

Private Sub txtPeriodo_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    Call Busca_Periodo
End If
End Sub

Sub Busca_Periodo()
Dim oTipo As New frmBusqGeneral
    Dim RS As New ADODB.Recordset
    Set oTipo.oParent = Me
    oTipo.sQuery = "CN_MUESTRA_PERIODOS_TRABAJO '" & txtAno.Text & "','" & txtPeriodo.Text & "'"
    oTipo.CARGAR_DATOS
    oTipo.Show 1
    If codigo <> "" Then
        txtPeriodo.Text = codigo
        TxtDes_Periodo.Text = descripcion
        FunctButt1.SetFocus
    End If
    Set oTipo = Nothing
    Set RS = Nothing
End Sub

Sub Reporte()
On Error GoTo err:
Dim oo As Object
Dim iResp As Integer, Ruta As String
    
    strSQL = "SELECT NUM_RUC FROM SEGURIDAD..SEG_EMPRESAS WHERE COD_EMPRESA='" & vemp & "'"
    ssRuc = Trim(DevuelveCampo(strSQL, cCONNECT))
    
    strSQL = "SELECT des_comp_emp FROM SEGURIDAD..SEG_EMPRESAS WHERE COD_EMPRESA='" & vemp & "'"
    SDESEMPRESA = Trim(DevuelveCampo(strSQL, cCONNECT))
    
    strSQL = "SELECT Ruta_Logo = ISNULL(Ruta_Logo, '') From SEGURIDAD..SEG_EMPRESAS WHERE Cod_Empresa = '" & vemp & "'"
    sRutaLogo = DevuelveCampo(strSQL, cCONNECT)
    
    iResp = MsgBox("¿Desea imprimir usando Microsoft Excel?", vbQuestion + vbYesNo, "Impresión")
    If iResp = vbYes Then
        Set oo = CreateObject("excel.application")
    Else
        Set oo = CreateObject("ooBusiness.Calc")
    End If
    
If OptDiario Then
    strSQL = "CN_REQ_SUNAT_GENERA_REPORTE_DIARIO '" & txtAno & "','" & sFam & "'"
    
''''''''''    If iResp = vbYes Then
''''''''''        oo.Workbooks.Open vRuta & "\RptDiario.xlt"
''''''''''        oo.Visible = True
''''''''''        oo.DisplayAlerts = False
''''''''''        oo.Run "Reporte", txtAno, Me.txtPeriodo.Text & "-" & TxtDes_Periodo.Text, sFam, Trim(TxtCod_Moneda.Text) & "-" & Trim(TxtNom_Moneda.Text), strSQL, cCONNECT, sRutaLogo
''''''''''    Else
''''''''''        Ruta = vRuta & "\RptDiario.OTS"
''''''''''        oo.OfficeTemplateSheet = Ruta
''''''''''        oo.OfficeDocumentSheet = Replace(Ruta, ".OTS", Format(Now, "YYYYMMDDHHMMSSMM") & ".ods")
''''''''''        oo.MacroLibraryName = "Library1"
''''''''''        oo.MacroModuleName = "Module1"
''''''''''        oo.MacroName = "Reporte"
''''''''''        oo.Run txtAno, Me.txtPeriodo.Text & "-" & TxtDes_Periodo.Text, sFam, Trim(TxtCod_Moneda.Text) & "-" & Trim(TxtNom_Moneda.Text), strSQL, cCONNECT, sRutaLogo
''''''''''    End If
        
        Dim xRs As ADODB.Recordset
        
        
        Set xRs = GetRecordset(cCONNECT, strSQL)
            Open "c:\Diario.txt" For Output As #1
                Do While Not xRs.EOF
                    Plin xRs!Datos
                    xRs.MoveNext
                Loop
                xRs.Close
                Set xRs = Nothing
    
            Close #1
    Call MsgBox("Proceso termino satisfactoriamente", vbInformation, "Generacion")
        
        
ElseIf OptDiarioAuxiliar Then
    strSQL = "CN_GENERA_REPORTE_DIARIO_AUXILIAR '" & txtAno & "','" & txtPeriodo & "','" & sFam & "','" & TxtCod_Moneda.Text & "','" & txtPeriodoFinal.Text & "'"
    If iResp = vbYes Then
        oo.Workbooks.Open vRuta & "\RptDiario_Auxiliar.xlt"
        oo.Visible = True
        oo.DisplayAlerts = False
        oo.Run "Reporte", txtAno, Me.txtPeriodo.Text & "-" & TxtDes_Periodo.Text, sFam, Trim(TxtCod_Moneda.Text) & "-" & Trim(TxtNom_Moneda.Text), strSQL, cCONNECT, sRutaLogo
    Else
        Ruta = vRuta & "\RptDiario_Auxiliar.OTS"
        oo.OfficeTemplateSheet = Ruta
        oo.OfficeDocumentSheet = Replace(Ruta, ".OTS", Format(Now, "YYYYMMDDHHMMSSMM") & ".ods")
        oo.MacroLibraryName = "Library1"
        oo.MacroModuleName = "Module1"
        oo.MacroName = "Reporte"
        oo.Run txtAno, Me.txtPeriodo.Text & "-" & TxtDes_Periodo.Text, sFam, Trim(TxtCod_Moneda.Text) & "-" & Trim(TxtNom_Moneda.Text), strSQL, cCONNECT, sRutaLogo
    End If
ElseIf OptDiarioGeneral Then
    strSQL = "CN_GENERA_REPORTE_DIARIO_GENERAL '" & txtAno & "','" & txtPeriodo & "','" & sFam & "','" & TxtCod_Moneda.Text & "','" & txtNro_Digitos.Text & "'"
    If iResp = vbYes Then
        oo.Workbooks.Open vRuta & "\RptDiarioGeneral.XLT"
        oo.Visible = True
        oo.DisplayAlerts = False
        oo.Run "Reporte", txtAno, Me.txtPeriodo.Text & "-" & TxtDes_Periodo.Text, sFam, Trim(TxtCod_Moneda.Text) & "-" & Trim(TxtNom_Moneda.Text), strSQL, cCONNECT, TxtFilas.Text, Val(TxtFolio.Text), ssRuc, SDESEMPRESA, sRutaLogo
    Else
        Ruta = vRuta & "\RptDiarioGeneral.OTS"
        oo.OfficeTemplateSheet = Ruta
        oo.OfficeDocumentSheet = Replace(Ruta, ".OTS", Format(Now, "YYYYMMDDHHMMSSMM") & ".ods")
        oo.MacroLibraryName = "Library1"
        oo.MacroModuleName = "Module1"
        oo.MacroName = "Reporte"
        oo.Run txtAno, Me.txtPeriodo.Text & "-" & TxtDes_Periodo.Text, sFam, Trim(TxtCod_Moneda.Text) & "-" & Trim(TxtNom_Moneda.Text), strSQL, cCONNECT, TxtFilas.Text, Val(TxtFolio.Text), ssRuc, SDESEMPRESA, sRutaLogo
    End If
End If

Set oo = Nothing
Exit Sub
err:
    MsgBox err.Description, vbCritical
End Sub

Sub MUESTRA_MONEDAS(Tipo As Integer)
Dim strSQL As String
        
Dim oTipo As New frmBusqGeneral
Dim RS As New ADODB.Recordset
Set oTipo.oParent = Me

If Tipo = 2 Then
    oTipo.sQuery = "SELECT cod_moneda as Código, NOM_MONEDA as Descripción FROM TG_MONEDA  WHERE FLG_TIPMONDOC IN ('1','2') AND NOM_MONEDA LIKE '" & Trim(TxtNom_Moneda.Text) & "%'"
Else
    oTipo.sQuery = "SELECT cod_moneda as Código, NOM_MONEDA as Descripción FROM TG_MONEDA  WHERE FLG_TIPMONDOC IN ('1','2') AND COD_MONEDA LIKE '" & Trim(TxtCod_Moneda.Text) & "%'"
End If
oTipo.CARGAR_DATOS
oTipo.Show 1
If codigo <> "" Then
    TxtCod_Moneda.Text = Trim(codigo)
    TxtNom_Moneda.Text = Trim(descripcion)
    FunctButt1.SetFocus
End If
codigo = "": descripcion = ""
Set oTipo = Nothing
Set RS = Nothing
End Sub

Sub MUESTRA_MONEDAS2(Tipo As Integer)
Dim strSQL As String
        
Dim oTipo As New frmBusqGeneral
Dim RS As New ADODB.Recordset
Set oTipo.oParent = Me

If Tipo = 2 Then
    oTipo.sQuery = "SELECT cod_moneda as Código, NOM_MONEDA as Descripción FROM TG_MONEDA  WHERE FLG_TIPMONDOC IN ('1','2') AND NOM_MONEDA LIKE '" & Trim(TxtNom_Moneda2.Text) & "%'"
Else
    oTipo.sQuery = "SELECT cod_moneda as Código, NOM_MONEDA as Descripción FROM TG_MONEDA  WHERE FLG_TIPMONDOC IN ('1','2') AND COD_MONEDA LIKE '" & Trim(txtCod_Moneda2.Text) & "%'"
End If
oTipo.CARGAR_DATOS
oTipo.Show 1
If codigo <> "" Then
    txtCod_Moneda2.Text = Trim(codigo)
    TxtNom_Moneda2.Text = Trim(descripcion)
    FunctButt1.SetFocus
End If
codigo = "": descripcion = ""
Set oTipo = Nothing
Set RS = Nothing
End Sub


Sub Busca_CuentaPrincipal(Tipo As Integer, objCodigo As Object, objDescripcion As Object)
Dim strSQL As String
        
Dim oTipo As New frmBusqGeneral
Dim RS As New ADODB.Recordset
Set oTipo.oParent = Me

If Tipo = 1 Then
    oTipo.sQuery = "select cod_ctacont as Codigo, rtrim(des_ctacont) as Descripcion from cn_plancontable where ano ='" & Trim(txtAno) & "' and tip_orden ='G' and nivel =1 and cod_ctacont like '%" & objCodigo & "%'"
Else
    oTipo.sQuery = "select cod_ctacont as Codigo, rtrim(des_ctacont) as Descripcion from cn_plancontable where ano ='" & Trim(txtAno) & "' and tip_orden ='G' and nivel =1 and cod_ctacont like '%" & objDescripcion & "%'"
End If
oTipo.CARGAR_DATOS
oTipo.Show 1
If codigo <> "" Then
    objCodigo.Text = Trim(codigo)
    objDescripcion.Text = Trim(descripcion)
    
End If
codigo = "": descripcion = ""
Set oTipo = Nothing
Set RS = Nothing
End Sub

Sub ReporteAdd()
Dim vOpcion As String
On Error GoTo err:
Dim oo As Object, sSQL1 As String, sSQL2 As String
Dim RS As ADODB.Recordset, iResp As Integer, Ruta As String

iResp = MsgBox("Desea imprimir usando Microsoft Excel?", vbYesNo + vbQuestion, "Impresion")

If iResp = vbYes Then
    Set oo = CreateObject("excel.application")
Else
    Set oo = CreateObject("ooBusiness.Calc")
End If

strSQL = "SELECT Ruta_Logo = ISNULL(Ruta_Logo, '') From SEGURIDAD..SEG_EMPRESAS WHERE Cod_Empresa = '" & vemp & "'"
sRutaLogo = DevuelveCampo(strSQL, cCONNECT)

If OptRango Then
    vOpcion = "1"
ElseIf OptCuenta Then
    vOpcion = "2"
End If

If OptMayorAuxiliar Then

''''strSQL = "CN_GENERA_REPORTE_MAYOR_AUXILIAR '" & txtAno & "','" & txtPeriodo & "','" & Trim(TxtCod_CtaINicial.Text) & "','" & Trim(TxtCod_CtaFinal.Text) & "','" & TxtCod_Moneda.Text & "','" & vOpcion & "','" & TxtCod_CtaAnalitica & "','" & txtPeriodoFinal.Text & "'"
    strSQL = "CN_REQ_SUNAT_GENERA_REPORTE_MAYOR_AUXILIAR '" & txtAno & "','" & txtPeriodo & "','" & Trim(TxtCod_CtaINicial.Text) & "','" & Trim(TxtCod_CtaFinal.Text) & "','" & TxtCod_Moneda.Text & "','" & vOpcion & "','" & TxtCod_CtaAnalitica & "','" & txtPeriodoFinal.Text & "'"
    
''''''*******************************************
'''''    If iResp = vbYes Then
'''''        oo.Workbooks.Open vRuta & "\RptMayorAuxiliar.xlt"
'''''        oo.Visible = True
'''''        oo.Run "Reporte", txtAno, Me.txtPeriodo.Text & "-" & TxtDes_Periodo.Text, Trim(TxtCod_Moneda.Text) & "-" & Trim(TxtNom_Moneda.Text), Trim(TxtCod_CtaINicial) & "-" & Trim(TxtDes_CtaInicial), Trim(TxtCod_CtaFinal) & "-" & Trim(TxtDes_CtaFinal), strSQL, cCONNECT, Val(TxtFolio.Text), IIf(Me.chkPaginacion, 1, 0), Me.TxtFilas, sRutaLogo
'''''    Else
'''''        Ruta = vRuta & "\RptMayorAuxiliar.OTS"
'''''        oo.OfficeTemplateSheet = Ruta
'''''        oo.OfficeDocumentSheet = Replace(Ruta, ".OTS", Format(Now, "YYYYMMDDHHMMSSMM") & ".ods")
'''''        oo.MacroLibraryName = "Library1"
'''''        oo.MacroModuleName = "Module1"
'''''        oo.MacroName = "Reporte"
'''''        oo.Run txtAno, Me.txtPeriodo.Text & "-" & TxtDes_Periodo.Text, Trim(TxtCod_Moneda.Text) & "-" & Trim(TxtNom_Moneda.Text), Trim(TxtCod_CtaINicial) & "-" & Trim(TxtDes_CtaInicial), Trim(TxtCod_CtaFinal) & "-" & Trim(TxtDes_CtaFinal), strSQL, cCONNECT, Val(TxtFolio.Text), IIf(Me.chkPaginacion, 1, 0), Me.TxtFilas, sRutaLogo
'''''    End If
'''''    Set oo = Nothing
'''''********************************************

        Dim xRs As ADODB.Recordset
        
        
        Set xRs = GetRecordset(cCONNECT, strSQL)
            Open "c:\Mayor.txt" For Output As #1
                Do While Not xRs.EOF
                    Plin xRs!Datos
                    xRs.MoveNext
                Loop
                xRs.Close
                Set xRs = Nothing
    
            Close #1
        Call MsgBox("Proceso termino satisfactoriamente", vbInformation, "Generacion")

ElseIf OptMayorGeneral Then
    strSQL = "CN_GENERA_REPORTE_MAYOR_GENERAL '" & txtAno & "','" & txtPeriodo & "','" & Trim(TxtCod_CtaINicial.Text) & "','" & Trim(TxtCod_CtaFinal.Text) & "','" & TxtCod_Moneda.Text & "'"
    If iResp = vbYes Then
        oo.Workbooks.Open vRuta & "\RptMayorGeneral.xlt"
        oo.Visible = True
        oo.Run "Reporte", txtAno, Me.txtPeriodo.Text & "-" & TxtDes_Periodo.Text, Trim(TxtCod_Moneda.Text) & "-" & Trim(TxtNom_Moneda.Text), Trim(TxtCod_CtaINicial) & "-" & Trim(TxtDes_CtaInicial), Trim(TxtCod_CtaFinal) & "-" & Trim(TxtDes_CtaFinal), strSQL, cCONNECT, Val(TxtFolio.Text), sRutaLogo
    Else
        Ruta = vRuta & "\RptMayorGeneral.OTS"
        oo.OfficeTemplateSheet = Ruta
        oo.OfficeDocumentSheet = Replace(Ruta, ".OTS", Format(Now, "YYYYMMDDHHMMSSMM") & ".ods")
        oo.MacroLibraryName = "Library1"
        oo.MacroModuleName = "Module1"
        oo.MacroName = "Reporte"
        
        oo.Run txtAno, Me.txtPeriodo.Text & "-" & TxtDes_Periodo.Text, Trim(TxtCod_Moneda.Text) & "-" & Trim(TxtNom_Moneda.Text), Trim(TxtCod_CtaINicial) & "-" & Trim(TxtDes_CtaInicial), Trim(TxtCod_CtaFinal) & "-" & Trim(TxtDes_CtaFinal), strSQL, cCONNECT, Val(TxtFolio.Text), sRutaLogo
    End If
    Set oo = Nothing
    
ElseIf OptAnalitico Then
    strSQL = "CN_GENERA_REPORTE_MAYOR_ANALITICO '" & txtAno & "','" & txtPeriodo & "','" & Trim(TxtCod_CtaINicial.Text) & "','" & Trim(TxtCod_CtaFinal.Text) & "','" & TxtCod_Moneda.Text & "'"
    If iResp = vbYes Then
        oo.Workbooks.Open vRuta & "\RptMayorAnalitico.XLT"
        oo.Visible = True
        oo.Run "Reporte", txtAno, Me.txtPeriodo.Text & "-" & TxtDes_Periodo.Text, Trim(TxtCod_Moneda.Text) & "-" & Trim(TxtNom_Moneda.Text), Trim(TxtCod_CtaINicial) & "-" & Trim(TxtDes_CtaInicial), Trim(TxtCod_CtaFinal) & "-" & Trim(TxtDes_CtaFinal), strSQL, cCONNECT, Val(TxtFolio.Text), sRutaLogo
    Else
        Ruta = vRuta & "\RptMayorAnalitico.OTS"
        oo.OfficeTemplateSheet = Ruta
        oo.OfficeDocumentSheet = Replace(Ruta, ".OTS", Format(Now, "YYYYMMDDHHMMSSMM") & ".ods")
        oo.MacroLibraryName = "Library1"
        oo.MacroModuleName = "Module1"
        oo.MacroName = "Reporte"
        
        oo.Run txtAno, Me.txtPeriodo.Text & "-" & TxtDes_Periodo.Text, Trim(TxtCod_Moneda.Text) & "-" & Trim(TxtNom_Moneda.Text), Trim(TxtCod_CtaINicial) & "-" & Trim(TxtDes_CtaInicial), Trim(TxtCod_CtaFinal) & "-" & Trim(TxtDes_CtaFinal), strSQL, cCONNECT, Val(TxtFolio.Text), sRutaLogo
    End If
    Set oo = Nothing
    
ElseIf optBalanceGeneral Then
    'strSQL = "CN_Muestra_Balance_General '" & txtAno & "','" & txtPeriodo & "','0','" & txtCod_Moneda & "'," & txtNro_Digitos.Text
    
    If txtAno.Text <= 2010 Then
        If Val(txtNro_Digitos.Text) >= 2 And Val(txtNro_Digitos.Text) <= 3 Then
            
                sSQL2 = "CN_Muestra_Balance_GeneralPrincipal '" & txtAno & "','" & txtPeriodo & "','" & TxtCod_Moneda & "'," & txtNro_Digitos.Text & ",2,'" & vusu & "'"
                sSQL1 = "CN_Muestra_Balance_GeneralPrincipal '" & txtAno & "','" & txtPeriodo & "','" & TxtCod_Moneda & "'," & txtNro_Digitos.Text & ",1,'" & vusu & "'"
                
                Set RS = CargarRecordSetDesconectado(sSQL2, cCONNECT)
                
                If RS.BOF Or RS.EOF Then
                    Screen.MousePointer = vbDefault
                    MsgBox "No hay Registro para imprimir", vbInformation, "AVISO"
                    Exit Sub
                End If
                
                If iResp = vbYes Then
                    oo.Workbooks.Open vRuta & "\RptBalanceGeneral.XLT"
                    oo.Visible = True
                    oo.Run "Reporte", cCONNECT, txtAno, Me.txtPeriodo.Text, Trim(TxtCod_Moneda.Text), txtNro_Digitos.Text, sSQL1, sSQL2, sRutaLogo
                Else
                    Ruta = vRuta & "\RptBalanceGeneral.OTS"
                    oo.OfficeTemplateSheet = Ruta
                    oo.OfficeDocumentSheet = Replace(Ruta, ".OTS", Format(Now, "YYYYMMDDHHMMSSMM") & ".ods")
                    oo.MacroLibraryName = "Library1"
                    oo.MacroModuleName = "Module1"
                    oo.MacroName = "Reporte"
                    
                    oo.Run cCONNECT, txtAno, Me.txtPeriodo.Text, Trim(TxtCod_Moneda.Text), txtNro_Digitos.Text, sSQL1, sSQL2, sRutaLogo
                End If
            Else
            
                Aviso "Nro de Digitos no permitido. Verificar ", 1
                Exit Sub
        End If
    
    End If
    
    If txtAno.Text > 2010 Then
        If Val(txtNro_Digitos.Text) >= 2 And Val(txtNro_Digitos.Text) <= 5 Then
            
             sSQL2 = "CN_Muestra_Balance_GeneralPrincipal '" & txtAno & "','" & txtPeriodo & "','" & TxtCod_Moneda & "'," & txtNro_Digitos.Text & ",2,'" & vusu & "'"
            sSQL1 = "CN_Muestra_Balance_GeneralPrincipal '" & txtAno & "','" & txtPeriodo & "','" & TxtCod_Moneda & "'," & txtNro_Digitos.Text & ",1,'" & vusu & "'"
            
            Set RS = CargarRecordSetDesconectado(sSQL2, cCONNECT)
            
            If RS.BOF Or RS.EOF Then
                Screen.MousePointer = vbDefault
                MsgBox "No hay Registro para imprimir", vbInformation, "AVISO"
                Exit Sub
            End If
            
            If iResp = vbYes Then
                oo.Workbooks.Open vRuta & "\RptBalanceGeneral.XLT"
                oo.Visible = True
                oo.Run "Reporte", cCONNECT, txtAno, Me.txtPeriodo.Text, Trim(TxtCod_Moneda.Text), txtNro_Digitos.Text, sSQL1, sSQL2, sRutaLogo
            Else
                Ruta = vRuta & "\RptBalanceGeneral.OTS"
                oo.OfficeTemplateSheet = Ruta
                oo.OfficeDocumentSheet = Replace(Ruta, ".OTS", Format(Now, "YYYYMMDDHHMMSSMM") & ".ods")
                oo.MacroLibraryName = "Library1"
                oo.MacroModuleName = "Module1"
                oo.MacroName = "Reporte"
                
                oo.Run cCONNECT, txtAno, Me.txtPeriodo.Text, Trim(TxtCod_Moneda.Text), txtNro_Digitos.Text, sSQL1, sSQL2, sRutaLogo
            End If
        Else
            Aviso "Nro de Digitos no permitido. Verificar ", 1
            Exit Sub
        End If
    End If
    
    
    
   
    Set oo = Nothing

End If

Exit Sub
err:
    MsgBox err.Description, vbCritical
End Sub




Sub Busca_Cuenta(Tipo As Integer, objCodigo As Object, objDescripcion As Object)
Dim strSQL As String
        
Dim oTipo As New frmBusqGeneral
Dim RS As New ADODB.Recordset
Set oTipo.oParent = Me

If Tipo = 1 Then
    oTipo.sQuery = "select cod_ctacont as Codigo, rtrim(des_ctacont) as Descripcion from cn_plancontable where ano ='" & Trim(txtAno) & "' and cod_ctacont like '" & objCodigo & "%'"
Else
    oTipo.sQuery = "select cod_ctacont as Codigo, rtrim(des_ctacont) as Descripcion from cn_plancontable where ano ='" & Trim(txtAno) & "' and cod_ctacont like '%" & objDescripcion & "%'"
End If
oTipo.CARGAR_DATOS
oTipo.Show 1
If codigo <> "" Then
    objCodigo.Text = Trim(codigo)
    objDescripcion.Text = Trim(descripcion)
End If
codigo = "": descripcion = ""
Set oTipo = Nothing
Set RS = Nothing
End Sub

Private Sub txtPeriodoFinal_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    Call Busca_PeriodoFinal
End If

End Sub


Sub Busca_PeriodoFinal()
Dim oTipo As New frmBusqGeneral
    Dim RS As New ADODB.Recordset
    Set oTipo.oParent = Me
    oTipo.sQuery = "CN_MUESTRA_PERIODOS_TRABAJO '" & txtAno.Text & "','" & txtPeriodoFinal.Text & "'"
    oTipo.CARGAR_DATOS
    oTipo.Show 1
    If codigo <> "" Then
        txtPeriodoFinal.Text = codigo
        TxtDes_PeriodoFinal.Text = descripcion
        FunctButt1.SetFocus
    End If
    Set oTipo = Nothing
    Set RS = Nothing
End Sub

Private Sub Reporte_GanyPer()

Dim oo As Object, RS As New ADODB.Recordset
Dim Ruta As String, sSQL As String
On Error GoTo errReporte

Screen.MousePointer = vbHourglass

      
      strSQL = "SELECT Ruta_Logo = ISNULL(Ruta_Logo, '') From SEGURIDAD..SEG_EMPRESAS WHERE Cod_Empresa = '" & vemp & "'"
      sRutaLogo = DevuelveCampo(strSQL, cCONNECT)

sSQL = "CN_Muestra_EEFF_Ganancias_Perdidas_Por_Funcion '" & txtAno & "','" & txtPeriodo & "','" & TxtCod_Moneda & "','" & vusu & "'"

sSQL = "CN_Muestra_EEFF_Ganancias_Perdidas_Por_Funcion '" & txtAno & "','" & txtPeriodo & "','" & TxtCod_Moneda & "','" & vusu & "'"

Set RS = CargarRecordSetDesconectado(sSQL, cCONNECT)

If RS.BOF Or RS.EOF Then
  Screen.MousePointer = vbDefault
  MsgBox "No hay Registro q imprimir", vbInformation, "AVISO"
  Exit Sub
End If

Ruta = vRuta & "\RptGananciasyPerdidas.XLT"
Set oo = CreateObject("excel.application")
oo.Workbooks.Open Ruta
oo.Visible = False
oo.DisplayAlerts = False
If Me.chkAnterirores.Value Then
  oo.Run "Reporte", RS, "ESTADO GANANCIAS Y PERDIDAS POR FUNCION - " & Trim(txtAno.Text) & " / " & Trim(txtPeriodo.Text) & " - " & Trim(TxtNom_Moneda.Text), CDate("01/" & IIf(CInt(txtPeriodo) + 1 = 13, 1, CInt(txtPeriodo) + 1) & "/" & txtAno) - 1, txtAno, txtPeriodo, TxtCod_Moneda, vusu, "S", cCONNECT, sRutaLogo
Else
  oo.Run "Reporte", RS, "ESTADO GANANCIAS Y PERDIDAS POR FUNCION - " & Trim(txtAno.Text) & " / " & Trim(txtPeriodo.Text) & " - " & Trim(TxtNom_Moneda.Text), CDate("01/" & IIf(CInt(txtPeriodo) + 1 = 13, 1, CInt(txtPeriodo) + 1) & "/" & txtAno) - 1, txtAno, txtPeriodo, TxtCod_Moneda, vusu, "N", cCONNECT, sRutaLogo
End If
oo.Visible = True
Set oo = Nothing
Screen.MousePointer = vbDefault

Exit Sub
errReporte:
    Screen.MousePointer = vbDefault
    MsgBox err.Description, vbCritical, "Print Voucher Finanzas"
End Sub


Private Sub Reporte_GanyPerDet()

Dim oo As Object, RS As New ADODB.Recordset
Dim Ruta As String, sSQL As String
On Error GoTo errReporte

Screen.MousePointer = vbHourglass
      strSQL = "SELECT Ruta_Logo = ISNULL(Ruta_Logo, '') From SEGURIDAD..SEG_EMPRESAS WHERE Cod_Empresa = '" & vemp & "'"
      sRutaLogo = DevuelveCampo(strSQL, cCONNECT)
      
sSQL = "CN_Muestra_EEFF_Ganancias_Perdidas_Por_Funcion_ANALISIS '" & txtAno & "','" & TxtCod_Moneda & "','" & vusu & "','" & Trim(txtPeriodo.Text) & "','" & Trim(txtPeriodoFinal.Text) & "'"

Set RS = CargarRecordSetDesconectado(sSQL, cCONNECT)

If RS.BOF Or RS.EOF Then
  Screen.MousePointer = vbDefault
  MsgBox "No hay Registro q imprimir", vbInformation, "AVISO"
  Exit Sub
End If

Ruta = vRuta & "\RptGananciasyPerdidasDet.XLT"
Set oo = CreateObject("excel.application")
oo.Workbooks.Open Ruta
oo.Visible = False
oo.DisplayAlerts = False
oo.Run "Reporte", RS, Trim(txtAno.Text), TxtCod_Moneda.Text, sRutaLogo
oo.Visible = True
Set oo = Nothing
Screen.MousePointer = vbDefault

Exit Sub
errReporte:
    Screen.MousePointer = vbDefault
    MsgBox err.Description, vbCritical, "Print Voucher Finanzas"
End Sub


Private Sub Reporte_LibroBanco()

Dim oo As Object, RS As New ADODB.Recordset
Dim Ruta As String, sSQL As String
On Error GoTo errReporte

Screen.MousePointer = vbHourglass
      strSQL = "SELECT Ruta_Logo = ISNULL(Ruta_Logo, '') From SEGURIDAD..SEG_EMPRESAS WHERE Cod_Empresa = '" & vemp & "'"
      sRutaLogo = DevuelveCampo(strSQL, cCONNECT)
sSQL = "fi_muestra_movimientos_detalle_bancarios_ano_mes '" & txtAno & "','" & txtPeriodo & "','" & Me.TxtCod_CtaAnalitica & "'"

Set RS = CargarRecordSetDesconectado(sSQL, cCONNECT)

If RS.BOF Or RS.EOF Then
  Screen.MousePointer = vbDefault
  MsgBox "No hay Registro q imprimir", vbInformation, "AVISO"
  Exit Sub
End If

Ruta = vRuta & "\RptLibroBancos.XLT"
Set oo = CreateObject("excel.application")
oo.Workbooks.Open Ruta
oo.Visible = False
oo.DisplayAlerts = False
oo.Run "Reporte", RS, Trim(txtAno.Text), Trim(txtPeriodo.Text), sRutaLogo
oo.Visible = True
Set oo = Nothing
Screen.MousePointer = vbDefault

Exit Sub
errReporte:
    Screen.MousePointer = vbDefault
    MsgBox err.Description, vbCritical, "Print Libro Banco"
End Sub


