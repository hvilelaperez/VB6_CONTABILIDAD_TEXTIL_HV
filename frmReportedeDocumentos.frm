VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Begin VB.Form frmReportedeDocumentos 
   Caption         =   "Reporte  De Pagos Realizados"
   ClientHeight    =   8910
   ClientLeft      =   60
   ClientTop       =   1185
   ClientWidth     =   14835
   LinkTopic       =   "Form1"
   ScaleHeight     =   8910
   ScaleWidth      =   14835
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton Command2 
      Caption         =   "Julio --> Cierre"
      Height          =   495
      Left            =   11880
      TabIndex        =   129
      Top             =   7080
      Width           =   1575
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Apertura --> Junio"
      Height          =   495
      Left            =   11880
      TabIndex        =   128
      Top             =   7560
      Width           =   1575
   End
   Begin VB.Frame Frame5 
      Caption         =   "Detalle del  Documento"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   5175
      Left            =   3360
      TabIndex        =   56
      Top             =   1560
      Width           =   11415
      Begin GridEX20.GridEX GridEX1 
         Height          =   4815
         Left            =   120
         TabIndex        =   57
         Top             =   240
         Width           =   11175
         _ExtentX        =   19711
         _ExtentY        =   8493
         Version         =   "2.0"
         AutomaticSort   =   -1  'True
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         Options         =   8
         RecordsetType   =   1
         AllowEdit       =   0   'False
         GroupByBoxVisible=   0   'False
         ImageCount      =   1
         ImagePicture1   =   "frmReportedeDocumentos.frx":0000
         DataMode        =   1
         ColumnHeaderHeight=   285
         ColumnsCount    =   2
         Column(1)       =   "frmReportedeDocumentos.frx":0352
         Column(2)       =   "frmReportedeDocumentos.frx":041A
         FormatStylesCount=   8
         FormatStyle(1)  =   "frmReportedeDocumentos.frx":04BE
         FormatStyle(2)  =   "frmReportedeDocumentos.frx":05F6
         FormatStyle(3)  =   "frmReportedeDocumentos.frx":06A6
         FormatStyle(4)  =   "frmReportedeDocumentos.frx":075A
         FormatStyle(5)  =   "frmReportedeDocumentos.frx":0832
         FormatStyle(6)  =   "frmReportedeDocumentos.frx":08EA
         FormatStyle(7)  =   "frmReportedeDocumentos.frx":09CA
         FormatStyle(8)  =   "frmReportedeDocumentos.frx":0E82
         ImageCount      =   1
         ImagePicture(1) =   "frmReportedeDocumentos.frx":12CE
         PrinterProperties=   "frmReportedeDocumentos.frx":1620
      End
   End
   Begin VB.Frame Frame4 
      Caption         =   "Datos del Pago"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   2415
      Left            =   0
      TabIndex        =   43
      Top             =   4320
      Width           =   3255
      Begin VB.TextBox txtImporteTesoreria 
         BackColor       =   &H00C0FFFF&
         Height          =   285
         Left            =   1080
         Locked          =   -1  'True
         TabIndex        =   55
         Top             =   2040
         Width           =   2055
      End
      Begin VB.TextBox txtBeneficiario 
         BackColor       =   &H00C0FFFF&
         Height          =   285
         Left            =   1080
         Locked          =   -1  'True
         TabIndex        =   53
         Top             =   1680
         Width           =   2055
      End
      Begin VB.TextBox txtMonedaTes 
         BackColor       =   &H00C0FFFF&
         Height          =   285
         Left            =   1080
         Locked          =   -1  'True
         TabIndex        =   51
         Top             =   1320
         Width           =   1215
      End
      Begin VB.TextBox txtFecConciliacion 
         BackColor       =   &H00C0FFFF&
         Height          =   285
         Left            =   1080
         Locked          =   -1  'True
         TabIndex        =   48
         Top             =   960
         Width           =   1215
      End
      Begin VB.TextBox txtObservaciones 
         BackColor       =   &H00C0FFFF&
         Height          =   285
         Left            =   1080
         Locked          =   -1  'True
         TabIndex        =   47
         Top             =   600
         Width           =   2055
      End
      Begin VB.TextBox txtCheque 
         BackColor       =   &H00C0FFFF&
         Height          =   285
         Left            =   1080
         Locked          =   -1  'True
         TabIndex        =   45
         Top             =   240
         Width           =   2055
      End
      Begin VB.Label Label20 
         Caption         =   "Imp.Tesore :"
         Height          =   255
         Left            =   120
         TabIndex        =   54
         Top             =   2040
         Width           =   975
      End
      Begin VB.Label Label19 
         Caption         =   "Beneficiario :"
         Height          =   255
         Left            =   120
         TabIndex        =   52
         Top             =   1680
         Width           =   975
      End
      Begin VB.Label Label18 
         Caption         =   "Mone.Teso. :"
         Height          =   255
         Left            =   120
         TabIndex        =   50
         Top             =   1320
         Width           =   975
      End
      Begin VB.Label Label17 
         Caption         =   "F/Concilia.:"
         Height          =   255
         Left            =   120
         TabIndex        =   49
         Top             =   960
         Width           =   855
      End
      Begin VB.Label Label16 
         Caption         =   "Observ. :"
         Height          =   255
         Left            =   120
         TabIndex        =   46
         Top             =   600
         Width           =   855
      End
      Begin VB.Label Label15 
         Caption         =   "Cheque :"
         Height          =   255
         Left            =   120
         TabIndex        =   44
         Top             =   240
         Width           =   735
      End
   End
   Begin VB.Frame Frame3 
      Caption         =   "Datos del Documento"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   2655
      Left            =   0
      TabIndex        =   29
      Top             =   1560
      Width           =   3255
      Begin VB.TextBox txtMonedaDoc 
         BackColor       =   &H00C0FFFF&
         Height          =   285
         Left            =   960
         Locked          =   -1  'True
         TabIndex        =   61
         Top             =   2290
         Width           =   1095
      End
      Begin VB.TextBox txtImporte 
         BackColor       =   &H00C0FFFF&
         Height          =   285
         Left            =   960
         Locked          =   -1  'True
         TabIndex        =   42
         Top             =   1960
         Width           =   1935
      End
      Begin VB.TextBox txtFechaVencimiento 
         BackColor       =   &H00C0FFFF&
         Height          =   285
         Left            =   960
         Locked          =   -1  'True
         TabIndex        =   40
         Top             =   1620
         Width           =   1215
      End
      Begin VB.TextBox txtFechaEmision 
         BackColor       =   &H00C0FFFF&
         Height          =   285
         Left            =   960
         Locked          =   -1  'True
         TabIndex        =   38
         Top             =   1260
         Width           =   1215
      End
      Begin VB.TextBox txtNumeroDoc 
         BackColor       =   &H00C0FFFF&
         Height          =   285
         Left            =   960
         Locked          =   -1  'True
         TabIndex        =   35
         Top             =   910
         Width           =   1935
      End
      Begin VB.TextBox txtSerie 
         BackColor       =   &H00C0FFFF&
         Height          =   285
         Left            =   960
         Locked          =   -1  'True
         TabIndex        =   34
         Top             =   570
         Width           =   615
      End
      Begin VB.TextBox txtDesTipo 
         BackColor       =   &H00C0FFFF&
         Height          =   285
         Left            =   1320
         Locked          =   -1  'True
         TabIndex        =   32
         Top             =   240
         Width           =   1815
      End
      Begin VB.TextBox txtCodTipo 
         BackColor       =   &H00C0FFFF&
         Height          =   285
         Left            =   960
         Locked          =   -1  'True
         TabIndex        =   31
         Top             =   240
         Width           =   375
      End
      Begin VB.Label Label50 
         Caption         =   "Moneda : "
         Height          =   255
         Left            =   120
         TabIndex        =   60
         Top             =   2320
         Width           =   855
      End
      Begin VB.Label Label13 
         Caption         =   "Importe  : "
         Height          =   255
         Left            =   120
         TabIndex        =   41
         Top             =   1980
         Width           =   735
      End
      Begin VB.Label Label12 
         Caption         =   "F/Venci.  :"
         Height          =   255
         Left            =   120
         TabIndex        =   39
         Top             =   1600
         Width           =   855
      End
      Begin VB.Label Label11 
         Caption         =   "F/Emisión:"
         Height          =   255
         Left            =   120
         TabIndex        =   37
         Top             =   1260
         Width           =   855
      End
      Begin VB.Label Label10 
         Caption         =   "Nro :"
         Height          =   255
         Left            =   120
         TabIndex        =   36
         Top             =   880
         Width           =   375
      End
      Begin VB.Label Label6 
         Caption         =   "Serie :"
         Height          =   255
         Left            =   120
         TabIndex        =   33
         Top             =   580
         Width           =   855
      End
      Begin VB.Label Label2 
         Caption         =   "Tipo :"
         Height          =   255
         Left            =   120
         TabIndex        =   30
         Top             =   260
         Width           =   855
      End
   End
   Begin VB.Frame Frame2 
      Caption         =   "Opcional"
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
      Left            =   0
      TabIndex        =   22
      Top             =   960
      Width           =   14775
      Begin VB.TextBox txtCuenta 
         Height          =   285
         Left            =   10680
         TabIndex        =   15
         Top             =   240
         Width           =   1095
      End
      Begin VB.TextBox txtDes_Cuenta 
         Height          =   285
         Left            =   11760
         TabIndex        =   16
         Top             =   240
         Width           =   2895
      End
      Begin VB.TextBox txtCorrelativo 
         Height          =   285
         Left            =   8280
         TabIndex        =   12
         Top             =   240
         Width           =   1575
      End
      Begin VB.TextBox txtNum_Docum 
         BackColor       =   &H80000014&
         Height          =   285
         Left            =   5760
         MaxLength       =   15
         TabIndex        =   11
         Top             =   240
         Width           =   1440
      End
      Begin VB.TextBox txtSer_Docum 
         BackColor       =   &H80000014&
         Height          =   285
         Left            =   4680
         MaxLength       =   3
         TabIndex        =   10
         Top             =   240
         Width           =   540
      End
      Begin VB.TextBox txtCod_TipDoc 
         BackColor       =   &H80000014&
         Height          =   300
         Left            =   1560
         MaxLength       =   2
         TabIndex        =   8
         Text            =   "FA"
         Top             =   240
         Width           =   360
      End
      Begin VB.TextBox txtDes_TipDoc 
         BackColor       =   &H80000014&
         Height          =   300
         Left            =   1920
         MaxLength       =   30
         TabIndex        =   9
         Top             =   240
         Width           =   1950
      End
      Begin VB.Label Label34 
         Caption         =   "Correlativo :"
         Height          =   255
         Left            =   7320
         TabIndex        =   59
         Top             =   240
         Width           =   975
      End
      Begin VB.Label Label9 
         Caption         =   "Num :"
         Height          =   255
         Left            =   5280
         TabIndex        =   26
         Top             =   240
         Width           =   495
      End
      Begin VB.Label Label8 
         AutoSize        =   -1  'True
         Caption         =   "Cuenta :"
         Height          =   195
         Left            =   9960
         TabIndex        =   25
         Top             =   240
         Width           =   600
      End
      Begin VB.Label lblCod_TipOrdCom 
         Caption         =   "Tipo Documento:"
         Height          =   195
         Left            =   240
         TabIndex        =   24
         Tag             =   "Document Type"
         Top             =   225
         Width           =   1230
      End
      Begin VB.Label Label7 
         Caption         =   "Serie Docum.:"
         Height          =   360
         Left            =   3960
         TabIndex        =   23
         Top             =   120
         Width           =   675
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Buscar"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   975
      Left            =   0
      TabIndex        =   17
      Top             =   0
      Width           =   14775
      Begin VB.TextBox txtCod_TipoOri 
         Height          =   300
         Left            =   10680
         TabIndex        =   2
         Top             =   255
         Width           =   375
      End
      Begin VB.TextBox txtDes_TipoOri 
         Height          =   300
         Left            =   11160
         TabIndex        =   3
         Top             =   255
         Width           =   2235
      End
      Begin VB.TextBox txtAnoFin 
         BackColor       =   &H80000014&
         Height          =   285
         Left            =   4680
         MaxLength       =   4
         TabIndex        =   6
         Top             =   600
         Width           =   660
      End
      Begin VB.TextBox txtPeriodoFin 
         BackColor       =   &H80000014&
         Height          =   285
         Left            =   5400
         MaxLength       =   2
         TabIndex        =   7
         Top             =   600
         Width           =   360
      End
      Begin VB.TextBox txtAnoInicio 
         BackColor       =   &H80000014&
         Height          =   285
         Left            =   1800
         MaxLength       =   4
         TabIndex        =   4
         Top             =   600
         Width           =   660
      End
      Begin VB.TextBox txtPeriodoInicio 
         BackColor       =   &H80000014&
         Height          =   285
         Left            =   2510
         MaxLength       =   2
         TabIndex        =   5
         Top             =   600
         Width           =   360
      End
      Begin VB.TextBox txtNum_Ruc 
         Height          =   285
         Left            =   1785
         TabIndex        =   0
         Top             =   240
         Width           =   1380
      End
      Begin VB.TextBox txtDes_Anexo 
         Height          =   285
         Left            =   3240
         TabIndex        =   1
         Top             =   240
         Width           =   4245
      End
      Begin VB.TextBox txtCod_Anxo 
         BackColor       =   &H80000014&
         Height          =   285
         Left            =   8550
         MaxLength       =   4
         TabIndex        =   14
         Top             =   255
         Width           =   750
      End
      Begin VB.TextBox txtCod_TipAnex 
         BackColor       =   &H80000014&
         Height          =   285
         Left            =   8160
         MaxLength       =   1
         TabIndex        =   13
         Top             =   255
         Width           =   315
      End
      Begin FunctionsButtons.FunctButt funcBuscar 
         Height          =   480
         Left            =   13560
         TabIndex        =   27
         Top             =   240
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
      Begin VB.Label Label21 
         Caption         =   "Tipo Origen :"
         Height          =   210
         Left            =   9480
         TabIndex        =   28
         Top             =   240
         Width           =   975
      End
      Begin VB.Label Label4 
         Caption         =   "Año/Periodo Fin :"
         Height          =   210
         Left            =   3360
         TabIndex        =   21
         Tag             =   "Document Type"
         Top             =   600
         Width           =   1335
      End
      Begin VB.Label Label1 
         Caption         =   "Año/Periodo Inicio :"
         Height          =   210
         Left            =   240
         TabIndex        =   20
         Tag             =   "Document Type"
         Top             =   600
         Width           =   1455
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         Caption         =   "Análisis :"
         Height          =   195
         Left            =   240
         TabIndex        =   19
         Top             =   240
         Width           =   615
      End
      Begin VB.Label Label3 
         Caption         =   "Anexo:"
         Height          =   210
         Left            =   7575
         TabIndex        =   18
         Tag             =   "Document Type"
         Top             =   285
         Width           =   555
      End
   End
   Begin VB.Frame frAperJunio 
      Height          =   1815
      Left            =   240
      TabIndex        =   62
      Top             =   7000
      Width           =   11415
      Begin VB.Line Line1 
         X1              =   120
         X2              =   11280
         Y1              =   1320
         Y2              =   1320
      End
      Begin VB.Line Line3 
         X1              =   120
         X2              =   11280
         Y1              =   240
         Y2              =   240
      End
      Begin VB.Label Label22 
         Caption         =   "Enero"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   180
         Left            =   3000
         TabIndex        =   94
         Top             =   360
         Width           =   495
      End
      Begin VB.Label Label23 
         Caption         =   "Febrero"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   180
         Left            =   4200
         TabIndex        =   93
         Top             =   360
         Width           =   735
      End
      Begin VB.Label Label24 
         Caption         =   "Marzo"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   180
         Left            =   5640
         TabIndex        =   92
         Top             =   360
         Width           =   735
      End
      Begin VB.Label Label25 
         Caption         =   "Abril"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   180
         Left            =   7080
         TabIndex        =   91
         Top             =   360
         Width           =   615
      End
      Begin VB.Label Label26 
         Caption         =   "Mayo"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   180
         Left            =   8520
         TabIndex        =   90
         Top             =   360
         Width           =   1215
      End
      Begin VB.Label Label27 
         Caption         =   "Junio"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   180
         Left            =   9960
         TabIndex        =   89
         Top             =   360
         Width           =   975
      End
      Begin VB.Line Line17 
         X1              =   120
         X2              =   11280
         Y1              =   600
         Y2              =   600
      End
      Begin VB.Label lblEneroS 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FF0000&
         Height          =   345
         Left            =   2660
         TabIndex        =   88
         Top             =   600
         Width           =   1410
      End
      Begin VB.Label lblFebreroS 
         Alignment       =   1  'Right Justify
         BackColor       =   &H80000009&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FF0000&
         Height          =   345
         Left            =   4095
         TabIndex        =   87
         Top             =   600
         Width           =   1410
      End
      Begin VB.Label lblMarzoS 
         Alignment       =   1  'Right Justify
         BackColor       =   &H80000009&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FF0000&
         Height          =   345
         Left            =   5540
         TabIndex        =   86
         Top             =   600
         Width           =   1410
      End
      Begin VB.Label lblAbrilS 
         Alignment       =   1  'Right Justify
         BackColor       =   &H80000009&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FF0000&
         Height          =   345
         Left            =   6980
         TabIndex        =   85
         Top             =   600
         Width           =   1410
      End
      Begin VB.Label lblMayoS 
         Alignment       =   1  'Right Justify
         BackColor       =   &H80000009&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FF0000&
         Height          =   345
         Left            =   8420
         TabIndex        =   84
         Top             =   600
         Width           =   1410
      End
      Begin VB.Label lblJunioS 
         Alignment       =   1  'Right Justify
         BackColor       =   &H80000009&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FF0000&
         Height          =   345
         Left            =   9860
         TabIndex        =   83
         Top             =   600
         Width           =   1410
      End
      Begin VB.Label Label35 
         Caption         =   "Moneda"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   180
         Left            =   240
         TabIndex        =   82
         Top             =   360
         Width           =   855
      End
      Begin VB.Label Label36 
         Caption         =   "Soles (S/.)"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   165
         Left            =   240
         TabIndex        =   81
         Top             =   720
         Width           =   915
      End
      Begin VB.Label lblJunioD 
         Alignment       =   1  'Right Justify
         BackColor       =   &H80000009&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H0000C000&
         Height          =   345
         Left            =   9860
         TabIndex        =   80
         Top             =   980
         Width           =   1410
      End
      Begin VB.Label lblMayoD 
         Alignment       =   1  'Right Justify
         BackColor       =   &H80000009&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H0000C000&
         Height          =   345
         Left            =   8420
         TabIndex        =   79
         Top             =   980
         Width           =   1410
      End
      Begin VB.Label lblAbrilD 
         Alignment       =   1  'Right Justify
         BackColor       =   &H80000009&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H0000C000&
         Height          =   345
         Left            =   6980
         TabIndex        =   78
         Top             =   980
         Width           =   1410
      End
      Begin VB.Label lblMarzoD 
         Alignment       =   1  'Right Justify
         BackColor       =   &H80000009&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H0000C000&
         Height          =   345
         Left            =   5540
         TabIndex        =   77
         Top             =   980
         Width           =   1410
      End
      Begin VB.Label lblFebreroD 
         Alignment       =   1  'Right Justify
         BackColor       =   &H80000009&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H0000C000&
         Height          =   345
         Left            =   4095
         TabIndex        =   76
         Top             =   980
         Width           =   1410
      End
      Begin VB.Label Label49 
         Caption         =   "Dolares($)"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   240
         TabIndex        =   74
         Top             =   1080
         Width           =   915
      End
      Begin VB.Label Label51 
         Caption         =   "Otros"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   165
         Left            =   240
         TabIndex        =   73
         Top             =   1440
         Width           =   795
      End
      Begin VB.Line Line48 
         X1              =   120
         X2              =   11280
         Y1              =   1680
         Y2              =   1680
      End
      Begin VB.Label lblEneroO 
         Alignment       =   1  'Right Justify
         BackColor       =   &H80000009&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   345
         Left            =   2660
         TabIndex        =   72
         Top             =   1320
         Width           =   1410
      End
      Begin VB.Label lblFebreroO 
         Alignment       =   1  'Right Justify
         BackColor       =   &H80000009&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   345
         Left            =   4100
         TabIndex        =   71
         Top             =   1320
         Width           =   1410
      End
      Begin VB.Label lblMarzoO 
         Alignment       =   1  'Right Justify
         BackColor       =   &H80000009&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   345
         Left            =   5540
         TabIndex        =   70
         Top             =   1320
         Width           =   1410
      End
      Begin VB.Label lblAbrilO 
         Alignment       =   1  'Right Justify
         BackColor       =   &H80000009&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   345
         Left            =   6980
         TabIndex        =   69
         Top             =   1320
         Width           =   1410
      End
      Begin VB.Label lblMayoO 
         Alignment       =   1  'Right Justify
         BackColor       =   &H80000009&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   345
         Left            =   8420
         TabIndex        =   68
         Top             =   1320
         Width           =   1410
      End
      Begin VB.Label lblJunioO 
         Alignment       =   1  'Right Justify
         BackColor       =   &H80000009&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   345
         Left            =   9860
         TabIndex        =   67
         Top             =   1320
         Width           =   1410
      End
      Begin VB.Line Line10 
         X1              =   11280
         X2              =   11280
         Y1              =   240
         Y2              =   1680
      End
      Begin VB.Line Line9 
         X1              =   9840
         X2              =   9840
         Y1              =   240
         Y2              =   1680
      End
      Begin VB.Line Line8 
         X1              =   8400
         X2              =   8400
         Y1              =   240
         Y2              =   1680
      End
      Begin VB.Line Line7 
         X1              =   120
         X2              =   11280
         Y1              =   960
         Y2              =   960
      End
      Begin VB.Line Line21 
         X1              =   6960
         X2              =   6960
         Y1              =   240
         Y2              =   1680
      End
      Begin VB.Line Line6 
         X1              =   5520
         X2              =   5520
         Y1              =   240
         Y2              =   1680
      End
      Begin VB.Line Line4 
         X1              =   4080
         X2              =   4080
         Y1              =   240
         Y2              =   1680
      End
      Begin VB.Line Line5 
         X1              =   120
         X2              =   120
         Y1              =   240
         Y2              =   1680
      End
      Begin VB.Line Line2 
         X1              =   1200
         X2              =   1200
         Y1              =   240
         Y2              =   1680
      End
      Begin VB.Line Line16 
         X1              =   2640
         X2              =   2640
         Y1              =   240
         Y2              =   1680
      End
      Begin VB.Label Label37 
         Caption         =   "Apertura"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   180
         Left            =   1320
         TabIndex        =   66
         Top             =   360
         Width           =   735
      End
      Begin VB.Label lblAperturaS 
         Alignment       =   1  'Right Justify
         BackColor       =   &H80000009&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H0000C000&
         Height          =   375
         Left            =   1220
         TabIndex        =   65
         Top             =   960
         Width           =   1410
      End
      Begin VB.Label lblAperturaD 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FF0000&
         Height          =   375
         Left            =   1220
         TabIndex        =   64
         Top             =   600
         Width           =   1410
      End
      Begin VB.Label lblAperturaO 
         Alignment       =   1  'Right Justify
         BackColor       =   &H80000009&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   375
         Left            =   1220
         TabIndex        =   63
         Top             =   1320
         Width           =   1410
      End
      Begin VB.Label lblEneroD 
         Alignment       =   1  'Right Justify
         BackColor       =   &H80000009&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H0000C000&
         Height          =   345
         Left            =   2660
         TabIndex        =   75
         Top             =   960
         Width           =   1410
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt3 
      Height          =   510
      Left            =   11880
      TabIndex        =   130
      Top             =   8160
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"frmReportedeDocumentos.frx":17F8
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin VB.Frame frJulioCierre 
      BackColor       =   &H8000000A&
      Height          =   1815
      Left            =   120
      TabIndex        =   95
      Top             =   7000
      Width           =   11415
      Begin VB.Line Line27 
         X1              =   1200
         X2              =   1200
         Y1              =   240
         Y2              =   1680
      End
      Begin VB.Line Line26 
         X1              =   120
         X2              =   120
         Y1              =   240
         Y2              =   1680
      End
      Begin VB.Label Label45 
         Caption         =   "Moneda"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   180
         Left            =   240
         TabIndex        =   127
         Top             =   360
         Width           =   855
      End
      Begin VB.Label Label44 
         BackColor       =   &H8000000B&
         Caption         =   "Soles (S/.)"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   165
         Left            =   240
         TabIndex        =   126
         Top             =   720
         Width           =   915
      End
      Begin VB.Label Label43 
         BackColor       =   &H8000000B&
         Caption         =   "Dolares($)"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   240
         TabIndex        =   125
         Top             =   1080
         Width           =   915
      End
      Begin VB.Label Label42 
         BackColor       =   &H8000000B&
         Caption         =   "Otros"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   165
         Left            =   240
         TabIndex        =   124
         Top             =   1440
         Width           =   795
      End
      Begin VB.Line Line24 
         X1              =   120
         X2              =   11280
         Y1              =   600
         Y2              =   600
      End
      Begin VB.Line Line23 
         X1              =   120
         X2              =   11280
         Y1              =   960
         Y2              =   960
      End
      Begin VB.Line Line22 
         X1              =   120
         X2              =   11280
         Y1              =   1320
         Y2              =   1320
      End
      Begin VB.Line Line20 
         X1              =   120
         X2              =   11280
         Y1              =   1680
         Y2              =   1680
      End
      Begin VB.Label Label29 
         Caption         =   "Agosto"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   180
         Left            =   2760
         TabIndex        =   122
         Top             =   360
         Width           =   615
      End
      Begin VB.Label Label30 
         Caption         =   "Setiembre"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   180
         Left            =   4200
         TabIndex        =   121
         Top             =   360
         Width           =   855
      End
      Begin VB.Label Label31 
         Caption         =   "Octubre"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   180
         Left            =   5640
         TabIndex        =   120
         Top             =   360
         Width           =   735
      End
      Begin VB.Label Label32 
         Caption         =   "Noviembre"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   180
         Left            =   7080
         TabIndex        =   119
         Top             =   360
         Width           =   975
      End
      Begin VB.Label Label33 
         Caption         =   "Diciembre"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   180
         Left            =   8520
         TabIndex        =   118
         Top             =   360
         Width           =   840
      End
      Begin VB.Label lblJulioS 
         Alignment       =   1  'Right Justify
         BackColor       =   &H80000009&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FF0000&
         Height          =   345
         Left            =   1200
         TabIndex        =   117
         Top             =   600
         Width           =   1420
      End
      Begin VB.Label lblAgostoS 
         Alignment       =   1  'Right Justify
         BackColor       =   &H80000009&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FF0000&
         Height          =   345
         Left            =   2660
         TabIndex        =   116
         Top             =   600
         Width           =   1410
      End
      Begin VB.Label lblSetiembreS 
         Alignment       =   1  'Right Justify
         BackColor       =   &H80000009&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FF0000&
         Height          =   345
         Left            =   4100
         TabIndex        =   115
         Top             =   600
         Width           =   1410
      End
      Begin VB.Label lblOctubreS 
         Alignment       =   1  'Right Justify
         BackColor       =   &H80000009&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FF0000&
         Height          =   345
         Left            =   5540
         TabIndex        =   114
         Top             =   600
         Width           =   1410
      End
      Begin VB.Label lblNoviembreS 
         Alignment       =   1  'Right Justify
         BackColor       =   &H80000009&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FF0000&
         Height          =   345
         Left            =   6980
         TabIndex        =   113
         Top             =   600
         Width           =   1410
      End
      Begin VB.Label lblDiciembreS 
         Alignment       =   1  'Right Justify
         BackColor       =   &H80000009&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FF0000&
         Height          =   345
         Left            =   8420
         TabIndex        =   112
         Top             =   600
         Width           =   1410
      End
      Begin VB.Label lblDiciembreD 
         Alignment       =   1  'Right Justify
         BackColor       =   &H80000009&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H0000C000&
         Height          =   345
         Left            =   8420
         TabIndex        =   111
         Top             =   960
         Width           =   1410
      End
      Begin VB.Label lblNoviembreD 
         Alignment       =   1  'Right Justify
         BackColor       =   &H80000009&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H0000C000&
         Height          =   345
         Left            =   6980
         TabIndex        =   110
         Top             =   960
         Width           =   1410
      End
      Begin VB.Label lblOctubreD 
         Alignment       =   1  'Right Justify
         BackColor       =   &H80000009&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H0000C000&
         Height          =   345
         Left            =   5540
         TabIndex        =   109
         Top             =   960
         Width           =   1410
      End
      Begin VB.Label lblSetiembreD 
         Alignment       =   1  'Right Justify
         BackColor       =   &H80000009&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H0000C000&
         Height          =   345
         Left            =   4100
         TabIndex        =   108
         Top             =   960
         Width           =   1410
      End
      Begin VB.Label lblAgostoD 
         Alignment       =   1  'Right Justify
         BackColor       =   &H80000009&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H0000C000&
         Height          =   345
         Left            =   2660
         TabIndex        =   107
         Top             =   960
         Width           =   1410
      End
      Begin VB.Label lblJulioD 
         Alignment       =   1  'Right Justify
         BackColor       =   &H80000009&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H0000C000&
         Height          =   345
         Left            =   1220
         TabIndex        =   106
         Top             =   960
         Width           =   1410
      End
      Begin VB.Label lblJulioO 
         Alignment       =   1  'Right Justify
         BackColor       =   &H80000009&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   345
         Left            =   1220
         TabIndex        =   105
         Top             =   1320
         Width           =   1410
      End
      Begin VB.Label lblAgostoO 
         Alignment       =   1  'Right Justify
         BackColor       =   &H80000009&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   345
         Left            =   2660
         TabIndex        =   104
         Top             =   1320
         Width           =   1410
      End
      Begin VB.Label lblSetiembreO 
         Alignment       =   1  'Right Justify
         BackColor       =   &H80000009&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   345
         Left            =   4100
         TabIndex        =   103
         Top             =   1320
         Width           =   1410
      End
      Begin VB.Label lblOctubreO 
         Alignment       =   1  'Right Justify
         BackColor       =   &H80000009&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   345
         Left            =   5540
         TabIndex        =   102
         Top             =   1320
         Width           =   1410
      End
      Begin VB.Label lblNoviembreO 
         Alignment       =   1  'Right Justify
         BackColor       =   &H80000009&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   345
         Left            =   6980
         TabIndex        =   101
         Top             =   1320
         Width           =   1410
      End
      Begin VB.Label lblDiciembreO 
         Alignment       =   1  'Right Justify
         BackColor       =   &H80000009&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   345
         Left            =   8420
         TabIndex        =   100
         Top             =   1320
         Width           =   1410
      End
      Begin VB.Line Line12 
         X1              =   5520
         X2              =   5520
         Y1              =   240
         Y2              =   1680
      End
      Begin VB.Line Line18 
         X1              =   4080
         X2              =   4080
         Y1              =   240
         Y2              =   1680
      End
      Begin VB.Line Line11 
         X1              =   2640
         X2              =   2640
         Y1              =   240
         Y2              =   1680
      End
      Begin VB.Line Line15 
         X1              =   11280
         X2              =   11280
         Y1              =   240
         Y2              =   1680
      End
      Begin VB.Line Line13 
         X1              =   6960
         X2              =   6960
         Y1              =   240
         Y2              =   1680
      End
      Begin VB.Line Line14 
         X1              =   8400
         X2              =   8400
         Y1              =   240
         Y2              =   1680
      End
      Begin VB.Line Line19 
         X1              =   9840
         X2              =   9840
         Y1              =   240
         Y2              =   1680
      End
      Begin VB.Label Label38 
         Caption         =   "Cierre"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   180
         Left            =   9960
         TabIndex        =   99
         Top             =   360
         Width           =   735
      End
      Begin VB.Label lblCierreS 
         Alignment       =   1  'Right Justify
         BackColor       =   &H80000009&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FF0000&
         Height          =   375
         Left            =   9840
         TabIndex        =   98
         Top             =   600
         Width           =   1410
      End
      Begin VB.Label lblCierreD 
         Alignment       =   1  'Right Justify
         BackColor       =   &H80000009&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H0000C000&
         Height          =   375
         Left            =   9860
         TabIndex        =   97
         Top             =   960
         Width           =   1410
      End
      Begin VB.Label lblCierreO 
         Alignment       =   1  'Right Justify
         BackColor       =   &H80000009&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   375
         Left            =   9860
         TabIndex        =   96
         Top             =   1320
         Width           =   1410
      End
      Begin VB.Label Label28 
         Caption         =   "Julio"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   180
         Left            =   1320
         TabIndex        =   123
         Top             =   360
         Width           =   975
      End
      Begin VB.Line Line25 
         X1              =   120
         X2              =   11280
         Y1              =   240
         Y2              =   240
      End
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   10440
      Top             =   6720
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
   Begin VB.Label lblSaldosAno 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   195
      Left            =   120
      TabIndex        =   58
      Top             =   6780
      Width           =   6375
   End
End
Attribute VB_Name = "frmReportedeDocumentos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public Codigo As String
Public Descripcion As String
Public TipoAdd As String
Dim STRSQL As String
Dim sSQL As String





Private Sub Command1_Click()
    Me.frJulioCierre.Visible = False
    Me.frAperJunio.Visible = True
End Sub

Private Sub Command2_Click()
    Me.frAperJunio.Visible = False
    Me.frJulioCierre.Visible = True
    
End Sub

Private Sub Form_Load()
    Me.txtCod_TipoOri = "CO"
    Me.txtDes_TipoOri = "Compras"
    txtCod_TipAnex = "P"
    Me.frAperJunio.Visible = True
    
    txtAnoInicio = sAnoContableVigente
    txtPeriodoInicio = "01"
    
    txtAnoFin = sAnoContableVigente
    txtPeriodoFin = sPeriodoContableVigente
End Sub



Private Sub funcBuscar_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Buscar
End Sub


Private Sub FunctButt3_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
  Select Case ActionName
    Case "IMPRIMIR"
        Reporte
    Case "SALIR"
        Unload Me
  End Select
End Sub


Sub Reporte()
    Dim oRs As New Recordset
    Dim sPeriodo As String
    Dim sTitulo As String
    
    On Error GoTo SALTO_ERROR
    

     sTitulo = ""
     STRSQL = "EXEC CN_SM_PAGOS_REALIZADOS_ANEXO  '" & Me.txtCod_TipAnex & "','" & _
            Me.txtCod_Anxo & "','" & _
            Me.txtAnoInicio & "','" & _
            Me.txtPeriodoInicio & "','" & _
            Me.txtAnoFin & "','" & _
            Me.txtPeriodoFin & "','" & _
            Me.txtCod_TipoOri & "','" & _
            Me.txtCorrelativo & "'"
    Set oRs = CargarRecordSetDesconectado(STRSQL, cCONNECT)
    If oRs.RecordCount = 0 Then
        MsgBox "No se han encontrado datos bajo los" & vbNewLine & "criterios indicados......", vbExclamation
        Exit Sub
    End If
    Dim oo As Object
    Dim sRutaLogo As String

    Set oo = CreateObject("excel.application")
    STRSQL = "SELECT Ruta_Logo = ISNULL(Ruta_Logo, '') From SEGURIDAD..SEG_EMPRESAS WHERE Cod_Empresa = '" & vemp & "'"
    sRutaLogo = DevuelveCampo(STRSQL, cCONNECT)
    oo.Workbooks.Open vRuta & "\RptReportePagoREalizado.XLT"
    oo.Visible = True
    oo.DisplayAlerts = False
    oo.Run "reporte", sRutaLogo, oRs, sTitulo
    Set oo = Nothing
    
    Exit Sub
SALTO_ERROR:
        MsgBox err.Description, vbCritical + vbOKOnly, Me.Caption
    

End Sub

Private Sub GridEX1_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
    If GridEX1.RowCount > 0 Then
        Me.txtCodTipo = GridEX1.Value(GridEX1.Columns("Cod_TipDoc_Aso").Index)
        Me.txtDesTipo = GridEX1.Value(GridEX1.Columns("Des_TipDoc").Index)
        Me.txtSerie = GridEX1.Value(GridEX1.Columns("Ser_Docum_Aso").Index)
        Me.txtNumeroDoc = GridEX1.Value(GridEX1.Columns("Num_Docum_Aso").Index)
        If Not IsNull(GridEX1.Value(GridEX1.Columns("Fec_EmiDoc_Aso").Index)) Then Me.txtFechaEmision = GridEX1.Value(GridEX1.Columns("Fec_EmiDoc_Aso").Index)
        If Not IsNull(GridEX1.Value(GridEX1.Columns("FEC_VENDDOC_Aso").Index)) Then Me.txtFechaVencimiento = GridEX1.Value(GridEX1.Columns("FEC_VENDDOC_Aso").Index)

        Me.txtImporte = GridEX1.Value(GridEX1.Columns("Imp_Total_Aso").Index)
                
                
        Me.txtMonedaDoc = GridEX1.Value(GridEX1.Columns("Moneda_Docum_Aso").Index)
        
        Me.txtCheque = GridEX1.Value(GridEX1.Columns("CHEQUE").Index)
        Me.txtObservaciones = GridEX1.Value(GridEX1.Columns("Observaciones").Index)
        If Not IsNull(GridEX1.Value(GridEX1.Columns("Fec_Conciliacion").Index)) Then Me.txtFecConciliacion = GridEX1.Value(GridEX1.Columns("Fec_Conciliacion").Index)
        Me.txtMonedaTes = GridEX1.Value(GridEX1.Columns("COD_MONEDA_TESORERIA").Index)
        Me.txtCheque = GridEX1.Value(GridEX1.Columns("CHEQUE").Index)
        Me.txtBeneficiario = GridEX1.Value(GridEX1.Columns("BENEFICIARIO").Index)
        Me.txtImporteTesoreria = Format(Val(GridEX1.Value(GridEX1.Columns("IMPORTE_TESORERIA").Index)), "##,###0.00")
        
        
        Me.lblAperturaS = Format(Val(GridEX1.Value(GridEX1.Columns("AperturaS").Index)), "##,###0.00")
        If CDbl(Me.lblAperturaS) < 0 Then
            Me.lblAperturaS = "(" & Format(CDbl(-Me.lblAperturaS), "##,###0.00") & ")"
        End If
        
        'Me.lblAperturaS = Format(Val("123456789012.34"), "##,###0.00")
        Me.lblEneroS = Format(Val(GridEX1.Value(GridEX1.Columns("EneroS").Index)), "##,###0.00")
        If CDbl(Me.lblEneroS) < 0 Then
            Me.lblEneroS = "(" & Format(CDbl(-Me.lblEneroS), "##,###0.00") & ")"
        End If
        
        Me.lblFebreroS = Format(Val(GridEX1.Value(GridEX1.Columns("FebreroS").Index)), "##,###0.00")
        If CDbl(Me.lblFebreroS) < 0 Then
            Me.lblFebreroS = "(" & Format(CDbl(-Me.lblFebreroS), "##,###0.00") & ")"
        End If
        
        Me.lblMarzoS = Format(Val(GridEX1.Value(GridEX1.Columns("MarzoS").Index)), "##,###0.00")
        If CDbl(Me.lblMarzoS) < 0 Then
            Me.lblMarzoS = "(" & Format(CDbl(-Me.lblMarzoS), "##,###0.00") & ")"
        End If
        
        Me.lblAbrilS = Format(Val(GridEX1.Value(GridEX1.Columns("AbrilS").Index)), "##,###0.00")
        If CDbl(Me.lblAbrilS) < 0 Then
            Me.lblAbrilS = "(" & Format(CDbl(-Me.lblAbrilS), "##,###0.00") & ")"
        End If
        
        Me.lblMayoS = Format(Val(GridEX1.Value(GridEX1.Columns("MayoS").Index)), "##,###0.00")
        If CDbl(Me.lblMayoS) < 0 Then
            Me.lblMayoS = "(" & Format(CDbl(-Me.lblMayoS), "##,###0.00") & ")"
        End If
        
        Me.lblJunioS = Format(Val(GridEX1.Value(GridEX1.Columns("JunioS").Index)), "##,###0.00")
        If CDbl(Me.lblJunioS) < 0 Then
            Me.lblJunioS = "(" & Format(CDbl(-Me.lblJunioS), "##,###0.00") & ")"
        End If
        
        Me.lblJulioS = Format(Val(GridEX1.Value(GridEX1.Columns("JulioS").Index)), "##,###0.00")
        If CDbl(Me.lblJulioS) < 0 Then
            Me.lblJulioS = "(" & Format(CDbl(-Me.lblJulioS), "##,###0.00") & ")"
        End If
        
        Me.lblAgostoS = Format(Val(GridEX1.Value(GridEX1.Columns("AgostoS").Index)), "##,###0.00")
        If CDbl(Me.lblAgostoS) < 0 Then
            Me.lblAgostoS = "(" & Format(CDbl(-Me.lblAgostoS), "##,###0.00") & ")"
        End If
        
        Me.lblSetiembreS = Format(Val(GridEX1.Value(GridEX1.Columns("SeptiembreS").Index)), "##,###0.00")
        If CDbl(Me.lblSetiembreS) < 0 Then
            Me.lblSetiembreS = "(" & Format(CDbl(-Me.lblSetiembreS), "##,###0.00") & ")"
        End If
        
        Me.lblOctubreS = Format(Val(GridEX1.Value(GridEX1.Columns("OctubreS").Index)), "##,###0.00")
        If CDbl(Me.lblOctubreS) < 0 Then
            Me.lblOctubreS = "(" & Format(CDbl(-Me.lblOctubreS), "##,###0.00") & ")"
        End If
        
        Me.lblNoviembreS = Format(Val(GridEX1.Value(GridEX1.Columns("NoviembreS").Index)), "##,###0.00")
        If CDbl(Me.lblNoviembreS) < 0 Then
            Me.lblNoviembreS = "(" & Format(CDbl(-Me.lblNoviembreS), "##,###0.00") & ")"
        End If
        
        Me.lblDiciembreS = Format(Val(GridEX1.Value(GridEX1.Columns("DiciembreS").Index)), "##,###0.00")
        If CDbl(Me.lblDiciembreS) < 0 Then
            Me.lblDiciembreS = "(" & Format(CDbl(-Me.lblDiciembreS), "##,###0.00") & ")"
        End If
        
        Me.lblCierreS = Format(Val(GridEX1.Value(GridEX1.Columns("CierreS").Index)), "##,###0.00")
        If CDbl(Me.lblCierreS) < 0 Then
            Me.lblCierreS = "(" & Format(CDbl(-Me.lblCierreS), "##,###0.00") & ")"
        End If
        
        
        
        Me.lblAperturaD = Format(Val(GridEX1.Value(GridEX1.Columns("AperturaD").Index)), "##,###0.00")
        If CDbl(Me.lblAperturaD) < 0 Then
            Me.lblAperturaD = "(" & Format(CDbl(-Me.lblAperturaD), "##,###0.00") & ")"
        End If
        
        Me.lblEneroD = Format(Val(GridEX1.Value(GridEX1.Columns("EneroD").Index)), "##,###0.00")
        If CDbl(Me.lblEneroD) < 0 Then
            Me.lblEneroD = "(" & Format(CDbl(-Me.lblEneroD), "##,###0.00") & ")"
        End If
        
        Me.lblFebreroD = Format(Val(GridEX1.Value(GridEX1.Columns("FebreroD").Index)), "##,###0.00")
        If CDbl(Me.lblFebreroD) < 0 Then
            Me.lblFebreroD = "(" & Format(CDbl(-Me.lblFebreroD), "##,###0.00") & ")"
        End If
        
        Me.lblMarzoD = Format(Val(GridEX1.Value(GridEX1.Columns("MarzoD").Index)), "##,###0.00")
        If CDbl(Me.lblMarzoD) < 0 Then
            Me.lblMarzoD = "(" & Format(CDbl(-Me.lblMarzoD), "##,###0.00") & ")"
        End If
        
        Me.lblAbrilD = Format(Val(GridEX1.Value(GridEX1.Columns("AbrilD").Index)), "##,###0.00")
        If CDbl(Me.lblAbrilD) < 0 Then
            Me.lblAbrilD = "(" & Format(CDbl(-Me.lblAbrilD), "##,###0.00") & ")"
        End If
        
        Me.lblMayoD = Format(Val(GridEX1.Value(GridEX1.Columns("MayoD").Index)), "##,###0.00")
        If CDbl(Me.lblMayoD) < 0 Then
            Me.lblMayoD = "(" & Format(CDbl(-Me.lblMayoD), "##,###0.00") & ")"
        End If
        
        Me.lblJunioD = Format(Val(GridEX1.Value(GridEX1.Columns("JunioD").Index)), "##,###0.00")
        If CDbl(Me.lblJunioD) < 0 Then
            Me.lblJunioD = "(" & Format(CDbl(-Me.lblJunioD), "##,###0.00") & ")"
        End If
        
        Me.lblJulioD = Format(Val(GridEX1.Value(GridEX1.Columns("JulioD").Index)), "##,###0.00")
        If CDbl(Me.lblJulioD) < 0 Then
            Me.lblJulioD = "(" & Format(CDbl(-Me.lblJulioD), "##,###0.00") & ")"
        End If
        
        Me.lblAgostoD = Format(Val(GridEX1.Value(GridEX1.Columns("AgostoD").Index)), "##,###0.00")
        If CDbl(Me.lblAgostoD) < 0 Then
            Me.lblAgostoD = "(" & Format(CDbl(-Me.lblAgostoD), "##,###0.00") & ")"
        End If
        
        Me.lblSetiembreD = Format(Val(GridEX1.Value(GridEX1.Columns("SeptiembreD").Index)), "##,###0.00")
        If CDbl(Me.lblSetiembreD) < 0 Then
            Me.lblSetiembreD = "(" & Format(CDbl(-Me.lblSetiembreD), "##,###0.00") & ")"
        End If
        
        Me.lblOctubreD = Format(Val(GridEX1.Value(GridEX1.Columns("OctubreD").Index)), "##,###0.00")
        If CDbl(Me.lblOctubreD) < 0 Then
            Me.lblOctubreD = "(" & Format(CDbl(-Me.lblOctubreD), "##,###0.00") & ")"
        End If
        
        Me.lblNoviembreD = Format(Val(GridEX1.Value(GridEX1.Columns("NoviembreD").Index)), "##,###0.00")
        If CDbl(Me.lblNoviembreD) < 0 Then
            Me.lblNoviembreD = "(" & Format(CDbl(-Me.lblNoviembreD), "##,###0.00") & ")"
        End If
        
        Me.lblDiciembreD = Format(Val(GridEX1.Value(GridEX1.Columns("DiciembreD").Index)), "##,###0.00")
        If CDbl(Me.lblDiciembreD) < 0 Then
            Me.lblDiciembreD = "(" & Format(CDbl(-Me.lblDiciembreD), "##,###0.00") & ")"
        End If
        
        Me.lblCierreD = Format(Val(GridEX1.Value(GridEX1.Columns("CierreD").Index)), "##,###0.00")
        If CDbl(Me.lblCierreD) < 0 Then
            Me.lblCierreD = "(" & Format(CDbl(-Me.lblCierreD), "##,###0.00") & ")"
        End If
        
        
        Me.lblAperturaO = Format(Val(GridEX1.Value(GridEX1.Columns("AperturaO").Index)), "##,###0.00")
        If CDbl(Me.lblAperturaO) < 0 Then
            Me.lblAperturaO = "(" & Format(CDbl(-Me.lblAperturaO), "##,###0.00") & ")"
        End If
        
        Me.lblEneroO = Format(Val(GridEX1.Value(GridEX1.Columns("EneroO").Index)), "##,###0.00")
        If CDbl(Me.lblEneroO) < 0 Then
            Me.lblEneroO = "(" & Format(CDbl(-Me.lblEneroO), "##,###0.00") & ")"
        End If
        
        Me.lblFebreroO = Format(Val(GridEX1.Value(GridEX1.Columns("FebreroO").Index)), "##,###0.00")
        If CDbl(Me.lblFebreroO) < 0 Then
            Me.lblFebreroO = "(" & Format(CDbl(-Me.lblFebreroO), "##,###0.00") & ")"
        End If
        
        Me.lblMarzoO = Format(Val(GridEX1.Value(GridEX1.Columns("MarzoO").Index)), "##,###0.00")
        If CDbl(Me.lblMarzoO) < 0 Then
            Me.lblMarzoO = "(" & Format(CDbl(-Me.lblMarzoO), "##,###0.00") & ")"
        End If
        
        Me.lblAbrilO = Format(Val(GridEX1.Value(GridEX1.Columns("AbrilO").Index)), "##,###0.00")
        If CDbl(Me.lblAbrilO) < 0 Then
            Me.lblAbrilO = "(" & Format(CDbl(-Me.lblAbrilO), "##,###0.00") & ")"
        End If
        
        Me.lblMayoO = Format(Val(GridEX1.Value(GridEX1.Columns("MayoO").Index)), "##,###0.00")
        If CDbl(Me.lblMayoO) < 0 Then
            Me.lblMayoO = "(" & Format(CDbl(-Me.lblMayoO), "##,###0.00") & ")"
        End If
        
        Me.lblJunioO = Format(Val(GridEX1.Value(GridEX1.Columns("JunioO").Index)), "##,###0.00")
        If CDbl(Me.lblJunioO) < 0 Then
            Me.lblJunioO = "(" & Format(CDbl(-Me.lblJunioO), "##,###0.00") & ")"
        End If
        
        Me.lblJulioO = Format(Val(GridEX1.Value(GridEX1.Columns("JulioO").Index)), "##,###0.00")
        If CDbl(Me.lblJulioO) < 0 Then
            Me.lblJulioO = "(" & Format(CDbl(-Me.lblJulioO), "##,###0.00") & ")"
        End If
        
        Me.lblAgostoO = Format(Val(GridEX1.Value(GridEX1.Columns("AgostoO").Index)), "##,###0.00")
        If CDbl(Me.lblAgostoO) < 0 Then
            Me.lblAgostoO = "(" & Format(CDbl(-Me.lblAgostoO), "##,###0.00") & ")"
        End If
        
        Me.lblSetiembreO = Format(Val(GridEX1.Value(GridEX1.Columns("SeptiembreO").Index)), "##,###0.00")
        If CDbl(Me.lblSetiembreO) < 0 Then
            Me.lblSetiembreO = "(" & Format(CDbl(-Me.lblSetiembreO), "##,###0.00") & ")"
        End If
        
        Me.lblOctubreO = Format(Val(GridEX1.Value(GridEX1.Columns("OctubreO").Index)), "##,###0.00")
          If CDbl(Me.lblOctubreO) < 0 Then
            Me.lblOctubreO = "(" & Format(CDbl(-Me.lblOctubreO), "##,###0.00") & ")"
        End If
        
        Me.lblNoviembreO = Format(Val(GridEX1.Value(GridEX1.Columns("NoviembreO").Index)), "##,###0.00")
        If CDbl(Me.lblNoviembreO) < 0 Then
            Me.lblNoviembreO = "(" & Format(CDbl(-Me.lblNoviembreO), "##,###0.00") & ")"
        End If
        
        Me.lblDiciembreO = Format(Val(GridEX1.Value(GridEX1.Columns("DiciembreO").Index)), "##,###0.00")
          If CDbl(Me.lblDiciembreO) < 0 Then
            Me.lblDiciembreO = "(" & Format(CDbl(-Me.lblDiciembreO), "##,###0.00") & ")"
        End If
        
        Me.lblCierreO = Format(Val(GridEX1.Value(GridEX1.Columns("CierreO").Index)), "##,###0.00")
        If CDbl(Me.lblCierreO) < 0 Then
            Me.lblCierreO = "(" & Format(CDbl(-Me.lblCierreO), "##,###0.00") & ")"
        End If
        
      
        
        Me.lblSaldosAno = "SALDOS - Ano : " & Mid(GridEX1.Value(GridEX1.Columns("Ano_Periodo").Index), 1, 4) & "  Cuenta Contable : " & RTrim(GridEX1.Value(GridEX1.Columns("Cod_CtaCont").Index)) & " - " & GridEX1.Value(GridEX1.Columns("DES_CTACONT").Index)
    End If
End Sub












































Private Sub txtAnoFin_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        Me.txtPeriodoFin.SetFocus
        SelectionText Me.txtPeriodoFin
    End If
End Sub

Private Sub txtAnoInicio_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        Me.txtPeriodoInicio.SetFocus
        SelectionText Me.txtPeriodoInicio
    End If
End Sub



Private Sub txtCod_TipDoc_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then

            Set frmBusqGeneral.oParent = Me
                frmBusqGeneral.sQuery = "SELECT COD_TIPDOC AS CODIGO, DES_TIPDOC AS DESCRIPCION , DOC_SUNAT AS TIPO FROM CN_TIPOSDOCUM WHERE COD_TIPDOC LIKE '%" & Trim(txtCod_TipDoc.Text) & "%'"
                frmBusqGeneral.Cargar_Datos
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
  End If
End Sub



Private Sub txtNum_Ruc_GotFocus()
    SelectionText txtNum_Ruc
End Sub
Private Sub txtNum_Ruc_KeyPress(KeyAscii As Integer)
  txtCod_Anxo.Text = ""
  If KeyAscii = 13 Then
    BUSCARUC 1
  End If
End Sub
Private Sub BUSCARUC(Opcion As Integer)

On Error GoTo Fin
Dim STRSQL As String
Dim oTipo As New frmBusqGeneral

    STRSQL = "SELECT num_ruc as Ruc,Des_Anexo Descripcion FROM CN_AnexosContables "
    txtNum_Ruc = Trim(txtNum_Ruc)
    
    STRSQL = STRSQL & " where num_ruc like '%" & txtNum_Ruc & "%' and Cod_TipAnex ='" & IIf(txtCod_TipoOri = "VN", "C", "P") & "'"
    
    txtNum_Ruc = ""
        
    Set oTipo.oParent = Me
    
    oTipo.sQuery = STRSQL
    oTipo.Cargar_Datos
    oTipo.DGridLista.Columns(1).Width = 4350.047
    oTipo.Show 1
    If Codigo <> "" Then
      txtNum_Ruc = Trim(Codigo)
      txtDes_Anexo = Trim(Descripcion)
      
      STRSQL = "SELECT Cod_TipAnEx FROM CN_AnexosContables WHERE num_ruc = '" & txtNum_Ruc.Text & "' and Cod_TipAnex ='" & IIf(txtCod_TipoOri = "VN", "C", "P") & "'"
      txtCod_TipAnex.Text = Trim(DevuelveCampo(STRSQL, cCONNECT))
      STRSQL = "SELECT Cod_Anxo FROM CN_AnexosContables WHERE num_ruc = '" & txtNum_Ruc.Text & "' and Cod_TipAnex ='" & IIf(txtCod_TipoOri = "VN", "C", "P") & "'"
      txtCod_Anxo.Text = Trim(DevuelveCampo(STRSQL, cCONNECT))
      
      Me.txtAnoInicio.SetFocus
    End If
    Set oTipo = Nothing
    
Exit Sub
Resume
Fin:
    MsgBox err.Description & ", No se puede Continuar", vbExclamation + vbOKOnly, _
    "Búsqueda (" & Opcion & ")"
End Sub
Public Sub Buscar()
On Error GoTo Err_Buscar
    
STRSQL = "EXEC CN_SM_PAGOS_REALIZADOS_ANEXO  '" & Me.txtCod_TipAnex & "','" & _
            Me.txtCod_Anxo & "','" & _
            Me.txtAnoInicio & "','" & _
            Me.txtPeriodoInicio & "','" & _
            Me.txtAnoFin & "','" & _
            Me.txtPeriodoFin & "','" & _
            Me.txtCod_TipoOri & "','" & _
            Me.txtCorrelativo & "'"

Set GridEX1.ADORecordset = CargarRecordSetDesconectado(STRSQL, cCONNECT)
GridEX1.ColumnHeaderHeight = 500
GridEX1.Columns("Ano_Periodo").Caption = "Ano Periodo"
GridEX1.Columns("Ano_Periodo").Width = 710
GridEX1.Columns("Diario_Asiento").Caption = "Diario Asiento"
GridEX1.Columns("Diario_Asiento").Width = 845
GridEX1.Columns("Secuencia").Caption = "Sec"
GridEX1.Columns("Secuencia").Width = 200
GridEX1.Columns("Fec_Transaccion").Caption = "Fec. Transaccion"
GridEX1.Columns("Fec_Transaccion").Width = 1000
GridEX1.Columns("Cod_CtaCont").Caption = "Cod. Cta Ctble"
GridEX1.Columns("Cod_CtaCont").Width = 0
GridEX1.Columns("DES_CTACONT").Caption = "Des. Cta Ctble"
GridEX1.Columns("DES_CTACONT").Width = 700
GridEX1.Columns("Imp_Debe_Soles").Caption = "Imp. Debe Soles"
GridEX1.Columns("Imp_Debe_Soles").Width = 1100
GridEX1.Columns("Imp_Debe_Soles").Format = "##,###0.00"
GridEX1.Columns("Imp_Haber_Soles").Caption = "Imp. Haber Soles"
GridEX1.Columns("Imp_Haber_Soles").Width = 1100
GridEX1.Columns("Imp_Haber_Soles").Format = "##,###0.00"
GridEX1.Columns("Imp_Debe_Dolares").Caption = "Imp. Debe Dolares"
GridEX1.Columns("Imp_Debe_Dolares").Width = 1100
GridEX1.Columns("Imp_Debe_Dolares").Format = "##,###0.00"
GridEX1.Columns("Imp_Haber_Dolares").Caption = "Imp. Haber Dolares"
GridEX1.Columns("Imp_Haber_Dolares").Width = 1100
GridEX1.Columns("Imp_Haber_Dolares").Format = "##,###0.00"
GridEX1.Columns("Imp_Otros").Caption = "Imp. Otros"
GridEX1.Columns("Imp_Otros").Width = 1100
GridEX1.Columns("Imp_Otros").Format = "##,###0.00"


GridEX1.Columns("Cod_TipDoc").Caption = "Cod.Tip Doc"
GridEX1.Columns("Cod_TipDoc").Width = 400
GridEX1.Columns("Ser_Docum").Caption = "Ser. Doc"
GridEX1.Columns("Ser_Docum").Width = 400


GridEX1.Columns("Num_Docum").Caption = "Num. Documento"
GridEX1.Columns("Num_Docum").Width = 1300

GridEX1.Columns("Fec_VenDoc").Caption = "Fec. Vencimiento"
GridEX1.Columns("Fec_VenDoc").Width = 1000

GridEX1.Columns("Fec_Creacion").Caption = "Fec. Creacion"
GridEX1.Columns("Fec_Creacion").Width = 1000


GridEX1.Columns("Fec_UltModificacion").Caption = "Fec.Ult Mod"
GridEX1.Columns("Fec_UltModificacion").Width = 1000

GridEX1.Columns("Num_Transaccion").Caption = "Num. Transaccion"
GridEX1.Columns("Num_Transaccion").Width = 1000

GridEX1.Columns("Cod_TipDoc_Aso").Caption = "Cod.TipDoc. Asociado"
GridEX1.Columns("Cod_TipDoc_Aso").Width = 1000


GridEX1.Columns("Des_TipDoc").Caption = "Des.Tipo Doc."
GridEX1.Columns("Des_TipDoc").Width = 1400

'GridEX1.Columns("Ser_Docum_Aso").Caption = "Ser.Doc. Aso"
GridEX1.Columns("Fec_EmiDoc_Aso").Width = 0
GridEX1.Columns("FEC_VENDDOC_Aso").Width = 0
GridEX1.Columns("Imp_Total_Aso").Width = 0
GridEX1.Columns("Cod_TipoOri").Width = 0
GridEX1.Columns("Num_Corre").Caption = "Num. Correlativo"
GridEX1.Columns("Num_Corre").Width = 2000







                                        
                                        
                                        
                                        
                                        

GridEX1.FrozenColumns = 4
GridEX1.Columns("Cod_TipDoc_Aso").Width = 0
GridEX1.Columns("Ser_Docum_Aso").Width = 0
GridEX1.Columns("Num_Docum_Aso").Width = 0
GridEX1.Columns("Analisis_Aso").Width = 0
GridEX1.Columns("Anexo_Aso").Width = 0
GridEX1.Columns("DES_ANEXO").Width = 0
GridEX1.Columns("Moneda_Docum_Aso").Width = 0
GridEX1.Columns("CHEQUE").Width = 0
GridEX1.Columns("Observaciones").Width = 0
GridEX1.Columns("Fec_Conciliacion").Width = 0
GridEX1.Columns("COD_MONEDA_TESORERIA").Width = 0
GridEX1.Columns("BENEFICIARIO").Width = 0
GridEX1.Columns("IMPORTE_TESORERIA").Width = 0



GridEX1.Columns("EneroS").Width = 0
GridEX1.Columns("FebreroS").Width = 0
GridEX1.Columns("MarzoS").Width = 0
GridEX1.Columns("AbrilS").Width = 0
GridEX1.Columns("MayoS").Width = 0
GridEX1.Columns("JunioS").Width = 0
GridEX1.Columns("JulioS").Width = 0
GridEX1.Columns("AgostoS").Width = 0
GridEX1.Columns("SeptiembreS").Width = 0
GridEX1.Columns("OctubreS").Width = 0
GridEX1.Columns("NoviembreS").Width = 0
GridEX1.Columns("DiciembreS").Width = 0

GridEX1.Columns("EneroD").Width = 0
GridEX1.Columns("FebreroD").Width = 0
GridEX1.Columns("MarzoD").Width = 0
GridEX1.Columns("AbrilD").Width = 0
GridEX1.Columns("MayoD").Width = 0
GridEX1.Columns("JunioD").Width = 0
GridEX1.Columns("JulioD").Width = 0
GridEX1.Columns("AgostoD").Width = 0
GridEX1.Columns("SeptiembreD").Width = 0
GridEX1.Columns("OctubreD").Width = 0
GridEX1.Columns("NoviembreD").Width = 0
GridEX1.Columns("DiciembreD").Width = 0

GridEX1.Columns("EneroO").Width = 0
GridEX1.Columns("FebreroO").Width = 0
GridEX1.Columns("MarzoO").Width = 0
GridEX1.Columns("AbrilO").Width = 0
GridEX1.Columns("MayoO").Width = 0
GridEX1.Columns("JunioO").Width = 0
GridEX1.Columns("JulioO").Width = 0
GridEX1.Columns("AgostoO").Width = 0
GridEX1.Columns("SeptiembreO").Width = 0
GridEX1.Columns("OctubreO").Width = 0
GridEX1.Columns("NoviembreO").Width = 0
GridEX1.Columns("DiciembreO").Width = 0

GridEX1.Columns("AperturaS").Width = 0
GridEX1.Columns("AperturaD").Width = 0
GridEX1.Columns("AperturaO").Width = 0

GridEX1.Columns("CierreS").Width = 0
GridEX1.Columns("CierreD").Width = 0
GridEX1.Columns("CierreO").Width = 0




GridEX1.SetFocus


  
Exit Sub
Err_Buscar:
    MsgBox err.Description, vbCritical + vbOKOnly, "Stock Pre Saldos"
End Sub

Sub MUESTRA_TIPO_ORIGEN(Tipo As Integer)
Dim STRSQL As String
    Select Case Tipo
        Case 1:
                STRSQL = "SELECT DES_TIPOORI from CN_TIPO_ORIGEN where COD_TIPOORI = '" & txtCod_TipoOri.Text & "'"
                txtDes_TipoOri.Text = Trim(DevuelveCampo(STRSQL, cCONNECT))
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
                
                oTipo.Cargar_Datos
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

Sub Busca_Anexo(Tipo As Integer, Ubic As Integer)
Dim STRSQL As String
Dim iLen As Integer
    Select Case Tipo
        Case 1:
                If Ubic = 1 Then
                    STRSQL = "SELECT MIN(DATALENGTH(COD_ANXO)) FROM CN_AnexosContables"
                    iLen = Trim(DevuelveCampo(STRSQL, cCONNECT))
                    
                    txtCod_Anxo.Text = Right(Repl("0", iLen) & txtCod_Anxo, iLen)
                    
                     
                     STRSQL = "SELECT Des_Anexo FROM CN_AnexosContables WHERE Cod_TipAnEX = '" & txtCod_TipAnex.Text & "' AND Cod_Anxo = '" & txtCod_Anxo.Text & "'"
                     txtDes_Anexo.Text = Trim(DevuelveCampo(STRSQL, cCONNECT))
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
                oTipo.Cargar_Datos
                oTipo.Top = txtDes_Anexo.Top + txtDes_Anexo.Height
                oTipo.Left = txtDes_Anexo.Left
                oTipo.DGridLista.Columns(1).Width = 4800
                oTipo.Show 1
                If Codigo <> "" Then
                    If Ubic = 1 Then
                        txtCod_Anxo.Text = Trim(Codigo)
                        txtDes_Anexo.Text = Trim(Descripcion)
                        STRSQL = "SELECT num_ruc FROM CN_AnexosContables WHERE Cod_TipAnEX = '" & txtCod_TipAnex.Text & "' AND Cod_Anxo = '" & txtCod_Anxo.Text & "'"
                        txtNum_Ruc = Trim(DevuelveCampo(STRSQL, cCONNECT))

                        Me.txtAnoInicio.SetFocus
                        SelectionText Me.txtAnoInicio
                    Else
                    End If
                End If
                Set oTipo = Nothing
                Set Rs = Nothing
                
    End Select
    
End Sub

Private Sub txtPeriodoFin_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        Me.funcBuscar.SetFocus
    End If
End Sub

Private Sub txtPeriodoInicio_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        Me.txtAnoFin.SetFocus
        SelectionText Me.txtAnoFin
    End If

End Sub
