VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{71ED96E1-5967-46DB-BB10-BD36D6EC1412}#1.0#0"; "mantenimientos.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Begin VB.Form FrmPlanContable 
   Caption         =   "Mantenimiento Plan Contable"
   ClientHeight    =   10455
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   12165
   LinkTopic       =   "Form1"
   ScaleHeight     =   10455
   ScaleWidth      =   12165
   StartUpPosition =   2  'CenterScreen
   Begin FunctionsButtons.FunctButt FunctButt2 
      Height          =   675
      Left            =   -120
      TabIndex        =   135
      Top             =   9680
      Width           =   1245
      _ExtentX        =   2196
      _ExtentY        =   1191
      Custom          =   "0~0~SALIR~Verdadero~Verdadero~&Salir~0~0~4~~0~Verdadero~Falso~&Salir~"
      Orientacion     =   0
      Style           =   1
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1200
      ControlHeigth   =   650
      ControlSeparator=   0
   End
   Begin VB.Frame fraCierre 
      Caption         =   "Cierre Mensual"
      Height          =   1815
      Left            =   4920
      TabIndex        =   130
      Top             =   7080
      Visible         =   0   'False
      Width           =   3255
      Begin VB.CheckBox chkControlCierre 
         Caption         =   "Permitir Cerrar Cuenta Mensualmente"
         Height          =   375
         Left            =   120
         TabIndex        =   131
         Top             =   480
         Width           =   3015
      End
      Begin FunctionsButtons.FunctButt acbOkCancel 
         Height          =   525
         Left            =   480
         TabIndex        =   132
         Top             =   960
         Width           =   2325
         _ExtentX        =   4101
         _ExtentY        =   926
         Custom          =   $"FrmPlanContable.frx":0000
         Orientacion     =   0
         Style           =   1
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1100
         ControlHeigth   =   500
         ControlSeparator=   80
      End
   End
   Begin VB.TextBox txtDesCuentaAnioAnterior 
      Enabled         =   0   'False
      Height          =   315
      Left            =   8880
      TabIndex        =   127
      Top             =   4080
      Width           =   2895
   End
   Begin VB.TextBox txtCodLinBalance 
      BackColor       =   &H00FFFFFF&
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   7680
      MaxLength       =   14
      TabIndex        =   29
      Top             =   7770
      Width           =   465
   End
   Begin VB.TextBox txtDesLinBalance 
      BackColor       =   &H00FFFFFF&
      Height          =   315
      Left            =   8160
      TabIndex        =   120
      Top             =   7770
      Width           =   2265
   End
   Begin VB.TextBox txtCodBalance 
      BackColor       =   &H00FFFFFF&
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   4140
      MaxLength       =   14
      TabIndex        =   28
      Top             =   7770
      Width           =   465
   End
   Begin VB.TextBox txtDesBalance 
      BackColor       =   &H00FFFFFF&
      Height          =   315
      Left            =   4620
      TabIndex        =   117
      Top             =   7770
      Width           =   2415
   End
   Begin VB.CheckBox chkFlg_CtaCont_Resultados 
      Caption         =   "CTA. CONT. RESULTADO"
      Enabled         =   0   'False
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
      Left            =   4200
      TabIndex        =   109
      Top             =   8100
      Width           =   2235
   End
   Begin Mantenimientos.MantFunc MantFunc1 
      Height          =   615
      Left            =   0
      TabIndex        =   30
      Top             =   8400
      Width           =   3570
      _ExtentX        =   6297
      _ExtentY        =   953
      Custom          =   $"FrmPlanContable.frx":009C
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
   End
   Begin GridEX20.GridEX gexPlan 
      Height          =   1995
      Left            =   0
      TabIndex        =   99
      Top             =   630
      Width           =   12120
      _ExtentX        =   21378
      _ExtentY        =   3519
      Version         =   "2.0"
      AutomaticSort   =   -1  'True
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      AllowEdit       =   0   'False
      GroupByBoxVisible=   0   'False
      BackColorBkg    =   -2147483624
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      FormatStylesCount=   7
      FormatStyle(1)  =   "FrmPlanContable.frx":0254
      FormatStyle(2)  =   "FrmPlanContable.frx":038C
      FormatStyle(3)  =   "FrmPlanContable.frx":043C
      FormatStyle(4)  =   "FrmPlanContable.frx":04F0
      FormatStyle(5)  =   "FrmPlanContable.frx":05C8
      FormatStyle(6)  =   "FrmPlanContable.frx":0680
      FormatStyle(7)  =   "FrmPlanContable.frx":0760
      ImageCount      =   0
      PrinterProperties=   "FrmPlanContable.frx":0780
   End
   Begin VB.Frame Fradetalle 
      Appearance      =   0  'Flat
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   4875
      Left            =   0
      TabIndex        =   35
      Tag             =   "Detail"
      Top             =   2580
      Width           =   12120
      Begin VB.Frame fraDistribucion 
         Height          =   1815
         Left            =   5280
         TabIndex        =   123
         Top             =   2760
         Width           =   2775
         Begin VB.CommandButton btnImprimir 
            Caption         =   "Imprimir"
            Height          =   375
            Left            =   960
            TabIndex        =   126
            Top             =   1080
            Width           =   1095
         End
         Begin VB.TextBox txtAnio 
            Height          =   285
            Left            =   1080
            MaxLength       =   4
            TabIndex        =   125
            Top             =   530
            Width           =   855
         End
         Begin VB.Label Label10 
            Caption         =   "Año:"
            Height          =   255
            Left            =   480
            TabIndex        =   124
            Top             =   600
            Width           =   495
         End
      End
      Begin VB.Frame fraResultadoFunct 
         Caption         =   "Resultado por Funcion"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   705
         Left            =   7560
         TabIndex        =   142
         Top             =   3960
         Width           =   2205
         Begin VB.OptionButton optNoResultadoFunct 
            Caption         =   "No"
            Height          =   195
            Left            =   120
            TabIndex        =   144
            Top             =   465
            Value           =   -1  'True
            Width           =   510
         End
         Begin VB.OptionButton optSiResultadoFunct 
            Caption         =   "Si"
            Height          =   195
            Left            =   120
            TabIndex        =   143
            Top             =   240
            Width           =   540
         End
      End
      Begin VB.Frame fraResultadoNatur 
         Caption         =   "Resultado por Naturaleza"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   705
         Left            =   5040
         TabIndex        =   139
         Top             =   3960
         Width           =   2415
         Begin VB.OptionButton optNoResultadoNatur 
            Caption         =   "No"
            Height          =   195
            Left            =   120
            TabIndex        =   141
            Top             =   435
            Value           =   -1  'True
            Width           =   540
         End
         Begin VB.OptionButton optSiResultadoNatur 
            Caption         =   "Si"
            Height          =   195
            Left            =   120
            TabIndex        =   140
            Top             =   210
            Width           =   540
         End
      End
      Begin VB.Frame fraCtaCorrDocDiv 
         Caption         =   "Cta.Corr.Doc.Div"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   705
         Left            =   3600
         TabIndex        =   136
         Top             =   1995
         Width           =   1455
         Begin VB.OptionButton optSiCtaCorDocDiv 
            Caption         =   "Si"
            Height          =   195
            Left            =   120
            TabIndex        =   138
            Top             =   210
            Width           =   540
         End
         Begin VB.OptionButton optNoCtaCorDocDiv 
            Caption         =   "No"
            Height          =   195
            Left            =   120
            TabIndex        =   137
            Top             =   435
            Value           =   -1  'True
            Width           =   510
         End
      End
      Begin VB.TextBox txtDes_TipOrigen 
         Height          =   330
         Left            =   8160
         TabIndex        =   133
         Top             =   795
         Width           =   3615
      End
      Begin VB.TextBox txtCod_TipOrigen 
         Height          =   330
         Left            =   7800
         TabIndex        =   7
         Top             =   795
         Width           =   345
      End
      Begin VB.TextBox txtCodCuentaAnioAnterior 
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   7560
         MaxLength       =   14
         TabIndex        =   12
         Top             =   1480
         Width           =   1275
      End
      Begin VB.TextBox txtdes_area 
         Enabled         =   0   'False
         Height          =   330
         Left            =   8160
         TabIndex        =   121
         Top             =   1125
         Width           =   3615
      End
      Begin VB.TextBox txtcod_area 
         Height          =   330
         Left            =   7800
         TabIndex        =   9
         Top             =   1125
         Width           =   345
      End
      Begin VB.TextBox txtCod_SubNaturaleza 
         Height          =   330
         Left            =   7800
         TabIndex        =   5
         Top             =   480
         Width           =   345
      End
      Begin VB.TextBox txtCod_Moneda 
         Height          =   285
         Left            =   1695
         TabIndex        =   8
         Top             =   1125
         Width           =   465
      End
      Begin VB.TextBox TxtNivel 
         Alignment       =   1  'Right Justify
         Enabled         =   0   'False
         Height          =   300
         Left            =   6360
         TabIndex        =   11
         Top             =   1500
         Width           =   465
      End
      Begin VB.TextBox TxtTipo_Orden 
         Height          =   300
         Left            =   1680
         TabIndex        =   4
         Top             =   465
         Width           =   465
      End
      Begin VB.Frame fra1 
         Caption         =   "Distribución Porcentual Costo Confección"
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   975
         Left            =   1110
         TabIndex        =   94
         Top             =   3810
         Width           =   3675
         Begin VB.TextBox txtcalidad 
            Alignment       =   1  'Right Justify
            Height          =   285
            Left            =   2205
            TabIndex        =   21
            Text            =   "0"
            Top             =   585
            Width           =   720
         End
         Begin VB.TextBox txtacabados 
            Alignment       =   1  'Right Justify
            Height          =   285
            Left            =   2205
            TabIndex        =   19
            Text            =   "0"
            Top             =   225
            Width           =   720
         End
         Begin VB.TextBox txtcostura 
            Alignment       =   1  'Right Justify
            Height          =   285
            Left            =   660
            TabIndex        =   20
            Text            =   "0"
            Top             =   600
            Width           =   645
         End
         Begin VB.TextBox txtcorte 
            Alignment       =   1  'Right Justify
            Height          =   285
            Left            =   660
            TabIndex        =   18
            Text            =   "0"
            Top             =   240
            Width           =   645
         End
         Begin VB.Label lblCod_Item 
            AutoSize        =   -1  'True
            Caption         =   "C.Calidad:"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   210
            Index           =   13
            Left            =   1400
            TabIndex        =   98
            Tag             =   "Hilado :"
            Top             =   630
            Width           =   720
         End
         Begin VB.Label lblCod_Item 
            AutoSize        =   -1  'True
            Caption         =   "Acabados:"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   210
            Index           =   12
            Left            =   1400
            TabIndex        =   97
            Tag             =   "Hilado :"
            Top             =   315
            Width           =   795
         End
         Begin VB.Label lblCod_Item 
            AutoSize        =   -1  'True
            Caption         =   "Costura:"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   210
            Index           =   11
            Left            =   50
            TabIndex        =   96
            Tag             =   "Hilado :"
            Top             =   630
            Width           =   615
         End
         Begin VB.Label lblCod_Item 
            AutoSize        =   -1  'True
            Caption         =   "Corte:"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   210
            Index           =   10
            Left            =   50
            TabIndex        =   95
            Tag             =   "Hilado :"
            Top             =   315
            Width           =   435
         End
      End
      Begin VB.Frame FraCentroCosto 
         Caption         =   "Centro Costo"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1035
         Left            =   120
         TabIndex        =   82
         Top             =   2745
         Width           =   4665
         Begin VB.OptionButton OptCentro_Costo_No 
            Caption         =   "No"
            Height          =   195
            Left            =   210
            TabIndex        =   101
            Top             =   555
            Value           =   -1  'True
            Width           =   540
         End
         Begin VB.OptionButton OptCentro_Costo_Si 
            Caption         =   "Si"
            Height          =   195
            Left            =   210
            TabIndex        =   100
            Top             =   285
            Width           =   540
         End
         Begin VB.Frame fraSolicitaCenCosto 
            Height          =   855
            Left            =   1335
            TabIndex        =   83
            Top             =   120
            Width           =   3000
            Begin VB.CommandButton cmdCenCosto 
               Caption         =   "..."
               Enabled         =   0   'False
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   300
               Left            =   2580
               TabIndex        =   108
               Top             =   180
               Width           =   345
            End
            Begin VB.TextBox txtCod_CenCosto 
               Height          =   300
               Left            =   1110
               TabIndex        =   15
               Top             =   180
               Width           =   1425
            End
            Begin VB.TextBox txtDes_CenCosto 
               Enabled         =   0   'False
               Height          =   330
               Left            =   75
               TabIndex        =   84
               Top             =   495
               Width           =   2850
            End
            Begin VB.Label Label7 
               AutoSize        =   -1  'True
               Caption         =   "Centro Costo:"
               Height          =   195
               Left            =   90
               TabIndex        =   85
               Top             =   240
               Width           =   960
            End
         End
      End
      Begin VB.TextBox txtCod_Naturaleza 
         Enabled         =   0   'False
         Height          =   300
         Left            =   1695
         TabIndex        =   6
         Top             =   795
         Width           =   1305
      End
      Begin VB.TextBox txtDes_Cuenta 
         Enabled         =   0   'False
         Height          =   315
         Left            =   3450
         TabIndex        =   81
         Top             =   150
         Width           =   8355
      End
      Begin VB.TextBox TxtDes_Naturaleza 
         Enabled         =   0   'False
         Height          =   330
         Left            =   3450
         TabIndex        =   80
         Top             =   795
         Width           =   2445
      End
      Begin VB.CommandButton CmdNaturaleza 
         Caption         =   "..."
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   300
         Left            =   3090
         TabIndex        =   79
         Top             =   795
         Width           =   345
      End
      Begin VB.TextBox txtCod_Cuenta 
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   1695
         MaxLength       =   14
         TabIndex        =   3
         Top             =   150
         Width           =   1755
      End
      Begin VB.TextBox TxtDes_Orden 
         Enabled         =   0   'False
         Height          =   300
         Left            =   3450
         TabIndex        =   78
         Top             =   465
         Width           =   2445
      End
      Begin VB.Frame FraAnalitica 
         Caption         =   "Anexo"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   705
         Left            =   1320
         TabIndex        =   75
         Top             =   1995
         Width           =   855
         Begin VB.OptionButton OptAna_No 
            Caption         =   "No"
            Height          =   195
            Left            =   120
            TabIndex        =   77
            Top             =   435
            Value           =   -1  'True
            Width           =   510
         End
         Begin VB.OptionButton OptAna_Si 
            Caption         =   "Si"
            Height          =   195
            Left            =   120
            TabIndex        =   76
            Top             =   210
            Width           =   540
         End
      End
      Begin VB.TextBox TxtCod_CuentaSuperior 
         BackColor       =   &H80000009&
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   1695
         MaxLength       =   14
         TabIndex        =   10
         Top             =   1425
         Width           =   1200
      End
      Begin VB.Frame FraDocumento 
         Caption         =   "Documento"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   705
         Left            =   120
         TabIndex        =   72
         Top             =   1995
         Width           =   1215
         Begin VB.OptionButton OptDocum_Si 
            Caption         =   "Si"
            Height          =   195
            Left            =   120
            TabIndex        =   74
            Top             =   210
            Width           =   540
         End
         Begin VB.OptionButton OptDocum_No 
            Caption         =   "No"
            Height          =   195
            Left            =   120
            TabIndex        =   73
            Top             =   435
            Value           =   -1  'True
            Width           =   540
         End
      End
      Begin VB.Frame FraCtaAutomatica 
         Caption         =   "Cta.Relacionada"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1005
         Left            =   5040
         TabIndex        =   64
         Top             =   1740
         Width           =   6960
         Begin VB.OptionButton OptCta_Automatica_No 
            Caption         =   "No"
            Height          =   195
            Left            =   195
            TabIndex        =   71
            Top             =   630
            Value           =   -1  'True
            Width           =   540
         End
         Begin VB.OptionButton OptCta_Automatica_Si 
            Caption         =   "Si"
            Height          =   195
            Left            =   195
            TabIndex        =   70
            Top             =   345
            Width           =   540
         End
         Begin VB.Frame FraCta_AutoData 
            Enabled         =   0   'False
            Height          =   795
            Left            =   840
            TabIndex        =   65
            Top             =   165
            Width           =   6000
            Begin VB.TextBox TxtCod_CtaContHaber 
               Height          =   285
               Left            =   1380
               TabIndex        =   14
               Top             =   465
               Width           =   1365
            End
            Begin VB.TextBox TxtCod_CtaContDebe 
               Height          =   285
               Left            =   1380
               TabIndex        =   13
               Top             =   165
               Width           =   1365
            End
            Begin VB.TextBox txtDes_CtaCont_Debe 
               Height          =   285
               Left            =   2745
               TabIndex        =   67
               Top             =   165
               Width           =   3195
            End
            Begin VB.TextBox txtDes_CtaCont_Haber 
               Height          =   285
               Left            =   2745
               TabIndex        =   66
               Top             =   465
               Width           =   3195
            End
            Begin VB.Label lblCod_Item 
               AutoSize        =   -1  'True
               Caption         =   "Cta. Cont. Haber:"
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   210
               Index           =   3
               Left            =   135
               TabIndex        =   69
               Tag             =   "Hilado :"
               Top             =   495
               Width           =   1230
            End
            Begin VB.Label lblCod_Item 
               AutoSize        =   -1  'True
               Caption         =   "Cta. Cont. Debe:"
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   210
               Index           =   2
               Left            =   135
               TabIndex        =   68
               Tag             =   "Hilado :"
               Top             =   195
               Width           =   1170
            End
         End
      End
      Begin VB.CommandButton CmdTipOrden 
         Caption         =   "..."
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   300
         Left            =   3090
         TabIndex        =   63
         Top             =   465
         Width           =   345
      End
      Begin VB.CommandButton CmdCtaAsociada 
         Caption         =   "..."
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   300
         Left            =   3090
         TabIndex        =   62
         Top             =   1425
         Width           =   345
      End
      Begin VB.TextBox TxtDesCtaSuperior 
         Enabled         =   0   'False
         Height          =   300
         Left            =   3450
         TabIndex        =   61
         Top             =   1425
         Width           =   2400
      End
      Begin VB.TextBox txtNom_Moneda 
         Height          =   285
         Left            =   3450
         TabIndex        =   60
         Top             =   1125
         Width           =   1680
      End
      Begin VB.CommandButton cmdCod_Moneda 
         Caption         =   "..."
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   300
         Left            =   3090
         TabIndex        =   59
         Top             =   1125
         Width           =   345
      End
      Begin VB.Frame fraCtaCorrDoc 
         Caption         =   "Cta.Corr.Docum"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   705
         Left            =   2160
         TabIndex        =   56
         Top             =   1995
         Width           =   1485
         Begin VB.OptionButton optSICtaCteDoc 
            Caption         =   "Si"
            Height          =   195
            Left            =   120
            TabIndex        =   58
            Top             =   240
            Width           =   540
         End
         Begin VB.OptionButton optNOCtaCteDoc 
            Caption         =   "No"
            Height          =   195
            Left            =   120
            TabIndex        =   57
            Top             =   465
            Value           =   -1  'True
            Width           =   510
         End
      End
      Begin VB.Frame FraAjuste 
         Caption         =   "Ajuste"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1020
         Left            =   3720
         TabIndex        =   48
         Top             =   6840
         Width           =   7050
         Begin VB.OptionButton OptAjuste_Si 
            Caption         =   "Si"
            Height          =   195
            Left            =   165
            TabIndex        =   55
            Top             =   465
            Width           =   540
         End
         Begin VB.OptionButton OptAjuste_No 
            Caption         =   "No"
            Height          =   195
            Left            =   165
            TabIndex        =   54
            Top             =   735
            Value           =   -1  'True
            Width           =   540
         End
         Begin VB.Frame FraAjuste_Data 
            Enabled         =   0   'False
            Height          =   855
            Left            =   870
            TabIndex        =   49
            Top             =   120
            Width           =   6015
            Begin VB.TextBox TxtCta_Cierre 
               Height          =   285
               Left            =   4005
               TabIndex        =   25
               Top             =   525
               Width           =   1320
            End
            Begin VB.TextBox TxtCtaProvision 
               Height          =   285
               Left            =   4005
               TabIndex        =   23
               Top             =   225
               Width           =   1320
            End
            Begin VB.TextBox TxtCta_Enlace 
               Height          =   285
               Left            =   1380
               TabIndex        =   24
               Top             =   525
               Width           =   1245
            End
            Begin VB.TextBox TxtCtaResultado 
               Height          =   285
               Left            =   1380
               TabIndex        =   22
               Top             =   225
               Width           =   1245
            End
            Begin VB.Label lblCod_Item 
               AutoSize        =   -1  'True
               Caption         =   "Cta. Cierre :"
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   210
               Index           =   9
               Left            =   2850
               TabIndex        =   53
               Tag             =   "Hilado :"
               Top             =   562
               Width           =   855
            End
            Begin VB.Label lblCod_Item 
               AutoSize        =   -1  'True
               Caption         =   "Cta. Provision :"
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   210
               Index           =   8
               Left            =   2850
               TabIndex        =   52
               Tag             =   "Hilado :"
               Top             =   262
               Width           =   1080
            End
            Begin VB.Label lblCod_Item 
               AutoSize        =   -1  'True
               Caption         =   "Cta. Enlace :"
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   210
               Index           =   7
               Left            =   120
               TabIndex        =   51
               Tag             =   "Hilado :"
               Top             =   562
               Width           =   900
            End
            Begin VB.Label lblCod_Item 
               AutoSize        =   -1  'True
               Caption         =   "Cta. Resultado :"
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   210
               Index           =   6
               Left            =   120
               TabIndex        =   50
               Tag             =   "Hilado :"
               Top             =   262
               Width           =   1140
            End
         End
      End
      Begin VB.TextBox txtDes_SubNaturaleza 
         Enabled         =   0   'False
         Height          =   330
         Left            =   8160
         TabIndex        =   47
         Top             =   480
         Width           =   3615
      End
      Begin VB.Frame fraAjusteDifCam 
         Caption         =   "Ajuste por diferencia de cambio"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1035
         Left            =   5040
         TabIndex        =   39
         Top             =   2760
         Width           =   7065
         Begin VB.OptionButton optAjuDifCambioSi 
            Caption         =   "Si"
            Height          =   195
            Left            =   180
            TabIndex        =   46
            Top             =   330
            Width           =   540
         End
         Begin VB.OptionButton optAjuDifCambioNo 
            Caption         =   "No"
            Height          =   195
            Left            =   180
            TabIndex        =   45
            Top             =   630
            Value           =   -1  'True
            Width           =   540
         End
         Begin VB.Frame fraAjusteDifCaData 
            Height          =   795
            Left            =   870
            TabIndex        =   40
            Top             =   180
            Width           =   6015
            Begin VB.TextBox txtDes_CtaCont_HaberAXDC 
               Height          =   285
               Left            =   2700
               TabIndex        =   42
               Top             =   450
               Width           =   3195
            End
            Begin VB.TextBox txtDes_CtaCont_DebeAXDC 
               Height          =   285
               Left            =   2700
               TabIndex        =   41
               Top             =   150
               Width           =   3195
            End
            Begin VB.TextBox TxtCod_CtaContDebeAXDC 
               Height          =   285
               Left            =   1440
               TabIndex        =   16
               Top             =   150
               Width           =   1245
            End
            Begin VB.TextBox TxtCod_CtaContHaberAXDC 
               Height          =   285
               Left            =   1440
               TabIndex        =   17
               Top             =   450
               Width           =   1245
            End
            Begin VB.Label lblCod_Item 
               AutoSize        =   -1  'True
               Caption         =   "Cta. Cont. Debe:"
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   210
               Index           =   4
               Left            =   120
               TabIndex        =   44
               Tag             =   "Hilado :"
               Top             =   180
               Width           =   1170
            End
            Begin VB.Label lblCod_Item 
               AutoSize        =   -1  'True
               Caption         =   "Cta. Cont. Haber:"
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   210
               Index           =   5
               Left            =   120
               TabIndex        =   43
               Tag             =   "Hilado :"
               Top             =   480
               Width           =   1230
            End
         End
      End
      Begin VB.Frame fraAnaliticaX 
         Caption         =   "Analitica"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   975
         Left            =   120
         TabIndex        =   36
         Top             =   3810
         Width           =   945
         Begin VB.OptionButton optAnaliticaNo 
            Caption         =   "No"
            Height          =   195
            Left            =   240
            TabIndex        =   38
            Top             =   585
            Value           =   -1  'True
            Width           =   540
         End
         Begin VB.OptionButton optAnaliticaSi 
            Caption         =   "Si"
            Height          =   195
            Left            =   240
            TabIndex        =   37
            Top             =   360
            Width           =   540
         End
      End
      Begin VB.Label Label13 
         Caption         =   "Origen - Analisis"
         Height          =   255
         Left            =   6240
         TabIndex        =   134
         Top             =   890
         Width           =   1455
      End
      Begin VB.Label Label12 
         Caption         =   "Cta Año Anterior"
         Height          =   495
         Left            =   6960
         TabIndex        =   129
         Top             =   1380
         Width           =   735
      End
      Begin VB.Label Label9 
         Caption         =   "Tipo de Costo:"
         Height          =   255
         Left            =   6240
         TabIndex        =   122
         Top             =   1155
         Width           =   1050
      End
      Begin VB.Label lblCod_Item 
         AutoSize        =   -1  'True
         Caption         =   "Cuenta:"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   210
         Index           =   0
         Left            =   165
         TabIndex        =   93
         Tag             =   "Hilado :"
         Top             =   262
         Width           =   555
      End
      Begin VB.Label Label11 
         AutoSize        =   -1  'True
         Caption         =   "Naturaleza:"
         Height          =   195
         Left            =   165
         TabIndex        =   92
         Top             =   855
         Width           =   810
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         Caption         =   "Tipo Orden :"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   210
         Left            =   180
         TabIndex        =   91
         Top             =   510
         Width           =   885
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         Caption         =   "Nivel :"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   210
         Left            =   5880
         TabIndex        =   90
         Top             =   1545
         Width           =   435
      End
      Begin VB.Label lblCod_Item 
         AutoSize        =   -1  'True
         Caption         =   "Cuenta Superior:"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   210
         Index           =   1
         Left            =   165
         TabIndex        =   89
         Top             =   1470
         Width           =   1215
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Moneda Asociada"
         Height          =   195
         Left            =   165
         TabIndex        =   88
         Top             =   1170
         Width           =   1290
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         Caption         =   "Definir si la Cuenta Contable Requiere:"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   -1  'True
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   210
         Left            =   195
         TabIndex        =   87
         Top             =   1800
         Width           =   3165
      End
      Begin VB.Label Label8 
         Caption         =   "Corriente/ No Corriente"
         Height          =   390
         Left            =   6240
         TabIndex        =   86
         Top             =   480
         Width           =   930
      End
   End
   Begin VB.Frame Frame2 
      Appearance      =   0  'Flat
      Caption         =   "Argumentos de Búsqueda"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   600
      Left            =   0
      TabIndex        =   31
      Top             =   0
      Width           =   12030
      Begin VB.TextBox txtCuenta 
         Height          =   285
         Left            =   3450
         TabIndex        =   0
         Top             =   210
         Width           =   1290
      End
      Begin VB.TextBox txtCuentaDes 
         Height          =   285
         Left            =   4740
         TabIndex        =   32
         Top             =   210
         Width           =   6270
      End
      Begin VB.TextBox txtAno 
         BackColor       =   &H80000014&
         Height          =   285
         Left            =   1500
         MaxLength       =   4
         TabIndex        =   1
         Top             =   210
         Width           =   540
      End
      Begin FunctionsButtons.FunctButt funcBuscar 
         Height          =   405
         Left            =   11040
         TabIndex        =   2
         Top             =   120
         Width           =   945
         _ExtentX        =   1667
         _ExtentY        =   714
         Custom          =   "0~0~BUSCAR~Verdadero~Verdadero~&Buscar~0~0~4~~0~Verdadero~Falso~&Buscar~"
         Orientacion     =   0
         Style           =   1
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   900
         ControlHeigth   =   380
         ControlSeparator=   80
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Cuenta (Opcional)"
         Height          =   195
         Left            =   2130
         TabIndex        =   34
         Top             =   255
         Width           =   1275
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Año"
         Height          =   195
         Index           =   0
         Left            =   120
         TabIndex        =   33
         Tag             =   "Document Type"
         Top             =   255
         Width           =   285
      End
   End
   Begin VB.Frame Frame1 
      Appearance      =   0  'Flat
      ForeColor       =   &H80000008&
      Height          =   915
      Left            =   0
      TabIndex        =   102
      Top             =   7440
      Width           =   4095
      Begin VB.TextBox txtCodUnidadProd 
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   1170
         MaxLength       =   14
         TabIndex        =   27
         Top             =   525
         Width           =   465
      End
      Begin VB.TextBox txtDesUnidadProd 
         Enabled         =   0   'False
         Height          =   315
         Left            =   1650
         TabIndex        =   105
         Top             =   525
         Width           =   2415
      End
      Begin VB.TextBox txtCodUnidad 
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   1170
         MaxLength       =   14
         TabIndex        =   26
         Top             =   165
         Width           =   465
      End
      Begin VB.TextBox txtDesUnidad 
         Enabled         =   0   'False
         Height          =   315
         Left            =   1650
         TabIndex        =   103
         Top             =   165
         Width           =   2385
      End
      Begin VB.Label lblCod_Item 
         AutoSize        =   -1  'True
         Caption         =   "Unid Prod"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Index           =   15
         Left            =   60
         TabIndex        =   106
         Tag             =   "Hilado :"
         ToolTipText     =   "Unidad de Produccion"
         Top             =   570
         Width           =   825
      End
      Begin VB.Label lblCod_Item 
         AutoSize        =   -1  'True
         Caption         =   "Unidad"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Index           =   14
         Left            =   90
         TabIndex        =   104
         Tag             =   "Hilado :"
         Top             =   210
         Width           =   585
      End
   End
   Begin VB.Frame famBalances 
      Appearance      =   0  'Flat
      Enabled         =   0   'False
      ForeColor       =   &H80000008&
      Height          =   795
      Left            =   4110
      TabIndex        =   110
      Top             =   8130
      Width           =   8025
      Begin VB.TextBox txtCodLinBalanceGasto 
         BackColor       =   &H8000000F&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   3660
         MaxLength       =   14
         TabIndex        =   115
         Top             =   375
         Width           =   465
      End
      Begin VB.TextBox txtDesLinBalanceGasto 
         BackColor       =   &H8000000F&
         Height          =   315
         Left            =   4140
         TabIndex        =   114
         Top             =   375
         Width           =   2865
      End
      Begin VB.TextBox txtCodBalanceGastos 
         BackColor       =   &H8000000F&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   90
         MaxLength       =   14
         TabIndex        =   112
         Top             =   375
         Width           =   465
      End
      Begin VB.TextBox txtDesBalanceGastos 
         BackColor       =   &H8000000F&
         Height          =   315
         Left            =   570
         TabIndex        =   111
         Top             =   375
         Width           =   2865
      End
      Begin VB.Label lblCod_Item 
         AutoSize        =   -1  'True
         Caption         =   "Linea de Balance"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Index           =   18
         Left            =   3630
         TabIndex        =   116
         Tag             =   "Hilado :"
         Top             =   180
         Width           =   1455
      End
      Begin VB.Label lblCod_Item 
         AutoSize        =   -1  'True
         Caption         =   "Sec Balance Gastos Partidas Extraord"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Index           =   17
         Left            =   90
         TabIndex        =   113
         Tag             =   "Hilado :"
         Top             =   180
         Width           =   3240
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   675
      Left            =   -120
      TabIndex        =   107
      Top             =   9000
      Width           =   12045
      _ExtentX        =   21246
      _ExtentY        =   1191
      Custom          =   $"FrmPlanContable.frx":0958
      Orientacion     =   0
      Style           =   1
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1200
      ControlHeigth   =   650
      ControlSeparator=   0
   End
   Begin VB.Label lblCod_Item 
      AutoSize        =   -1  'True
      Caption         =   "Cuenta:"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   210
      Index           =   20
      Left            =   0
      TabIndex        =   128
      Tag             =   "Hilado :"
      Top             =   0
      Width           =   555
   End
   Begin VB.Label lblCod_Item 
      AutoSize        =   -1  'True
      Caption         =   "Linea de Balance"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   195
      Index           =   19
      Left            =   7680
      TabIndex        =   119
      Tag             =   "Hilado :"
      Top             =   7605
      Width           =   1455
   End
   Begin VB.Label lblCod_Item 
      AutoSize        =   -1  'True
      Caption         =   "Sec Balance"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   195
      Index           =   16
      Left            =   4140
      TabIndex        =   118
      ToolTipText     =   "Sección Balance"
      Top             =   7605
      Width           =   1050
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   1320
      Top             =   9720
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "FrmPlanContable"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim strSQL As String
Dim vMessage As String
Public codigo As String
Public descripcion As String
Public TipoAdd As String

Dim sACCION As String
Dim nivel As String
Dim sFlg_CenCosto_Asociado_Cuenta As String

Private blSW_GrxChange  As Boolean

Sub carga_grid()
On Error GoTo ErrCargaGrid
    
    Dim vBookmark As Variant
    
    vBookmark = gexPlan.Row
    
    strSQL = "UP_MAN_CN_PLANCONTABLE 'S','" & txtAno.Text & "','" & txtCuenta.Text & "','','',0,'','','','','','','','','','','','','','','','','','','','','',0,0,0,0"
    blSW_GrxChange = True
    
    Screen.MousePointer = VBRUN.MousePointerConstants.vbHourglass
    
    Set gexPlan.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
    gexPlan.Row = vBookmark
    DESHABILITA
    blSW_GrxChange = False
    
    Screen.MousePointer = VBRUN.MousePointerConstants.vbDefault
Exit Sub
ErrCargaGrid:
    Screen.MousePointer = VBRUN.MousePointerConstants.vbDefault
    ErrorHandler err, "Carga_Grid"
End Sub

Sub Reporte()
 
Dim oo As Object
Dim sRuta_Logo As String
 
Set oo = CreateObject("excel.application")
oo.workbooks.Open vRuta & "\RptDistribucionUnidadNegocio.XLT"
oo.Visible = True
oo.DisplayAlerts = False

Dim rutaLogo As String
rutaLogo = DevuelveCampo("select ruta_logo=isNUll(ruta_logo,'') from seguridad..seg_empresas where cod_empresa='" & vemp & "'", cCONNECT)


strSQL = "ct_muestra_detalle_distribucion_cuentas_unidades_negocio '" & TxtAnio.Text & "'"
oo.Visible = True
oo.DisplayAlerts = False
oo.run "reporte", strSQL, cCONNECT, rutaLogo

Set oo = Nothing

Exit Sub
errReporte:
    Set oo = Nothing
    ErrorHandler err, "Reporte"
End Sub

Private Sub acbOkCancel_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "ACEPTAR"
            ControlCierre
        Case "CANCELAR"
            Me.fraCierre.Visible = False
    End Select
End Sub

Private Sub btnImprimir_Click()
    Reporte
    fraDistribucion.Visible = False
End Sub

Private Sub chkFlg_CtaCont_Resultados_Click()
    On Error Resume Next
    
    If blSW_GrxChange = False Then
        famBalances.Enabled = chkFlg_CtaCont_Resultados.Value
    End If
    
    txtCodBalanceGastos.BackColor = famBalances.BackColor: txtDesBalanceGastos.BackColor = famBalances.BackColor
    txtCodLinBalanceGasto.BackColor = famBalances.BackColor: txtDesLinBalanceGasto.BackColor = famBalances.BackColor
    
    txtCodBalanceGastos.Enabled = famBalances.Enabled: txtDesBalanceGastos.Enabled = famBalances.Enabled
    txtCodLinBalanceGasto.Enabled = famBalances.Enabled: txtDesLinBalanceGasto.Enabled = famBalances.Enabled
    
    
    Select Case chkFlg_CtaCont_Resultados.Value
        Case 1
            txtCodBalanceGastos.BackColor = vbWhite: txtDesBalanceGastos.BackColor = vbWhite
            txtCodLinBalanceGasto.BackColor = vbWhite: txtDesLinBalanceGasto.BackColor = vbWhite
            
            txtCodBalanceGastos.SetFocus
        Case 0
            txtCodLinBalanceGasto.Text = "": txtDesLinBalanceGasto.Text = ""
            txtCodBalanceGastos.Text = "": txtDesBalanceGastos.Text = ""
    End Select
End Sub


Private Sub CmdCtaAsociada_Click()
    MUESTRA_COD_CTACONTSUPERIOR TxtCod_CuentaSuperior
    TxtDesCtaSuperior = DevuelveCampo("select des_ctacont from cn_plancontable where ANO = '" & txtAno & "' and  cod_ctacont='" & TxtCod_CuentaSuperior & "' AND ANO='" & txtAno & "'", cCONNECT)
End Sub



Private Sub CmdTipOrden_Click()
Dim oTipo As New frmBusqGeneral
    Dim rs As New ADODB.Recordset
    Set oTipo.oParent = Me
    oTipo.sQuery = "SELECT Tip_Orden as Tipo, Des_Orden as Descripción FROM CN_ORDEN"
    oTipo.CARGAR_DATOS
    oTipo.Show 1
    If codigo <> "" Then
        TxtTipo_Orden.Text = codigo
        TxtDes_Orden.Text = descripcion
    End If
    Set oTipo = Nothing
    Set rs = Nothing
End Sub

Private Sub CmdNaturaleza_Click()
Dim oTipo As New frmBusqGeneral
    Dim rs As New ADODB.Recordset
    Set oTipo.oParent = Me
    oTipo.sQuery = "SELECT NATURALEZA_CTACONT as Código, DES_NATURALEZA as Descripción FROM CN_NATURALEZACUENTA order by Orden"
    oTipo.CARGAR_DATOS
    oTipo.Show 1
    If codigo <> "" Then
        txtCod_Naturaleza.Text = codigo
        TxtDes_Naturaleza.Text = descripcion
    End If
    Set oTipo = Nothing
    Set rs = Nothing
End Sub

Private Sub Command1_Click()
    Call MUESTRA_MONEDAS(3)
End Sub




Private Sub Form_Load()
txtAno = sAnoContableVigente
txtAno = Year(Date)

sFlg_CenCosto_Asociado_Cuenta = DevuelveCampo("SELECT Flg_CenCosto_Asociado_Cuenta FROM CN_Control_Adicional ", cCONNECT)

'carga_grid
'HabilitaMant Me.MantFunc1, "ADICIONAR/MODIFICAR/ELIMINAR"

MantFunc1.FunctionsUser = get_botones1(Me, vper, vemp, Me.Name)
FunctButt1.FunctionsUser = get_botones1(Me, vper, vemp, Me.Name)

FraAnalitica.Enabled = True
fraDistribucion.Visible = False
End Sub

Private Sub Form_Unload(Cancel As Integer)
If Not oMDIParent Is Nothing Then oMDIParent.DropWindowList Me.Tag
End Sub



Private Sub Fradetalle_DragDrop(Source As Control, x As Single, y As Single)
fra1.Visible = True
End Sub

Private Sub funcBuscar_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    carga_grid
End Sub

Private Sub FunctButt2_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "SALIR"
            Unload Me
    End Select
    
End Sub

Private Sub gexPlan_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
    blSW_GrxChange = True
    
    LIMPIA_DATOS
    HabilitaMant Me.MantFunc1, "ADICIONAR/MODIFICAR/ELIMINAR"
    DESHABILITA
        
    If gexPlan.RowCount > 0 Then
        TxtCod_Cuenta.Text = Trim(gexPlan.Value(gexPlan.Columns("COD_CTACONT").Index))
        TxtDes_Cuenta.Text = Trim(gexPlan.Value(gexPlan.Columns("DES_CTACONT").Index))
        TxtTipo_Orden.Text = Trim(gexPlan.Value(gexPlan.Columns("TIP_ORDEN").Index))
        TxtDes_Orden.Text = Trim(gexPlan.Value(gexPlan.Columns("DES_ORDEN").Index))
        TxtNivel.Text = Trim(gexPlan.Value(gexPlan.Columns("NIVEL").Index))
        txtCod_Naturaleza.Text = Trim(gexPlan.Value(gexPlan.Columns("NATURALEZA_CTACONT").Index))
        TxtDes_Naturaleza.Text = Trim(gexPlan.Value(gexPlan.Columns("DES_NATURALEZA").Index))
        TxtCod_CuentaSuperior.Text = Trim(gexPlan.Value(gexPlan.Columns("COD_CTACONT_SUPERIOR").Index))
        TxtDesCtaSuperior.Text = Trim(gexPlan.Value(gexPlan.Columns("DES_CTACONT_SUPERIOR").Index))
        TxtDesCtaSuperior.Text = DevuelveCampo("select des_ctacont from cn_plancontable where ano = '" & txtAno & "' and cod_ctacont ='" & TxtCod_CuentaSuperior.Text & "'", cCONNECT)
        
        TxtCod_Moneda.Text = Trim(gexPlan.Value(gexPlan.Columns("COD_MONEDA").Index))
        TxtNom_Moneda.Text = Trim(gexPlan.Value(gexPlan.Columns("NOM_MONEDA").Index))
    
        If Trim(gexPlan.Value(gexPlan.Columns("Flg_ExigeCuentaRelacionada").Index)) = "S" Then
            OptCta_Automatica_Si.Value = True
        Else
            OptCta_Automatica_No.Value = True
        End If
        
        If Trim(gexPlan.Value(gexPlan.Columns("Flg_ExigeAjustePorDiferenciaCambio").Index)) = "S" Then
            
            Me.optAjuDifCambioSi.Value = True
        Else
            Me.optAjuDifCambioNo.Value = True
        End If
        
        If Trim(gexPlan.Value(gexPlan.Columns("FLG_EXIGEDOCUMENTO").Index)) = "S" Then
            OptDocum_Si.Value = True
        Else
            OptDocum_No.Value = True
        End If
        If Trim(gexPlan.Value(gexPlan.Columns("FLG_EXIGECENTRO_COSTO").Index)) = "S" Then
            OptCentro_Costo_Si.Value = True
        Else
            OptCentro_Costo_No.Value = True
        End If
        If Trim(gexPlan.Value(gexPlan.Columns("FLG_AJUSTE").Index)) = "S" Then
            OptAjuste_Si.Value = True
        Else
            OptAjuste_No.Value = True
        End If
    
        If Trim(gexPlan.Value(gexPlan.Columns("FLG_EXIGEANEXO").Index)) = "S" Then
            OptAna_Si.Value = True
        Else
            OptAna_No.Value = True
        End If
        
        If Trim(gexPlan.Value(gexPlan.Columns("Flg_CtaCte_Docum").Index)) = "S" Then
            optSICtaCteDoc.Value = True
        Else
            optNOCtaCteDoc.Value = True
        End If
        
        If Trim(gexPlan.Value(gexPlan.Columns("Flg_CtaCte_Docum_Diversos").Index)) = "S" Then
            optSiCtaCorDocDiv.Value = True
        Else
            optNoCtaCorDocDiv.Value = True
        End If
        
        If Trim(gexPlan.Value(gexPlan.Columns("Flg_Resultado_Por_Naturaleza").Index)) = "S" Then
            optSiResultadoNatur.Value = True
        Else
            optNoResultadoNatur.Value = True
        End If
        
        If Trim(gexPlan.Value(gexPlan.Columns("Flg_Resultado_Por_Funcion").Index)) = "S" Then
            optSiResultadoFunct.Value = True
        Else
            optNoResultadoFunct.Value = True
        End If
        
        TxtCod_CtaContDebe = Trim(gexPlan.Value(gexPlan.Columns("COD_CTACONT_DEBE").Index))
        TxtCod_CtaContHaber = Trim(gexPlan.Value(gexPlan.Columns("COD_CTACONT_HABER").Index))
        
        txtDes_CtaCont_Debe = Trim(gexPlan.Value(gexPlan.Columns("DES_CTACONT_DEBE").Index))
        txtDes_CtaCont_Haber = Trim(gexPlan.Value(gexPlan.Columns("DES_CTACONT_HABER").Index))
        TxtCtaResultado = Trim(gexPlan.Value(gexPlan.Columns("COD_CTACONT_RESULTADO").Index))
        TxtCta_Enlace = Trim(gexPlan.Value(gexPlan.Columns("COD_CTACONT_ENLACE").Index))
        TxtCtaProvision = Trim(gexPlan.Value(gexPlan.Columns("COD_CTACONT_PROVISION").Index))
        TxtCta_Cierre = Trim(gexPlan.Value(gexPlan.Columns("COD_CTACONT_CIERRE").Index))
        txtCod_CenCosto = Trim(gexPlan.Value(gexPlan.Columns("COD_CENCOSTO").Index))
        txtDes_CenCosto = Trim(gexPlan.Value(gexPlan.Columns("DES_CENCOSTO").Index))
        txtCod_SubNaturaleza = Trim(gexPlan.Value(gexPlan.Columns("SubNaturaleza_ctacont").Index))
        txtDes_SubNaturaleza = Trim(gexPlan.Value(gexPlan.Columns("DES_SubNaturaleza").Index))
        
        TxtCod_CtaContDebeAXDC = Trim(gexPlan.Value(gexPlan.Columns("COD_CTACONT_DifCambio_DEBE").Index))
        TxtCod_CtaContHaberAXDC = Trim(gexPlan.Value(gexPlan.Columns("COD_CTACONT_DifCambio_HABER").Index))
        
        txtDes_CtaCont_DebeAXDC = Trim(gexPlan.Value(gexPlan.Columns("DES_CTACONT_DifCambio_DEBE").Index))
        txtDes_CtaCont_HaberAXDC = Trim(gexPlan.Value(gexPlan.Columns("DES_CTACONT_DifCambio_HABER").Index))
    
        txtcorte = Trim(gexPlan.Value(gexPlan.Columns("Imp_Distrib_Porc_Costos_Corte").Index))
        txtcostura = Trim(gexPlan.Value(gexPlan.Columns("Imp_Distrib_Porc_Costos_Costura").Index))
        txtacabados = Trim(gexPlan.Value(gexPlan.Columns("Imp_Distrib_Porc_Costos_Acabados").Index))
        txtcalidad = Trim(gexPlan.Value(gexPlan.Columns("Imp_Distrib_Porc_Costos_ControlCalidad").Index))
        
        txtCodUnidad = Trim(gexPlan.Value(gexPlan.Columns("cod_unidad").Index))
        txtDesUnidad = Trim(gexPlan.Value(gexPlan.Columns("des_unidad").Index))
        
        txtCodUnidadProd = Trim(gexPlan.Value(gexPlan.Columns("cod_unidad_produccion").Index))
        txtDesUnidadProd = Trim(gexPlan.Value(gexPlan.Columns("des_unidad_produccion").Index))
        
        txtCodBalance = Trim(gexPlan.Value(gexPlan.Columns("cod_seccion_balance").Index))
        txtDesBalance = Trim(gexPlan.Value(gexPlan.Columns("des_seccion_balance").Index))
        
        txtCodLinBalance = Trim(gexPlan.Value(gexPlan.Columns("LINEA_SECCION").Index))
        txtDesLinBalance = Trim(gexPlan.Value(gexPlan.Columns("des_linea_seccion").Index))
        
        txtCodBalanceGastos = Trim(gexPlan.Value(gexPlan.Columns("Cod_Seccion_Balance_Gastos").Index))
        txtDesBalanceGastos = Trim(gexPlan.Value(gexPlan.Columns("des_seccion_balance_gastos").Index))
        
        txtCodLinBalanceGasto = Trim(CStr(gexPlan.Value(gexPlan.Columns("Linea_Seccion_Balance_Gastos").Index)))
        txtDesLinBalanceGasto = Trim(gexPlan.Value(gexPlan.Columns("des_linea_seccion_gastos").Index))
        
        
        txtcod_area = Trim(gexPlan.Value(gexPlan.Columns("cod_tipo_costo").Index))
        txtdes_area = Trim(gexPlan.Value(gexPlan.Columns("Descripcion_Tipo").Index))
        
        
        txtCodCuentaAnioAnterior = Trim(gexPlan.Value(gexPlan.Columns("cod_ctacont_anoant").Index))
        
        txtDesCuentaAnioAnterior.Text = DevuelveCampo("select des_ctacont from cn_plancontable where ano = '" & CInt(txtAno) - 1 & "' and cod_ctacont ='" & txtCodCuentaAnioAnterior.Text & "'", cCONNECT)
        
        txtCod_TipOrigen.Text = Trim(gexPlan.Value(gexPlan.Columns("Cod_Tipo_Origen_Analisis").Index))
        'DevuelveCampo("select des_ctacont from cn_plancontable where ano = '" & txtAno & "' and cod_ctacont ='" & TxtCod_CuentaSuperior.Text & "'", cCONNECT)
        txtDes_TipOrigen.Text = Trim(DevuelveCampo("select Des_TipoORI from Cn_Tipo_Origen WHERE Cod_TipoORI='" & txtCod_TipOrigen.Text & "'", cCONNECT))
        
        Dim sFlg_CtaCont_Resultados As String
        sFlg_CtaCont_Resultados = UCase(Trim(gexPlan.Value(gexPlan.Columns("Flg_CtaCont_Resultados").Index)))
        Select Case sFlg_CtaCont_Resultados
            Case "S": chkFlg_CtaCont_Resultados.Value = 1
            Case "N": chkFlg_CtaCont_Resultados.Value = 0
        End Select
    End If
    blSW_GrxChange = False
End Sub

Private Sub m2_Click()
    conn = cSEGURIDAD
    
    EjecutaOpcion "mnuSald", vper, vemp, Me
End Sub

Private Sub MantFunc1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "ADICIONAR"
            sACCION = "I"
            LIMPIA_DATOS
            DEFECTOS
            TxtCod_Cuenta.Enabled = True
            
            TxtCod_Cuenta.SetFocus
            habilita
            HabilitaMant Me.MantFunc1, "GRABAR/DESHACER"
        Case "MODIFICAR"
            If gexPlan.RowCount = 0 Then Exit Sub
            sACCION = "U"
            habilita
            chkFlg_CtaCont_Resultados_Click
            HabilitaMant Me.MantFunc1, "GRABAR/DESHACER"
        Case "ELIMINAR"
            
            If gexPlan.RowCount = 0 Then Exit Sub
            vMessage = MsgBox("Esta seguro que desea eliminar el registro", vbYesNo, "Eliminar")
            If vMessage = vbYes Then
                sACCION = "D"
                SALVAR_DATOS
            End If
            carga_grid
            HabilitaMant Me.MantFunc1, "ADICIONAR/MODIFICAR/ELIMINAR"
        Case "GRABAR"
                If VALIDA = False Then Exit Sub
                 If SALVAR_DATOS = False Then Exit Sub
                 HabilitaMant Me.MantFunc1, "ADICIONAR/MODIFICAR/ELIMINAR"
                 Me.MantFunc1.SetFocus
                 sACCION = ""
                 carga_grid
        Case "DESHACER"
            HabilitaMant Me.MantFunc1, "ADICIONAR/MODIFICAR/ELIMINAR"
            carga_grid
            DESHABILITA
        Case "SALIR"
            Unload Me
    End Select
End Sub

Function SALVAR_DATOS() As Boolean
Dim vProcedencia As String
Dim monetaria As String
Dim analitica As String
Dim docum As String
Dim ctarel As String
Dim CentroCosto As String
Dim Tipo_Cambio As String
Dim Ajuste As String
Dim presupuesto As String
Dim Cta_Automatica As String
Dim Anexo As String
Dim flg_MonedaPrincipal As String
Dim cuentasup As String
Dim fec_vendoc As String
Dim sCod_CenCosto As String
Dim Flg_CtaCteDocum As String
Dim Flg_CtaCteDocum_Div As String
Dim Flg_Resultado_Por_Naturaleza As String
Dim Flg_Resultado_Por_Funcion As String
On Error GoTo ErrSalvarDatos

fec_vendoc = "N"

analitica = ""

If Me.optAnaliticaSi Then
    analitica = "S"
ElseIf Me.optAnaliticaNo Then
    analitica = "N"
End If

If OptDocum_Si = True Then
    docum = "S"
ElseIf OptDocum_No = True Then
    docum = "N"
End If


If OptCentro_Costo_Si = True Then
    CentroCosto = "S"
ElseIf OptCentro_Costo_No = True Then
    CentroCosto = "N"
    txtCod_CenCosto.Text = ""
End If



If OptCta_Automatica_Si = True Then
    Cta_Automatica = "S"
ElseIf OptCta_Automatica_No = True Then
    Cta_Automatica = "N"
    TxtCod_CtaContDebe = ""
    TxtCod_CtaContHaber = ""
End If

If OptAjuste_Si = True Then
    Ajuste = "S"
Else
    Ajuste = "N"
    TxtCtaResultado = ""
    TxtCta_Enlace = ""
    TxtCtaProvision = ""
    TxtCta_Cierre = ""
End If

If OptAna_Si = True Then
    Anexo = "S"
Else
    Anexo = "N"
End If

If optSICtaCteDoc.Value Then
    Flg_CtaCteDocum = "S"
Else
    Flg_CtaCteDocum = "N"
End If

If optSiCtaCorDocDiv.Value Then
    Flg_CtaCteDocum_Div = "S"
Else
    Flg_CtaCteDocum_Div = "N"
End If

If optSiResultadoNatur.Value Then
    Flg_Resultado_Por_Naturaleza = "S"
Else
    Flg_Resultado_Por_Naturaleza = "N"
End If

If optSiResultadoFunct.Value Then
    Flg_Resultado_Por_Funcion = "S"
Else
    Flg_Resultado_Por_Funcion = "N"
End If

If Trim(TxtCod_CuentaSuperior.Text) = "" Then
cuentasup = ""
Else
cuentasup = Trim(TxtCod_CuentaSuperior.Text)
End If



Dim sFlg_CtaCont_Resultados As String
Select Case chkFlg_CtaCont_Resultados.Value
    Case 0: sFlg_CtaCont_Resultados = "N"
    Case 1: sFlg_CtaCont_Resultados = "S"
End Select


strSQL = "EXEC UP_MAN_CN_PLANCONTABLE '" & sACCION & "','" & txtAno & "','" & _
          Trim(TxtCod_Cuenta.Text) & "','" & _
          Trim(TxtDes_Cuenta.Text) & "','" & _
          Trim(TxtTipo_Orden.Text) & "'," & _
          Trim(TxtNivel.Text) & ",'" & _
          Trim(txtCod_Naturaleza.Text) & "','" & _
          docum & "','" & CentroCosto & "','" & _
          Anexo & "','" & TxtCod_Moneda.Text & "','" & _
          Cta_Automatica & "','" & _
          TxtCod_CtaContDebe & "','" & _
          TxtCod_CtaContHaber & "','" & _
          analitica & "','" & _
          Ajuste & "','" & _
          TxtCtaResultado & "','" & TxtCta_Enlace & "','" & _
          TxtCtaProvision & "','" & TxtCta_Cierre & "','" & _
          fec_vendoc & "','" & cuentasup & "','" & _
          Flg_CtaCteDocum & "','" & _
          txtCod_CenCosto.Text & "','" & txtCod_SubNaturaleza.Text & "','S', '" & _
          TxtCod_CtaContDebeAXDC & "','" & TxtCod_CtaContHaberAXDC & "'," & txtcorte & "," & txtcostura & "," & txtacabados & "," & txtcalidad & _
          ", '" & txtCodUnidad & "', '" & txtCodUnidadProd & _
          "', '" & sFlg_CtaCont_Resultados & _
          "', '" & txtCodBalance & _
          "', '" & txtCodLinBalance.Text & _
          "', '" & txtCodBalanceGastos & _
          "', '" & txtCodLinBalanceGasto & "','" & Flg_CtaCteDocum_Div & "','','" & txtcod_area.Text & "','" & Trim(txtCodCuentaAnioAnterior.Text) & "','" & vusu & "','" & txtCod_TipOrigen.Text & "','" & Flg_Resultado_Por_Naturaleza & "','" & Flg_Resultado_Por_Funcion & "','" & ComputerName & "'"
          

    ExecuteCommandSQL cCONNECT, strSQL
    SALVAR_DATOS = True
Exit Function
ErrSalvarDatos:
    SALVAR_DATOS = False
    ErrorHandler err, "SALVAR_DATOS"
End Function

Sub LIMPIA_DATOS()
TxtDes_Cuenta.Text = ""
TxtTipo_Orden.Text = ""
TxtDes_Orden.Text = ""
TxtNivel.Text = "0"
txtCod_Naturaleza.Text = ""
TxtCod_CuentaSuperior.Text = ""
TxtCod_CtaContDebe.Text = ""
TxtCod_CtaContHaber.Text = ""
TxtCod_CtaContDebeAXDC.Text = ""
TxtCod_CtaContHaberAXDC.Text = ""
TxtCtaResultado.Text = ""
TxtCtaProvision.Text = ""
TxtCta_Enlace.Text = ""
TxtCta_Cierre.Text = ""
TxtDes_Naturaleza = ""
TxtCod_Cuenta = ""
TxtDesCtaSuperior = ""
TxtCod_Moneda = ""
TxtNom_Moneda = ""
txtCod_CenCosto = ""
txtDes_CenCosto = ""
txtCod_SubNaturaleza = ""
txtDes_SubNaturaleza = ""
txtDes_CtaCont_DebeAXDC = ""
txtDes_CtaCont_HaberAXDC = ""

txtCod_TipOrigen.Text = ""
txtDes_TipOrigen.Text = ""

txtCodUnidad = ""
txtDesUnidad = ""
txtCodUnidadProd = ""
txtDesUnidadProd = ""
txtCodBalance = ""
txtDesBalance = ""
txtCodBalanceGastos = ""
txtDesBalanceGastos = ""
txtCodLinBalance = ""
txtDesLinBalance = ""
txtCodLinBalanceGasto = ""
txtDesLinBalanceGasto = ""
chkFlg_CtaCont_Resultados.Value = 0
txtcod_area.Text = ""
txtdes_area.Text = ""
txtCodCuentaAnioAnterior.Text = ""
txtDesCuentaAnioAnterior.Text = ""
End Sub


Sub DESHABILITA()
TxtDes_Cuenta.Enabled = False
gexPlan.Enabled = True
TxtCod_Cuenta.Enabled = False
TxtDes_Cuenta.Enabled = False
TxtTipo_Orden.Enabled = False
TxtNivel.Enabled = False
txtCod_Naturaleza.Enabled = False
TxtCod_CuentaSuperior.Enabled = False
FraAnalitica.Enabled = False
FraDocumento.Enabled = False

FraCentroCosto.Enabled = False
fraCtaCorrDoc.Enabled = False
fraCtaCorrDocDiv.Enabled = False
fraResultadoNatur.Enabled = False
fraResultadoFunct.Enabled = False
txtCodCuentaAnioAnterior.Enabled = False
txtDesCuentaAnioAnterior.Enabled = False

FraCtaAutomatica.Enabled = False
FraAjuste.Enabled = False

CmdNaturaleza.Enabled = False
CmdTipOrden.Enabled = False

TxtCod_Moneda.Enabled = False
cmdCod_Moneda.Enabled = False
TxtNom_Moneda.Enabled = False

CmdCtaAsociada.Enabled = False
fraSolicitaCenCosto.Enabled = False

txtCod_SubNaturaleza.Enabled = False
txtDes_SubNaturaleza.Enabled = False

txtcorte.Enabled = False
txtcostura.Enabled = False
txtacabados.Enabled = False
txtcalidad.Enabled = False

txtCodUnidad.Enabled = False: txtDesUnidad.Enabled = False
txtCodUnidadProd.Enabled = False: txtDesUnidadProd.Enabled = False

txtCodBalance.Enabled = False: txtDesBalance.Enabled = False
txtCodLinBalance.Enabled = False: txtDesLinBalance.Enabled = False

chkFlg_CtaCont_Resultados.Enabled = False
famBalances.Enabled = chkFlg_CtaCont_Resultados.Value

txtcod_area.Enabled = False
txtdes_area.Enabled = False
End Sub

Sub habilita()
    fra1.Enabled = True
    TxtDes_Cuenta.Enabled = True
    gexPlan.Enabled = False
    TxtTipo_Orden.Enabled = True
    
    FraAnalitica.Enabled = True
    FraDocumento.Enabled = True
    
    fraCtaCorrDoc.Enabled = True
    fraCtaCorrDocDiv.Enabled = True
    fraResultadoNatur.Enabled = True
    fraResultadoFunct.Enabled = True
    txtCodCuentaAnioAnterior.Enabled = True
    txtDesCuentaAnioAnterior.Enabled = True
    
    FraCentroCosto.Enabled = True
    
    If sFlg_CenCosto_Asociado_Cuenta = "S" Then
        fraSolicitaCenCosto.Enabled = False
    Else
        fraSolicitaCenCosto.Enabled = True
    End If
    
    FraCtaAutomatica.Enabled = True
    FraAjuste.Enabled = True
    
    CmdTipOrden.Enabled = True
    
    TxtCod_Moneda.Enabled = True
    cmdCod_Moneda.Enabled = True
    TxtNom_Moneda.Enabled = True
    
    txtCod_SubNaturaleza.Enabled = True
    txtDes_SubNaturaleza.Enabled = True
    
    txtcorte.Enabled = True
    txtcostura.Enabled = True
    txtacabados.Enabled = True
    txtcalidad.Enabled = True
    
    txtCodUnidad.Enabled = True: txtDesUnidad.Enabled = True
    txtCodUnidadProd.Enabled = True: txtDesUnidadProd.Enabled = True
        
txtCodBalance.Enabled = True: txtDesBalance.Enabled = True
txtCodLinBalance.Enabled = True: txtDesLinBalance.Enabled = True
        
    chkFlg_CtaCont_Resultados.Enabled = True
    famBalances.Enabled = chkFlg_CtaCont_Resultados.Value
    
    txtcod_area.Enabled = True
    txtdes_area.Enabled = True
    
    txtCodCuentaAnioAnterior.Enabled = True
    txtDesCuentaAnioAnterior.Enabled = True
    
    txtCod_TipOrigen.Enabled = True
    txtDes_TipOrigen.Enabled = True
End Sub

Function VALIDA() As Boolean

Dim SSUMA As Double
Dim scorte
    
    If Trim(TxtCod_Cuenta) = "" Then
        MsgBox "Ingrese Codigo Cuenta"
        VALIDA = False
        HabilitaMant Me.MantFunc1, "GRABAR/DESHACER"
        Exit Function
    End If
    If Trim(TxtDes_Cuenta) = "" Then
        MsgBox "Ingrese Descripcion Cuenta"
        VALIDA = False
        HabilitaMant Me.MantFunc1, "GRABAR/DESHACER"
        Exit Function
    End If
    
    
'            SSUMA = IIf(CDbl(txtcorte.Text) = "", 0, txtcorte.Text) + CDbl(txtcostura.Text) + CDbl(txtacabados.Text) + CDbl(txtcalidad.Text)

 SSUMA = IIf(txtcorte.Text = "", 0, CDbl(txtcorte.Text)) + IIf(txtcostura.Text = "", 0, CDbl(txtcostura.Text)) + IIf(txtacabados.Text = "", 0, CDbl(txtacabados.Text)) + IIf(txtcalidad.Text = "", 0, CDbl(txtcalidad.Text))
        
        If SSUMA <> 0 And SSUMA <> 100 Then
            MsgBox "La suma de la Distribución Porcentual de Costos Confección debe ser 0 ó 100, Verificar"
            VALIDA = False
            HabilitaMant Me.MantFunc1, "GRABAR/DESHACER"
            Exit Function
        End If
    
    If Trim(TxtTipo_Orden.Text) = "" Then
        MsgBox "Ingrese Tipo Orden"
        VALIDA = False
        HabilitaMant Me.MantFunc1, "GRABAR/DESHACER"
        Exit Function
    End If
    If Len(TxtCod_Cuenta.Text) = 2 And Trim(txtCod_Naturaleza) = "" Then
        MsgBox "Ingrese Naturaleza Cuenta"
        VALIDA = False
        HabilitaMant Me.MantFunc1, "GRABAR/DESHACER"
        Exit Function
    End If
    If OptCta_Automatica_Si = True Then
        If Trim(TxtCod_CtaContDebe) = "" Then
            MsgBox "Ingrese Cuenta Debe"
            VALIDA = False
            HabilitaMant Me.MantFunc1, "GRABAR/DESHACER"
            Exit Function
        End If
        If Trim(TxtCod_CtaContHaber) = "" Then
            MsgBox "Ingrese Cuenta Haber"
            VALIDA = False
            HabilitaMant Me.MantFunc1, "GRABAR/DESHACER"
            Exit Function
        End If
        If Trim(TxtCod_CtaContDebe) = Trim(TxtCod_CtaContHaber) Then
            MsgBox "Cuenta Debe y Haber deben ser Diferentes"
            VALIDA = False
            HabilitaMant Me.MantFunc1, "GRABAR/DESHACER"
            Exit Function
        End If
    End If
    If OptAjuste_Si = True Then
        If Trim(TxtCtaResultado) = "" Then
            MsgBox "Ingrese Cuenta Resultado"
            VALIDA = False
            HabilitaMant Me.MantFunc1, "GRABAR/DESHACER"
            Exit Function
        End If
        If Trim(TxtCta_Enlace) = "" Then
            MsgBox "Ingrese Cuenta Enlace"
            VALIDA = False
            HabilitaMant Me.MantFunc1, "GRABAR/DESHACER"
            Exit Function
        End If
        If Trim(TxtCtaProvision) = "" Then
            MsgBox "Ingrese Cuenta Provision"
            VALIDA = False
            HabilitaMant Me.MantFunc1, "GRABAR/DESHACER"
            Exit Function
        End If
        If Trim(TxtCta_Cierre) = "" Then
            MsgBox "Ingrese Cuenta Cierre"
            VALIDA = False
            HabilitaMant Me.MantFunc1, "GRABAR/DESHACER"
            Exit Function
        End If
        
        If OptCentro_Costo_Si = True And txtCod_CenCosto.Text = "" Then
            MsgBox "Ingrese Centro Costos"
            VALIDA = False
            HabilitaMant Me.MantFunc1, "GRABAR/DESHACER"
            Exit Function
        End If
    End If
    '************************************************************************************
    '==> VALIDACION : SECCION DE BALANCE
    '************************************************************************************
    If chkFlg_CtaCont_Resultados.Value = 1 Then
            
        If Len(Trim(txtCodBalanceGastos)) = 0 Then
            MsgBox "No ha ingresado la sección de balance de gastos.....", vbExclamation, Me.Caption
            txtDesBalanceGastos.Text = ""
            txtCodBalanceGastos.SetFocus
            VALIDA = False
            HabilitaMant Me.MantFunc1, "GRABAR/DESHACER"
            Exit Function
        End If
        
        If Len(Trim(txtCodLinBalanceGasto)) = 0 Then
            MsgBox "No ha ingresado la linea de sección de balance de gastos.....", vbExclamation, Me.Caption
            txtDesLinBalanceGasto.Text = ""
            txtCodLinBalanceGasto.SetFocus
            VALIDA = False
            HabilitaMant Me.MantFunc1, "GRABAR/DESHACER"
            Exit Function
        End If
        
    End If
    
    VALIDA = True
End Function

Private Sub optAjuDifCambioNo_Click()
If Me.optAjuDifCambioSi = True Then
    Me.fraAjusteDifCaData.Enabled = True
ElseIf Me.optAjuDifCambioNo Then
    Me.fraAjusteDifCaData.Enabled = False
    TxtCod_CtaContDebeAXDC = ""
    TxtCod_CtaContHaberAXDC = ""
    txtDes_CtaCont_DebeAXDC = ""
    txtDes_CtaCont_HaberAXDC = ""
End If
End Sub

Private Sub optAjuDifCambioSi_Click()
If Me.optAjuDifCambioSi = True Then
    Me.fraAjusteDifCaData.Enabled = True
ElseIf Me.optAjuDifCambioNo Then
    Me.fraAjusteDifCaData.Enabled = False
    TxtCod_CtaContDebeAXDC = ""
    TxtCod_CtaContHaberAXDC = ""
End If
End Sub

Private Sub OptAjuste_No_Click()
If OptAjuste_Si = True Then
    Me.FraAjuste_Data.Enabled = True
ElseIf OptAjuste_No = True Then
    Me.FraAjuste_Data.Enabled = False
    TxtCtaResultado = ""
    TxtCta_Enlace = ""
    TxtCtaProvision = ""
    TxtCta_Cierre = ""
End If
End Sub

Private Sub OptAjuste_Si_Click()
If OptAjuste_Si = True Then
    Me.FraAjuste_Data.Enabled = True
ElseIf OptAjuste_No = True Then
    Me.FraAjuste_Data.Enabled = False
    TxtCtaResultado = ""
    TxtCta_Enlace = ""
    TxtCtaProvision = ""
    TxtCta_Cierre = ""
End If
End Sub





Private Sub OptCentro_Costo_No_Click()
    txtCod_CenCosto.Text = ""
    txtDes_CenCosto.Text = ""
End Sub

Private Sub OptCentro_Costo_Si_Click()
    If sFlg_CenCosto_Asociado_Cuenta = "S" Then
        txtCod_CenCosto.Text = Right(TxtCod_Cuenta.Text, 3)
        txtDes_CenCosto.Text = DevuelveCampo("SELECT DES_CENCOSTO FROM CN_CentroCostos WHERE ANO = '" & txtAno.Text & "' AND COD_CENCOSTO = '" & txtCod_CenCosto & "'", cCONNECT)
    Else
        If txtCod_CenCosto.Enabled Then txtCod_CenCosto.SetFocus
    End If
End Sub

Private Sub OptCta_Automatica_No_Click()
If OptCta_Automatica_Si = True Then
    Me.FraCta_AutoData.Enabled = True
ElseIf OptCta_Automatica_No = True Then
    Me.FraCta_AutoData.Enabled = False
    TxtCod_CtaContDebe = ""
    TxtCod_CtaContHaber = ""
End If

End Sub

Private Sub OptCta_Automatica_Si_Click()
If OptCta_Automatica_Si = True Then
    Me.FraCta_AutoData.Enabled = True
ElseIf OptCta_Automatica_No = True Then
    Me.FraCta_AutoData.Enabled = False
    TxtCod_CtaContDebe = ""
    TxtCod_CtaContHaber = ""
End If
End Sub








Private Sub optNOCtaCteDoc_Click()
If optSICtaCteDoc = True Then
    'Me.fraAjusteDifCam.Enabled = True
ElseIf optNOCtaCteDoc = True Then
'    Me.fraAjusteDifCam.Enabled = False
'    Me.optAjuDifCambioNo = True
'    TxtCod_CtaContDebeAXDC = ""
'    txtDes_CtaCont_DebeAXDC = ""
'    TxtCod_CtaContHaberAXDC = ""
'    txtDes_CtaCont_HaberAXDC = ""
End If
End Sub

Private Sub optSICtaCteDoc_Click()
If optSICtaCteDoc = True Then
    'Me.fraAjusteDifCam.Enabled = True
ElseIf optNOCtaCteDoc = True Then
    'Me.fraAjusteDifCam.Enabled = False
    'TxtCod_CtaContDebeAXDC = ""
    'txtDes_CtaCont_DebeAXDC = ""
    'TxtCod_CtaContHaberAXDC = ""
    'txtDes_CtaCont_HaberAXDC = ""
End If
End Sub



Private Sub txtacabados_GotFocus()
SelectionText txtacabados
End Sub

Private Sub txtacabados_KeyPress(KeyAscii As Integer)
If KeyAscii = "13" Then

        txtcalidad.SetFocus

End If
End Sub

Private Sub txtAnio_GotFocus()
SelectionText TxtAnio
End Sub

Private Sub txtAnio_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    btnImprimir.SetFocus
End If
SoloNumeros TxtAnio, KeyAscii

End Sub

Private Sub TxtAno_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        SendKeys "{TAB}"
    End If
End Sub

Private Sub txtcalidad_GotFocus()
SelectionText txtcalidad
End Sub

Private Sub txtcod_area_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    If txtcod_area.Text = "" Then
        Call area
    Else
        strSQL = "SELECT Descripcion FROM Cn_Tipo_Costo_Cuentas WHERE Cod_Tipo_Costo ='" & txtcod_area.Text & "'"
        txtdes_area = DevuelveCampo(strSQL, cCONNECT)
    End If
    SendKeys "{TAB}"
End If


End Sub

Sub area()
Dim oTipo As New frmBusqGeneral
    Dim rs As New ADODB.Recordset
    Set oTipo.oParent = Me
    oTipo.sQuery = "SELECT Cod_Tipo_Costo as Codigo, Descripcion  FROM Cn_Tipo_Costo_Cuentas "
    
    oTipo.CARGAR_DATOS
    oTipo.Show 1
    If codigo <> "" Then
        txtcod_area.Text = codigo
        txtdes_area.Text = descripcion
    End If
    Set oTipo = Nothing
    Set rs = Nothing

End Sub

Private Sub txtCod_CenCosto_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Trim(Me.txtCod_CenCosto.Text) = "" Then
            Call Me.BuscaCentroCosto(3)
        Else
            Call Me.BuscaCentroCosto(1)
        End If
    End If
End Sub

Private Sub TxtCod_CtaContDebe_KeyPress(KeyAscii As Integer)
If KeyAscii = "13" Then
    'If TxtCod_CtaContDebe = "" Then
        MUESTRA_COD_CTACONT TxtCod_CtaContDebe, 1, txtDes_CtaCont_Debe
    'Else
    '    VALIDA_CUENTA TxtCod_CtaContDebe
    'End If
End If
End Sub

Private Sub TxtCod_CtaContHaber_KeyPress(KeyAscii As Integer)
If KeyAscii = "13" Then
    'If TxtCod_CtaContHaber = "" Then
        MUESTRA_COD_CTACONT TxtCod_CtaContHaber, 1, txtDes_CtaCont_Haber
    'Else
    '    VALIDA_CUENTA TxtCod_CtaContHaber
    'End If
End If
End Sub

Private Sub TxtCod_CtaContDebeAXDC_KeyPress(KeyAscii As Integer)
If KeyAscii = "13" Then
    'If TxtCod_CtaContDebe = "" Then
        MUESTRA_COD_CTACONT TxtCod_CtaContDebeAXDC, 1, txtDes_CtaCont_DebeAXDC
    'Else
    '    VALIDA_CUENTA TxtCod_CtaContDebe
    'End If
End If
End Sub

Private Sub TxtCod_CtaContHaberAXDC_KeyPress(KeyAscii As Integer)
If KeyAscii = "13" Then
    'If TxtCod_CtaContHaber = "" Then
        MUESTRA_COD_CTACONT TxtCod_CtaContHaberAXDC, 1, txtDes_CtaCont_HaberAXDC
    'Else
    '    VALIDA_CUENTA TxtCod_CtaContHaber
    'End If
End If
End Sub


Private Sub txtCod_Cuenta_Change()
If Len(Me.TxtCod_Cuenta.Text) = 2 Then
    txtCod_Naturaleza.Enabled = True
    CmdNaturaleza.Enabled = True
    TxtDes_Naturaleza.Enabled = True
Else
    txtCod_Naturaleza.Enabled = False
    CmdNaturaleza.Enabled = False
    TxtDes_Naturaleza.Enabled = False
End If
End Sub

Private Sub txtCod_Cuenta_KeyPress(KeyAscii As Integer)
If KeyAscii = "13" Then
    If Len(Trim(TxtCod_Cuenta)) = 2 Then
        TxtNivel = "1"
        txtCod_Naturaleza.Enabled = True
        TxtDes_Naturaleza.Enabled = True
        
    ElseIf Len(Trim(TxtCod_Cuenta)) = 3 Then
        TxtNivel = "2"
    ElseIf Len(Trim(TxtCod_Cuenta)) = 6 Then
        TxtNivel = "3"
    End If
SendKeys "{TAB}"
    
End If
End Sub

Private Sub TxtCod_CuentaSuperior_KeyPress(KeyAscii As Integer)
If KeyAscii = "13" Then
    If TxtNivel = "1" Then
        If TxtCod_CuentaSuperior <> "" Then
            MsgBox "Cuenta de nivel superior!"
            TxtCod_CuentaSuperior.Text = ""
            SendKeys "{TAB}"
            Exit Sub
        End If
    Else
        If TxtCod_CuentaSuperior = "" Then
            MUESTRA_COD_CTACONTSUPERIOR TxtCod_CuentaSuperior
        Else
            strSQL = "SELECT COUNT(*) FROM CN_PLANCONTABLE WHERE ano= '" & txtAno.Text & "' and cod_ctacont='" & TxtCod_CuentaSuperior & "' AND ANO ='" & txtAno & "' AND LEN(COD_CTACONT)<=" & Len(TxtCod_CuentaSuperior)
            If DevuelveCampo(strSQL, cCONNECT) = 0 Then
                MsgBox "Debe seleccionar cuenta existente"
                TxtCod_CuentaSuperior.SetFocus
                Exit Sub
            End If
           
            SendKeys "{TAB}"
        End If
        TxtDesCtaSuperior = DevuelveCampo("select des_ctacont from cn_plancontable where ano= '" & txtAno.Text & "' and cod_ctacont='" & TxtCod_CuentaSuperior & "' AND ANO='" & txtAno & "'", cCONNECT)
        txtCod_Naturaleza.Text = DevuelveCampo("select Naturaleza_ctacont from cn_plancontable where ano= '" & txtAno.Text & "' and cod_ctacont='" & TxtCod_CuentaSuperior & "' AND ANO='" & txtAno & "'", cCONNECT)
    End If
End If
End Sub

Private Sub txtCod_Naturaleza_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    If txtCod_Naturaleza.Text = "" Then
        CmdNaturaleza_Click
    Else
        strSQL = "SELECT Des_NATURALEZA FROM CN_NATURALEZACUENTA WHERE NATURALEZA_CTACONT ='" & txtCod_Naturaleza & "'"
        TxtDes_Naturaleza = DevuelveCampo(strSQL, cCONNECT)
    End If
    SendKeys "{TAB}"
End If
End Sub


Private Sub txtCod_SubNaturaleza_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    If txtCod_SubNaturaleza.Text = "" Then
        CmdSubNaturaleza_Click
    Else
        strSQL = "SELECT Des_SubNATURALEZA FROM CN_SubNATURALEZACUENTA WHERE SubNATURALEZA_CTACONT ='" & txtCod_SubNaturaleza & "'"
        txtDes_SubNaturaleza = DevuelveCampo(strSQL, cCONNECT)
    End If
    SendKeys "{TAB}"
End If

End Sub



Private Sub txtCod_TipOrigen_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Call BuscaTipoOrigen(1)
        SendKeys "{TAB}"
    
    End If
End Sub

Sub BuscaTipoOrigen(ByVal opcion As Integer)
Dim rstAux As ADODB.Recordset
'On Error GoTo Fin
Dim iCol As Long
    strSQL = "SELECT Cod_TipoORI AS 'CODIGO',Des_TipoORI AS 'DESCRIPCION' FROM Cn_Tipo_Origen WHERE 1=1 AND "
    
    Select Case opcion
        Case 1: strSQL = strSQL & " Cod_TipoORI like '%" & Trim(txtCod_TipOrigen.Text) & "%' "
        Case 2: strSQL = strSQL & " Des_TipoORI like '%" & Trim(txtDes_TipOrigen.Text) & "%' "
    End Select
    
    With frmBusqGeneral3
        Set .oParent = Me
        .sQuery = strSQL
        .CARGAR_DATOS
        .Caption = "Seleccionar Tipo"
        Set rstAux = .gexLista.ADORecordset
        
        .gexLista.Columns("CODIGO").Width = 700
        .gexLista.Columns("DESCRIPCION").Width = 5000
        
        If rstAux.RecordCount > 1 Then .Show vbModal
        If rstAux.RecordCount = 1 Then
            codigo = Trim(rstAux!codigo)
            descripcion = Trim(rstAux!descripcion)
        End If
        If codigo <> "" And rstAux.RecordCount > 0 Then
            txtCod_TipOrigen.Text = codigo 'Trim(rstAux!Codigo)
            txtDes_TipOrigen.Text = descripcion 'Trim(rstAux!Nombre)
            
        End If
    End With
    codigo = "": descripcion = ""
    Unload frmBusqGeneral3
    Set frmBusqGeneral3 = Nothing
    rstAux.Close
    Set rstAux = Nothing
End Sub

Private Sub txtCodCuentaAnioAnterior_KeyPress(KeyAscii As Integer)
   If KeyAscii = vbKeyReturn Then
            If RTrim(txtCodCuentaAnioAnterior.Text) = "" Then
                BUSCA_CUENTACONTABLE3 3, txtCodCuentaAnioAnterior, txtDesCuentaAnioAnterior
              '  txtCuentaExt.SetFocus
            Else
                BUSCA_CUENTACONTABLE3 1, txtCodCuentaAnioAnterior, txtDesCuentaAnioAnterior
               ' txtCuentaExt.SetFocus
            End If
    End If
End Sub


Private Sub BUSCA_CUENTACONTABLE3(Tipo As Integer, cod As TextBox, des As TextBox)
On Error GoTo errx
Dim strSQL  As String

    Select Case Tipo
    Case 1:
        strSQL = "SELECT Cod_CtaCont as 'Código', Des_CtaCont as 'Descripción' " & _
                 "FROM CN_PlanContable WHERE ano='" & CInt(txtAno.Text) - 1 & "' and  Cod_CtaCont like '" & cod.Text & "%' ORDER BY Cod_CtaCont "
                
    Case 2, 3:
            strSQL = "SELECT Cod_CtaCont AS 'Código', " & _
            " Des_CtaCont as 'Descripción' " & _
            "FROM CN_PlanContable " & _
            "WHERE ano='" & CInt(txtAno.Text) - 1 & "' and  Des_CtaCont LIKE '%" & Trim(des.Text) _
            & "%' ORDER BY 2"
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
            codigo = .gexLista.Value(.gexLista.Columns("Código").Index)
            descripcion = .gexLista.Value(.gexLista.Columns("Descripción").Index)
        End If
            
        
        If .gexLista.RowCount > 0 And Not .bCancel Then
            cod = codigo
            des = descripcion

      
            codigo = "": descripcion = ""
        End If
    End With
    Unload frmBusqGeneral3
    Set frmBusqGeneral3 = Nothing
    Exit Sub
    'Unload frmBusqGeneral3
errx:
      err.Raise err.Number, err.Source, err.Description
  MsgBox err.Description
End Sub


Private Sub txtcorte_GotFocus()
SelectionText txtcorte
End Sub

Private Sub txtcorte_KeyPress(KeyAscii As Integer)
If KeyAscii = "13" Then

        txtcostura.SetFocus

End If
End Sub

Private Sub txtcostura_GotFocus()
SelectionText txtcostura
End Sub

Private Sub txtcostura_KeyPress(KeyAscii As Integer)
If KeyAscii = "13" Then

        txtacabados.SetFocus

End If
End Sub

Private Sub TxtCta_Cierre_KeyPress(KeyAscii As Integer)
If KeyAscii = "13" Then
    'If TxtCta_Cierre = "" Then
        MUESTRA_COD_CTACONT2 TxtCta_Cierre, 1
    'Else
    '    VALIDA_CUENTA TxtCta_Cierre
    'End If
End If
End Sub

Private Sub TxtCta_Enlace_KeyPress(KeyAscii As Integer)
If KeyAscii = "13" Then
    'If TxtCta_Enlace = "" Then
        MUESTRA_COD_CTACONT2 TxtCta_Enlace, 1
    'Else
    '    VALIDA_CUENTA TxtCta_Enlace
    'End If
End If
End Sub

Private Sub TxtCtaProvision_KeyPress(KeyAscii As Integer)
If KeyAscii = "13" Then
    'If TxtCtaProvision = "" Then
        MUESTRA_COD_CTACONT2 TxtCtaProvision, 1
    'Else
    '    VALIDA_CUENTA TxtCtaProvision
    'End If
End If

End Sub

Private Sub TxtCtaResultado_KeyPress(KeyAscii As Integer)
If KeyAscii = "13" Then
    'If TxtCtaResultado = "" Then
        MUESTRA_COD_CTACONT2 TxtCtaResultado, 1
    'Else
    '    VALIDA_CUENTA TxtCtaResultado
    'End If
End If
End Sub

Private Sub txtCuentaDes_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        BUSCA_CUENTACONTABLE_0 3
    End If
End Sub

Private Sub txtDes_CtaCont_Debe_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        MUESTRA_COD_CTACONT TxtCod_CtaContDebe, 2, txtDes_CtaCont_Debe
    End If
End Sub

Private Sub txtDes_CtaCont_Haber_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        MUESTRA_COD_CTACONT TxtCod_CtaContHaber, 2, txtDes_CtaCont_Haber
    End If
End Sub

Private Sub txtDes_Cuenta_KeyPress(KeyAscii As Integer)
If KeyAscii = "13" Then
    SendKeys "{TAB}"
End If
End Sub








Private Sub txtDes_TipOrigen_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Call BuscaTipoOrigen(2)
        SendKeys "{TAB}"
    End If
End Sub

Private Sub txtDesCuentaAnioAnterior_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
         BUSCA_CUENTACONTABLE3 3, txtCodCuentaAnioAnterior, txtDesCuentaAnioAnterior
    End If
End Sub

Private Sub TxtNivel_KeyPress(KeyAscii As Integer)
If KeyAscii = "13" Then
    SendKeys "{TAB}"
End If
End Sub


Private Sub TxtNro_Anexo_KeyPress(KeyAscii As Integer)
If KeyAscii = "13" Then
    SendKeys "{TAB}"
End If
End Sub

Private Sub TxtNro_UltItem_KeyPress(KeyAscii As Integer)
If KeyAscii = "13" Then
    SendKeys "{TAB}"
End If

End Sub


Private Sub TxtTipo_Orden_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    If TxtTipo_Orden.Text = "" Then
        CmdTipOrden_Click
    Else
        strSQL = "SELECT Des_Orden as Descripción FROM CN_ORDEN WHERE TIP_ORDEN='" & TxtTipo_Orden & "'"
        TxtDes_Orden = DevuelveCampo(strSQL, cCONNECT)
    End If
    
    SendKeys "{TAB}"

End If
End Sub

Sub MUESTRA_COD_CTACONT(texto As Object, iTipo As Integer, textoDes As Object)
Dim oTipo As New frmBusqGeneral
    Dim rs As New ADODB.Recordset
    Set oTipo.oParent = Me
    
    If iTipo = 1 Then
        oTipo.sQuery = "SELECT Cod_CtaCont AS Codigo, des_ctacont as Descripcion FROM CN_PLANCONTABLE WHERE ANO='" & txtAno & "' and cod_ctacont like '" & RTrim(texto) & "'+'%'"
    Else
        oTipo.sQuery = "SELECT Cod_CtaCont AS Codigo, des_ctacont as Descripcion FROM CN_PLANCONTABLE WHERE ANO='" & txtAno & "' and des_ctacont like '" & RTrim(textoDes) & "'+'%'"
    End If
    oTipo.CARGAR_DATOS
    oTipo.Show 1
    If codigo <> "" Then
        texto = Trim(codigo)
        textoDes.Text = RTrim(descripcion)
        SendKeys "{TAB}"
    End If
    Set oTipo = Nothing
    Set rs = Nothing
End Sub

Function VALIDA_CUENTA(texto As Object)
    
    strSQL = "SELECT COUNT(*) FROM CN_PLANCONTABLE WHERE ano= '" & txtAno.Text & "' and cod_ctacont='" & texto & "'"
    If DevuelveCampo(strSQL, cCONNECT) = 0 Then
        MsgBox "Debe seleccionar cuenta existente"
        texto.SetFocus
        Exit Function
    End If
    SendKeys "{TAB}"
End Function

Sub DEFECTOS()
Me.OptCta_Automatica_No = True
Me.OptAjuste_No = True
Me.OptCentro_Costo_No = True
Me.OptAna_Si = True
OptDocum_Si = True

optSICtaCteDoc = False

If Mid(TxtCod_Cuenta.Text, 1, 1) = "6" Then
    OptCentro_Costo_Si.Value = True
Else
    OptCentro_Costo_No.Value = True
End If
End Sub

Sub MUESTRA_COD_CTACONTSUPERIOR(texto As Object)
Dim oTipo As New frmBusqGeneral
    Dim rs As New ADODB.Recordset
    codigo = ""
    descripcion = ""
    TipoAdd = ""
    Set oTipo.oParent = Me
    oTipo.sQuery = "SELECT Cod_CtaCont AS Codigo, des_ctacont as Descripcion , Naturaleza_CtaCont FROM CN_PLANCONTABLE WHERE ANO='" & txtAno & "' AND Cod_CtaCont LIKE '" & Mid(TxtCod_Cuenta, 1, 2) & "%' AND LEN(COD_CTACONT)<=len('" & TxtCod_Cuenta & "')"
    
    oTipo.CARGAR_DATOS
    oTipo.Show 1
    If codigo <> "" Then
        texto = Trim(codigo)
        txtCod_Naturaleza.Text = TipoAdd
        SendKeys "{TAB}"
    End If
    Set oTipo = Nothing
    Set rs = Nothing
End Sub

Sub Reporte_Plan()
On Error GoTo err:
Dim oo As Object
    Set oo = CreateObject("excel.application")
    oo.workbooks.Open vRuta & "\RptPlanContableNEW.xlt"
    oo.Visible = True
    oo.run "Reporte", Me.gexPlan.ADORecordset, txtAno, cCONNECT
    Set oo = Nothing
Exit Sub
err:
    MsgBox "Error en la Impresion del Plan Contable"
End Sub

Sub Reporte_PlanOO()
On Error GoTo err:
Dim oo As Object, Ruta As String
    
    Ruta = vRuta & "\RptPlanContableNEW.OTS"
    
    Set oo = CreateObject("ooBusiness.Calc")
    oo.OfficeTemplateSheet = Ruta
    oo.OfficeDocumentSheet = Replace(Ruta, ".OTS", Format(Now, "YYYYMMDDHHMMSSMM") & ".ods")
    oo.MacroLibraryName = "Library1"
    oo.MacroModuleName = "Module1"
    oo.MacroName = "Reporte"
    oo.run strSQL, txtAno, cCONNECT
    Set oo = Nothing
    
Exit Sub
err:
    MsgBox "Error en la Impresion del Plan Contable"
End Sub

Private Sub TxtCod_Moneda_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        SendKeys "{TAB}"
    End If
'        If Trim(txtCod_Moneda.Text) = "" Then
'             Call MUESTRA_MONEDAS(3)
'        Else
'            Call MUESTRA_MONEDAS(1)
'        End If
'    End If
End Sub

Sub MUESTRA_MONEDAS(Tipo As Integer)
Dim strSQL As String
    Select Case Tipo
        Case 1:
                strSQL = "SELECT NOM_MONEDA from TG_MONEDA where FLG_TIPMONDOC IN ('1','2') AND COD_MONEDA = '" & TxtCod_Moneda.Text & "'"
                TxtNom_Moneda.Text = Trim(DevuelveCampo(strSQL, cCONNECT))
                MantFunc1.SetFocus
        Case 2, 3:
                Dim oTipo As New frmBusqGeneral
                Dim rs As New ADODB.Recordset
                Set oTipo.oParent = Me
                
                If Tipo = 2 Then
                    oTipo.sQuery = "SELECT cod_moneda as Código, NOM_MONEDA as Descripción FROM TG_MONEDA  WHERE FLG_TIPMONDOC IN ('1','2') AND NOM_MONEDA LIKE '" & Trim(TxtNom_Moneda.Text) & "%'"
                Else
                    oTipo.sQuery = "SELECT cod_moneda as Código, NOM_MONEDA as Descripción FROM TG_MONEDA WHERE FLG_TIPMONDOC IN ('1','2') "
                End If
                
                oTipo.CARGAR_DATOS
                oTipo.Show 1
                If codigo <> "" Then
                    TxtCod_Moneda.Text = Trim(codigo)
                    TxtNom_Moneda.Text = Trim(descripcion)
                    MantFunc1.SetFocus
                End If
                codigo = "": descripcion = ""
                Set oTipo = Nothing
                Set rs = Nothing
    End Select
End Sub


Private Sub txtCuenta_GotFocus()
    SelectionText txtCuenta
End Sub

Private Sub txtCuenta_KeyDown(KeyCode As Integer, Shift As Integer)
If KeyCode = 40 Then
      TxtDes_Cuenta.SetFocus
End If
End Sub

Private Sub txtCuenta_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn And txtCuenta <> "" Then
        If RTrim(txtCuenta.Text) = "" Then
            BUSCA_CUENTACONTABLE_0 3
        Else
            BUSCA_CUENTACONTABLE_0 1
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
        strSQL = "SELECT Cuenta as 'Código', des_ctacont as 'Descripción' " & _
                 "FROM CN_PLANCONTABLE WHERE ano= '" & txtAno.Text & "' and cod_ctacont  like '" & Trim(TxtCod_Cuenta.Text) & "%' ORDER BY cod_ctacont "
                
    Case 2, 3:
            strSQL = "SELECT cod_ctacont AS 'Código', " & _
            " des_ctacont as 'Descripción' " & _
            "FROM CN_PLANCONTABLE  " & _
            "WHERE ano= '" & txtAno.Text & "' and DES_CTACONT LIKE '%" & Trim(Me.TxtDes_Cuenta.Text) _
            & "%' AND DATALENGTH(RTRIM(COD_CTACONT )) = 8 ORDER BY 2"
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
            codigo = .gexLista.Value(.gexLista.Columns("Código").Index)
            descripcion = .gexLista.Value(.gexLista.Columns("Descripción").Index)
        End If
            
        
        If .gexLista.RowCount > 0 And Not .bCancel Then
            txtCuenta = codigo
            txtCuentaDes = descripcion
            funcBuscar.SetFocus
            codigo = "": descripcion = ""
        End If
    End With
    Unload frmBusqGeneral3
    Set frmBusqGeneral3 = Nothing
    Exit Sub
    
errx:
    errores err.Number
End Sub



Private Sub BUSCA_CUENTACONTABLE_0(Tipo As Integer)
On Error GoTo errx
Dim strSQL  As String

    Select Case Tipo
    Case 1:
        strSQL = "SELECT cod_ctacont as 'Código', des_ctacont as 'Descripción' " & _
                 "FROM CN_PLANCONTABLE WHERE ano= '" & txtAno.Text & "' and cod_ctacont  like '" & Trim(txtCuenta.Text) & "%' ORDER BY cod_ctacont "
                
    Case 2, 3:
            strSQL = "SELECT cod_ctacont AS 'Código', " & _
            " des_ctacont as 'Descripción' " & _
            "FROM CN_PLANCONTABLE  " & _
            "WHERE ano= '" & txtAno.Text & "' and DES_CTACONT LIKE '%" & Trim(Me.txtCuentaDes.Text) _
            & "%' ORDER BY 2"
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
            codigo = .gexLista.Value(.gexLista.Columns("Código").Index)
            descripcion = .gexLista.Value(.gexLista.Columns("Descripción").Index)
        End If
            
        
        If .gexLista.RowCount > 0 And Not .bCancel Then
            txtCuenta = codigo
            txtCuentaDes = descripcion
            funcBuscar.SetFocus
            codigo = "": descripcion = ""
        End If
    End With
    Unload frmBusqGeneral3
    Set frmBusqGeneral3 = Nothing
    Exit Sub
    
errx:
    errores err.Number
End Sub




Sub MUESTRA_COD_CTACONT2(texto As Object, iTipo As Integer)
Dim oTipo As New frmBusqGeneral
    Dim rs As New ADODB.Recordset
    Set oTipo.oParent = Me
    
    If iTipo = 1 Then
        oTipo.sQuery = "SELECT Cod_CtaCont AS Codigo, des_ctacont as Descripcion FROM CN_PLANCONTABLE WHERE ANO='" & txtAno & "' and cod_ctacont like '" & RTrim(texto) & "'+'%'"
    End If
    oTipo.CARGAR_DATOS
    oTipo.Show 1
    If codigo <> "" Then
        texto = Trim(codigo)
        SendKeys "{TAB}"
    End If
    Set oTipo = Nothing
    Set rs = Nothing
End Sub


Private Sub CmdSubNaturaleza_Click()
Dim oTipo As New frmBusqGeneral
    Dim rs As New ADODB.Recordset
    Set oTipo.oParent = Me
    oTipo.sQuery = "SELECT SUBNATURALEZA_CTACONT as Código, DES_SUBNATURALEZA as Descripción FROM CN_SUBNATURALEZACUENTA order by DES_SUBNATURALEZA"
    oTipo.CARGAR_DATOS
    oTipo.Show 1
    If codigo <> "" Then
        txtCod_SubNaturaleza.Text = codigo
        txtDes_SubNaturaleza.Text = descripcion
    End If
    Set oTipo = Nothing
    Set rs = Nothing

End Sub
Public Sub BuscaCentroCosto(opcion As Integer)
Dim sField As String, iRows As Long
Dim rstAux As ADODB.Recordset
    
    strSQL = " SELECT RTRIM(Cod_CenCosto) as 'Codigo' , RTRIM(Des_CenCosto) AS 'Descripción' FROM cn_centroCostos WHERE "
    txtCod_CenCosto = Trim(txtCod_CenCosto)
    txtDes_CenCosto = Trim(txtDes_CenCosto)
    Select Case opcion
    Case 1: strSQL = strSQL & " Cod_CenCosto   like '%" & Trim(txtCod_CenCosto.Text) & "%'  "
    Case 2: strSQL = strSQL & " Des_CenCosto  like '%" & Trim(txtDes_CenCosto.Text) & "%' "
    Case 3: strSQL = " SELECT RTRIM(Cod_CenCosto) as 'Codigo' , RTRIM(Des_CenCosto) AS 'Descripción' FROM cn_centroCostos  "
    End Select
    
    
    txtCod_CenCosto = ""
    txtDes_CenCosto = ""
    With frmBusqGeneral
        Set .oParent = Me
        .sQuery = strSQL
        .CARGAR_DATOS
        
        codigo = ""
        descripcion = ""
        
        iRows = .DGridLista.RowCount
        Set rstAux = .DGridLista.ADORecordset
        If .DGridLista.RowCount > 1 Then
            .Show vbModal
        ElseIf .DGridLista.RowCount = 1 Then
            codigo = .DGridLista.Value(.DGridLista.Columns("CODIGO").Index)
            descripcion = .DGridLista.Value(.DGridLista.Columns("DESCRIPCIóN").Index)
        End If
        
        If codigo <> "" Then
            txtCod_CenCosto = RTrim(codigo)
            txtDes_CenCosto = RTrim(descripcion)
        End If
        
            MantFunc1.SetFocus
    End With
    Unload frmBusqGeneral
    Set frmBusqGeneral = Nothing
    rstAux.Close
    Set rstAux = Nothing
End Sub

'****************************************************************************************************************************************************************
'==> UNIDAD
'****************************************************************************************************************************************************************
Private Sub txtCodUnidad_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Trim(txtCodUnidad.Text) = "" Then Call MUESTRA_UNIDAD(1) _
        Else Call MUESTRA_UNIDAD(2)
    End If
End Sub

Private Sub txtDesUnidad_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Trim(txtDesUnidad.Text) = "" Then Call MUESTRA_UNIDAD(1) _
        Else Call MUESTRA_UNIDAD(2)
    End If
End Sub

Public Sub MUESTRA_UNIDAD(opcion As Integer)
    Dim sField As String, iRows As Long
    Dim rstAux As ADODB.Recordset
    
    strSQL = " SELECT COD_UNIDAD AS CODIGO, DESCRIPCION FROM CN_UNIDADES_NEGOCIO  WHERE "
    txtCodUnidad = Trim(txtCodUnidad)
    txtDesUnidad = Trim(txtDesUnidad)
    Select Case opcion
        Case 1: strSQL = strSQL & " COD_UNIDAD like '%" & Trim(txtCodUnidad.Text) & "%'"
        Case 2: strSQL = strSQL & " DESCRIPCION  like '%" & Trim(txtDesUnidad.Text) & "%'"
    End Select
    
    txtCodUnidad = "": txtDesUnidad = ""
    With frmBusqGeneral
        Set .oParent = Me
        .sQuery = strSQL: .CARGAR_DATOS
        
        codigo = "": descripcion = ""
        iRows = .DGridLista.RowCount
        Set rstAux = .DGridLista.ADORecordset
        If .DGridLista.RowCount > 1 Then
            .Show vbModal
        ElseIf .DGridLista.RowCount = 1 Then
            codigo = .DGridLista.Value(.DGridLista.Columns("CODIGO").Index)
            descripcion = .DGridLista.Value(.DGridLista.Columns("DESCRIPCION").Index)
        ElseIf .DGridLista.RowCount = 0 Then
            MsgBox "No se han encontrado registrados.....", vbExclamation, Me.Caption
        End If
        
        If codigo <> "" Then
            txtCodUnidad = RTrim(codigo)
            txtDesUnidad = RTrim(descripcion)
        End If
        txtCodUnidadProd.SetFocus
    End With
    Unload frmBusqGeneral
    Set frmBusqGeneral = Nothing
    rstAux.Close
    Set rstAux = Nothing
End Sub

'****************************************************************************************************************************************************************
'==> UNIDAD DE PRODUCCION
'****************************************************************************************************************************************************************
Private Sub txtCodUnidadProd_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Trim(txtCodUnidadProd.Text) = "" Then Call MUESTRA_UNIDAD_PRODUCCION(1) _
        Else Call MUESTRA_UNIDAD_PRODUCCION(2)
    End If
End Sub

Private Sub txtDesUnidadProd_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Trim(txtDesUnidadProd.Text) = "" Then Call MUESTRA_UNIDAD_PRODUCCION(1) _
        Else Call MUESTRA_UNIDAD_PRODUCCION(2)
    End If
End Sub

Public Sub MUESTRA_UNIDAD_PRODUCCION(opcion As Integer)
    If Len(Trim(txtCodUnidad)) = 0 Then
        MsgBox "Debe de ingresar la unidad para poder hacer el filtro" & vbNewLine & _
               "de unidades de producción.....", vbExclamation, Me.Caption
        txtCodUnidad.SetFocus
        Exit Sub
    End If

    Dim sField As String, iRows As Long
    Dim rstAux As ADODB.Recordset
    
    strSQL = "SELECT COD_UNIDAD_PRODUCCION AS CODIGO, DESCRIPCION  FROM CN_UNIDADES_NEGOCIO_DETALLE WHERE COD_UNIDAD = '" & txtCodUnidad & "' AND "
    txtCodUnidadProd = Trim(txtCodUnidadProd)
    txtDesUnidadProd = Trim(txtDesUnidadProd)
    Select Case opcion
        Case 1: strSQL = strSQL & " COD_UNIDAD_PRODUCCION like '%" & Trim(txtCodUnidadProd.Text) & "%'"
        Case 2: strSQL = strSQL & " DESCRIPCION  like '%" & Trim(txtDesUnidadProd.Text) & "%'"
    End Select
    
    txtCodUnidadProd = "": txtDesUnidadProd = ""
    With frmBusqGeneral
        Set .oParent = Me
        .sQuery = strSQL: .CARGAR_DATOS
        
        codigo = "": descripcion = ""
        iRows = .DGridLista.RowCount
        Set rstAux = .DGridLista.ADORecordset
        If .DGridLista.RowCount > 1 Then
            .Show vbModal
        ElseIf .DGridLista.RowCount = 1 Then
            codigo = .DGridLista.Value(.DGridLista.Columns("CODIGO").Index)
            descripcion = .DGridLista.Value(.DGridLista.Columns("DESCRIPCION").Index)
        ElseIf .DGridLista.RowCount = 0 Then
            MsgBox "No se han encontrado registrados.....", vbExclamation, Me.Caption
        End If
        
        If codigo <> "" Then
            txtCodUnidadProd = RTrim(codigo)
            txtDesUnidadProd = RTrim(descripcion)
        End If
        txtCodBalance.SetFocus
    End With
    Unload frmBusqGeneral
    Set frmBusqGeneral = Nothing
    rstAux.Close
    Set rstAux = Nothing
End Sub

'****************************************************************************************************************************************************************
'==> SECCIONES BALANCE
'****************************************************************************************************************************************************************
Private Sub txtCodBalance_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Trim(txtCodBalance.Text) = "" Then Call MUESTRA_SECCIONES_BALANCE(1) _
        Else Call MUESTRA_SECCIONES_BALANCE(2)
    End If
End Sub

Private Sub txtDesBalance_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Trim(txtDesBalance.Text) = "" Then Call MUESTRA_SECCIONES_BALANCE(1) _
        Else Call MUESTRA_SECCIONES_BALANCE(2)
    End If
End Sub

Public Sub MUESTRA_SECCIONES_BALANCE(opcion As Integer)
    Dim sField As String, iRows As Long
    Dim rstAux As ADODB.Recordset
    
    strSQL = "SELECT COD_SECCION_BALANCE AS CODIGO, DESCRIPCION FROM CN_SECCION_BALANCE WHERE COD_SECCION_BALANCE < 90 AND "
    txtCodBalance = Trim(txtCodBalance)
    txtDesBalance = Trim(txtDesBalance)
    Select Case opcion
        Case 1: strSQL = strSQL & " COD_SECCION_BALANCE like '%" & Trim(txtCodBalance.Text) & "%' ORDER BY ORDEN"
        Case 2: strSQL = strSQL & " DESCRIPCION  like '%" & Trim(txtDesBalance.Text) & "%' ORDER BY ORDEN"
    End Select
    
    txtCodBalance = "": txtDesBalance = ""
    With frmBusqGeneral
        Set .oParent = Me
        .sQuery = strSQL: .CARGAR_DATOS
        
        codigo = "": descripcion = ""
        iRows = .DGridLista.RowCount
        Set rstAux = .DGridLista.ADORecordset
        If .DGridLista.RowCount > 1 Then
            .Show vbModal
        ElseIf .DGridLista.RowCount = 1 Then
            codigo = .DGridLista.Value(.DGridLista.Columns("CODIGO").Index)
            descripcion = .DGridLista.Value(.DGridLista.Columns("DESCRIPCION").Index)
        ElseIf .DGridLista.RowCount = 0 Then
            MsgBox "No se han encontrado registrados.....", vbExclamation, Me.Caption
        End If
        
        If codigo <> "" Then
            txtCodBalance = RTrim(codigo)
            txtDesBalance = RTrim(descripcion)
        End If
        txtCodLinBalance.SetFocus
    End With
    Unload frmBusqGeneral
    Set frmBusqGeneral = Nothing
    rstAux.Close
    Set rstAux = Nothing
End Sub

'****************************************************************************************************************************************************************
'==> SECCIONES BALANCE GASTO
'****************************************************************************************************************************************************************
Private Sub txtCodBalanceGastos_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Trim(txtCodBalanceGastos.Text) = "" Then Call MUESTRA_SECCIONES_BALANCE_GASTOS(1) _
        Else Call MUESTRA_SECCIONES_BALANCE_GASTOS(2)
    End If
End Sub

Private Sub txtDesBalanceGastos_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Trim(txtDesBalanceGastos.Text) = "" Then Call MUESTRA_SECCIONES_BALANCE_GASTOS(1) _
        Else Call MUESTRA_SECCIONES_BALANCE_GASTOS(2)
    End If
End Sub

Public Sub MUESTRA_SECCIONES_BALANCE_GASTOS(opcion As Integer)
    Dim sField As String, iRows As Long
    Dim rstAux As ADODB.Recordset
    
    strSQL = "SELECT COD_SECCION_BALANCE AS CODIGO, DESCRIPCION FROM CN_SECCION_BALANCE WHERE "
    txtCodBalanceGastos = Trim(txtCodBalanceGastos)
    txtDesBalanceGastos = Trim(txtDesBalanceGastos)
    Select Case opcion
        Case 1: strSQL = strSQL & " COD_SECCION_BALANCE like '%" & Trim(txtCodBalanceGastos.Text) & "%' ORDER BY ORDEN"
        Case 2: strSQL = strSQL & " DESCRIPCION  like '%" & Trim(txtDesBalanceGastos.Text) & "%' ORDER BY ORDEN"
    End Select
    
    txtCodBalanceGastos = "": txtDesBalanceGastos = ""
    With frmBusqGeneral
        Set .oParent = Me
        .sQuery = strSQL: .CARGAR_DATOS
        
        codigo = "": descripcion = ""
        iRows = .DGridLista.RowCount
        Set rstAux = .DGridLista.ADORecordset
        If .DGridLista.RowCount > 1 Then
            .Show vbModal
        ElseIf .DGridLista.RowCount = 1 Then
            codigo = .DGridLista.Value(.DGridLista.Columns("CODIGO").Index)
            descripcion = .DGridLista.Value(.DGridLista.Columns("DESCRIPCION").Index)
        ElseIf .DGridLista.RowCount = 0 Then
            MsgBox "No se han encontrado registrados.....", vbExclamation, Me.Caption
        End If
        
        If codigo <> "" Then
            txtCodBalanceGastos = RTrim(codigo)
            txtDesBalanceGastos = RTrim(descripcion)
        End If
        txtCodLinBalanceGasto.SetFocus
    End With
    Unload frmBusqGeneral
    Set frmBusqGeneral = Nothing
    rstAux.Close
    Set rstAux = Nothing
End Sub


'****************************************************************************************************************************************************************
'==> LINEA BALANCE
'****************************************************************************************************************************************************************
Private Sub txtCodLinBalance_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Trim(txtCodLinBalance.Text) = "" Then Call MUESTRA_LINEAS_BALANCE(1) _
        Else Call MUESTRA_LINEAS_BALANCE(2)
    End If
End Sub

Private Sub txtDesLinBalance_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Trim(txtDesLinBalance.Text) = "" Then Call MUESTRA_LINEAS_BALANCE(1) _
        Else Call MUESTRA_LINEAS_BALANCE(2)
    End If
End Sub

Private Sub txtCodLinBalanceGasto_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Trim(txtCodLinBalanceGasto.Text) = "" Then Call MUESTRA_LINEAS_BALANCEGASTO(1) _
        Else Call MUESTRA_LINEAS_BALANCEGASTO(2)
    End If
End Sub

Private Sub txtDesLinBalanceGasto_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Trim(txtDesLinBalanceGasto.Text) = "" Then Call MUESTRA_LINEAS_BALANCE(1) _
        Else Call MUESTRA_LINEAS_BALANCEGASTO(2)
    End If
End Sub

Public Sub MUESTRA_LINEAS_BALANCE(opcion As Integer)
     If Len(Trim(txtCodBalance)) = 0 Then
        MsgBox "Debe de ingresar la sección de balance para poder hacer el" & vbNewLine & _
               "filtro de lineas de balance.....", vbExclamation, Me.Caption
        txtCodBalance.SetFocus
        txtDesBalance.Text = ""
        Exit Sub
    End If

    Dim sField As String, iRows As Long
    Dim rstAux As ADODB.Recordset
    
    strSQL = "SELECT LINEA_SECCION AS CODIGO, DESCRIPCION FROM Cn_Seccion_Balance_Lineas WHERE COD_SECCION_BALANCE = '" & txtCodBalance.Text & "' AND "
    txtCodLinBalance = Trim(txtCodLinBalance)
    txtDesLinBalance = Trim(txtDesLinBalance)
    Select Case opcion
        Case 1: strSQL = strSQL & " LINEA_SECCION like '%" & Trim(txtCodLinBalance.Text) & "%'"
        Case 2: strSQL = strSQL & " DESCRIPCION  like '%" & Trim(txtDesLinBalance.Text) & "%'"
    End Select
    
    txtCodLinBalance = "": txtDesLinBalance = ""
    With frmBusqGeneral
        Set .oParent = Me
        .sQuery = strSQL: .CARGAR_DATOS
        
        codigo = "": descripcion = ""
        iRows = .DGridLista.RowCount
        Set rstAux = .DGridLista.ADORecordset
        If .DGridLista.RowCount > 1 Then
            .Show vbModal
        ElseIf .DGridLista.RowCount = 1 Then
            codigo = .DGridLista.Value(.DGridLista.Columns("CODIGO").Index)
            descripcion = .DGridLista.Value(.DGridLista.Columns("DESCRIPCION").Index)
        ElseIf .DGridLista.RowCount = 0 Then
            MsgBox "No se han encontrado registrados para la sección indicada.....", vbExclamation, Me.Caption
        End If
        
        If codigo <> "" Then
            txtCodLinBalance = RTrim(codigo)
            txtDesLinBalance = RTrim(descripcion)
        End If
        
        MantFunc1.SetFocus
    End With
    Unload frmBusqGeneral
    Set frmBusqGeneral = Nothing
    rstAux.Close
    Set rstAux = Nothing
End Sub


Public Sub MUESTRA_LINEAS_BALANCEGASTO(opcion As Integer)
     If Len(Trim(txtCodBalanceGastos)) = 0 Then
        MsgBox "Debe de ingresar la sección de balance para poder hacer el" & vbNewLine & _
               "filtro de lineas de balance.....", vbExclamation, Me.Caption
        txtCodBalanceGastos.SetFocus
        txtDesBalanceGastos.Text = ""
        Exit Sub
    End If

    Dim sField As String, iRows As Long
    Dim rstAux As ADODB.Recordset
    
    strSQL = "SELECT LINEA_SECCION AS CODIGO, DESCRIPCION FROM Cn_Seccion_Balance_Lineas WHERE COD_SECCION_BALANCE = '" & txtCodBalanceGastos.Text & "' AND "
    txtCodLinBalanceGasto = Trim(txtCodLinBalanceGasto)
    txtDesLinBalanceGasto = Trim(txtDesLinBalanceGasto)
    Select Case opcion
        Case 1: strSQL = strSQL & " LINEA_SECCION like '%" & Trim(txtCodLinBalanceGasto.Text) & "%'"
        Case 2: strSQL = strSQL & " DESCRIPCION  like '%" & Trim(txtDesLinBalanceGasto.Text) & "%'"
    End Select
    
    txtCodLinBalanceGasto = "": txtDesLinBalanceGasto = ""
    With frmBusqGeneral
        Set .oParent = Me
        .sQuery = strSQL: .CARGAR_DATOS
        
        codigo = "": descripcion = ""
        iRows = .DGridLista.RowCount
        Set rstAux = .DGridLista.ADORecordset
        If .DGridLista.RowCount > 1 Then
            .Show vbModal
        ElseIf .DGridLista.RowCount = 1 Then
            codigo = .DGridLista.Value(.DGridLista.Columns("CODIGO").Index)
            descripcion = .DGridLista.Value(.DGridLista.Columns("DESCRIPCION").Index)
        ElseIf .DGridLista.RowCount = 0 Then
            MsgBox "No se han encontrado registrados para la sección indicada.....", vbExclamation, Me.Caption
        End If
        
        If codigo <> "" Then
            txtCodLinBalanceGasto = RTrim(codigo)
            txtDesLinBalanceGasto = RTrim(descripcion)
        End If
        
        MantFunc1.SetFocus
    End With
    Unload frmBusqGeneral
    Set frmBusqGeneral = Nothing
    rstAux.Close
    Set rstAux = Nothing
End Sub


'****************************************************************************************************************************************************************
'==> BOTONES INFERIORES
'****************************************************************************************************************************************************************
Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "IMPPC"
            If MsgBox("Desea Imprimir usando Microsoft Excel?", vbQuestion + vbYesNo, "Imprimir Plan Contable") = vbYes Then
                Call Reporte_Plan
            Else
                Call Reporte_PlanOO
            End If
        Case "VERDETDIS": Call VerDetalleDistribucion
        Case "ASOCTACOST": Call AsociarCtaCosto
        Case "VERDISTCOSTOAREA": Call Vder_Distribucion_CostosXArea
        Case "SALIR": Unload Me
        Case "IMPDISTNEG"
        fraDistribucion.Visible = True
        TxtAnio.SetFocus
        TxtAnio.Text = Format(Date, "yyyy")
        Case "MAESTASP"
          With FrmMantAspecto
          .carga_grid
          End With
          FrmMantAspecto.Show 1
          
        Case "DEPRECIACION"
        If Mid(Trim(gexPlan.Value(gexPlan.Columns("cod_ctacont").Index)), 1, 2) = "33" Then
          frmActPorDepreciacion.txtPorcentaje = Format(Trim(gexPlan.Value(gexPlan.Columns("Por_Depreciacion_Anual").Index)), "#,##0.000")
          
          frmActPorDepreciacion.txtCuentaDebe = Trim(gexPlan.Value(gexPlan.Columns("Cod_CtaCont_Depreciacion_Debe").Index))
          strSQL = "SELECT  des_ctacont FROM CN_PLANCONTABLE WHERE ano= '" & Trim(gexPlan.Value(gexPlan.Columns("ano").Index)) & "' and cod_ctacont  = '" & Trim(gexPlan.Value(gexPlan.Columns("Cod_CtaCont_Depreciacion_Debe").Index)) & "' ORDER BY cod_ctacont "
          frmActPorDepreciacion.txtCuentaDesDebe = DevuelveCampo(strSQL, cCONNECT)
          frmActPorDepreciacion.txtCuentaHaber = Trim(gexPlan.Value(gexPlan.Columns("Cod_CtaCont_Depreciacion_haber").Index))
          strSQL = "SELECT  des_ctacont FROM CN_PLANCONTABLE WHERE ano= '" & Trim(gexPlan.Value(gexPlan.Columns("ano").Index)) & "' and cod_ctacont  = '" & Trim(gexPlan.Value(gexPlan.Columns("Cod_CtaCont_Depreciacion_haber").Index)) & "' ORDER BY cod_ctacont "
          frmActPorDepreciacion.txtCuentaDesHaber = DevuelveCampo(strSQL, cCONNECT)
          
          frmActPorDepreciacion.sAno = Trim(gexPlan.Value(gexPlan.Columns("ano").Index))
          frmActPorDepreciacion.sCodCtaCont = Trim(gexPlan.Value(gexPlan.Columns("cod_ctacont").Index))
          frmActPorDepreciacion.Show 1
          Set frmActPorDepreciacion = Nothing
          carga_grid
        End If
       
        Case "MAEASAN"
          With FrmMantAspectoAnual
            .txtAno.Text = txtAno.Text
            .anio = txtAno.Text
          .carga_grid
          End With
          FrmMantAspectoAnual.Show 1
    Case "CIERRE"
        If gexPlan.RowCount = 0 Then Exit Sub
        If gexPlan.Value(gexPlan.Columns("Flg_Control_Cierre_Mensual_Cuenta").Index) = "S" Then
            chkControlCierre.Value = "1"
        Else
            chkControlCierre.Value = "0"
        End If
        
        Me.fraCierre.Visible = True
        
    Case "PORCDISTRIBGAS"
        If gexPlan.RowCount = 0 Then Exit Sub
        FrmDatosCostos.strAnio = Trim(txtAno.Text)
        FrmDatosCostos.strCuenta_conta = Trim(gexPlan.Value(gexPlan.Columns("cod_ctacont").Index))
        FrmDatosCostos.carga_grid
        FrmDatosCostos.Show 1
        
    End Select
End Sub


Private Sub Vder_Distribucion_CostosXArea()
    If gexPlan.RowCount = 0 Then Exit Sub
    With FrmVerDistribucion_CostoXArea
       ' .Ano = Trim(gexPlan.Value(gexPlan.Columns("ANO").Index))
        .CTA_CONTABLE = Trim(gexPlan.Value(gexPlan.Columns("COD_CTACONT").Index))
        '.txtCuentaDes = Trim(gexPlan.Value(gexPlan.Columns("DES_CTACONT").Index))
        .Show 1
    End With
End Sub

Private Sub VerDetalleDistribucion()
    If gexPlan.RowCount = 0 Then Exit Sub
    With FrmPlanContable_DetDistribucion
        .Ano = Trim(gexPlan.Value(gexPlan.Columns("ANO").Index))
        .CTA_CONTABLE = Trim(gexPlan.Value(gexPlan.Columns("COD_CTACONT").Index))
        .txtCuentaDes = Trim(gexPlan.Value(gexPlan.Columns("DES_CTACONT").Index))
        .Show 1
    End With
End Sub

Private Sub AsociarCtaCosto()
    If gexPlan.RowCount = 0 Then Exit Sub
    With frmAsoCtaCost
        .Ano = Trim(gexPlan.Value(gexPlan.Columns("ANO").Index))
        .cuenta = Trim(gexPlan.Value(gexPlan.Columns("COD_CTACONT").Index))
        .lblAno.Caption = Trim(gexPlan.Value(gexPlan.Columns("ANO").Index))
        .lblCuenta.Caption = Trim(gexPlan.Value(gexPlan.Columns("COD_CTACONT").Index))
        .lblCuentaDes.Caption = Trim(gexPlan.Value(gexPlan.Columns("DES_CTACONT").Index))
        .Show 1
    End With
    
End Sub

Private Sub ControlCierre()
On Error GoTo errx
Dim vresp As Variant

vresp = MsgBox("Esta seguro de realizar el proceso ?", vbQuestion + vbYesNo, "confirmación")
If vresp = vbNo Then Exit Sub

If gexPlan.RowCount > 0 Then
    ExecuteSQL cCONNECT, "CN_MAN_PLANCONTABLE_CONTROL_CIERRE_MENSUAL_CUENTA '" & TxtAnio & "','" & Trim(gexPlan.Value(gexPlan.Columns("COD_CTACONT").Index)) & "','" & IIf(chkControlCierre.Value = "1", "S", "N") & "','" & vusu & "'"
    MsgBox "Proceso culminó satisfactoriamente", vbOKOnly, "Proceso concluido"
End If
Me.fraCierre.Visible = False

Exit Sub
errx:
    errores err.Number
    Me.fraCierre.Visible = False
End Sub
