VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.ocx"
Begin VB.Form frmShowCtaCte 
   Caption         =   "Consulta Cuenta Corriente - Tesoreria"
   ClientHeight    =   9480
   ClientLeft      =   120
   ClientTop       =   1020
   ClientWidth     =   14985
   Icon            =   "frmShowCtaCte.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   9480
   ScaleWidth      =   14985
   Begin VB.Frame fra_origen 
      Height          =   3540
      Left            =   3705
      TabIndex        =   44
      Top             =   5430
      Visible         =   0   'False
      Width           =   5955
      Begin VB.CheckBox chkResumido 
         Alignment       =   1  'Right Justify
         Caption         =   "Resumido"
         Height          =   270
         Left            =   225
         TabIndex        =   66
         Top             =   1980
         Width           =   1200
      End
      Begin VB.CheckBox chkHonorarios 
         Alignment       =   1  'Right Justify
         Caption         =   "Incluye R.Honor"
         Height          =   255
         Left            =   4350
         TabIndex        =   65
         Top             =   1650
         Value           =   1  'Checked
         Width           =   1455
      End
      Begin VB.CheckBox ChkLetras 
         Alignment       =   1  'Right Justify
         Caption         =   "Incluye Letras"
         Height          =   255
         Left            =   4350
         TabIndex        =   64
         Top             =   1365
         Value           =   1  'Checked
         Width           =   1455
      End
      Begin VB.TextBox txtRuc2 
         BackColor       =   &H80000014&
         Height          =   285
         Left            =   3090
         MaxLength       =   11
         TabIndex        =   62
         Top             =   240
         Width           =   1320
      End
      Begin VB.TextBox TxtCod_TipoAnxo 
         Height          =   315
         Left            =   1185
         MaxLength       =   1
         TabIndex        =   60
         Text            =   "P"
         Top             =   660
         Width           =   240
      End
      Begin VB.TextBox TxtCod_Anxo 
         Height          =   315
         Left            =   1455
         TabIndex        =   59
         Top             =   660
         Width           =   525
      End
      Begin VB.TextBox TxtDes_Anxo 
         Height          =   315
         Left            =   2025
         TabIndex        =   58
         Top             =   660
         Width           =   3810
      End
      Begin VB.TextBox Txt_Origen 
         Height          =   300
         Left            =   1185
         TabIndex        =   53
         Top             =   1095
         Width           =   615
      End
      Begin VB.TextBox Txt_Descripcion 
         Height          =   300
         Left            =   1875
         TabIndex        =   52
         Top             =   1095
         Width           =   2415
      End
      Begin VB.CommandButton Cmd_Imprimir 
         Caption         =   "&Imprimir"
         Height          =   375
         Left            =   1725
         TabIndex        =   51
         Top             =   3045
         Width           =   1215
      End
      Begin VB.CommandButton Cmd_Cancelar 
         Caption         =   "&Cancelar"
         Height          =   375
         Left            =   3045
         TabIndex        =   50
         Top             =   3045
         Width           =   1095
      End
      Begin VB.TextBox Txt_Tipo 
         BackColor       =   &H80000014&
         Height          =   300
         Left            =   1215
         MaxLength       =   2
         TabIndex        =   49
         Top             =   1485
         Width           =   360
      End
      Begin VB.TextBox Txt_Destipo 
         BackColor       =   &H80000014&
         Height          =   300
         Left            =   1590
         MaxLength       =   30
         TabIndex        =   48
         Top             =   1485
         Width           =   2700
      End
      Begin VB.Frame Frame2 
         Caption         =   "Ordenado"
         Height          =   615
         Left            =   1260
         TabIndex        =   45
         Top             =   2265
         Width           =   3390
         Begin VB.OptionButton optProv 
            Caption         =   "&Proveedor"
            Height          =   255
            Left            =   480
            TabIndex        =   47
            Top             =   240
            Value           =   -1  'True
            Width           =   1155
         End
         Begin VB.OptionButton optDocumento 
            Caption         =   "&R.U.C."
            Height          =   255
            Left            =   1800
            TabIndex        =   46
            Top             =   240
            Width           =   1215
         End
      End
      Begin MSComCtl2.DTPicker DTPFecha 
         Height          =   300
         Left            =   1170
         TabIndex        =   56
         Top             =   240
         Width           =   1290
         _ExtentX        =   2275
         _ExtentY        =   529
         _Version        =   393216
         Format          =   131072001
         CurrentDate     =   38374
      End
      Begin VB.Label Label14 
         Caption         =   "Ruc :"
         Height          =   180
         Left            =   2610
         TabIndex        =   63
         Tag             =   "Anexo Type"
         Top             =   300
         Width           =   435
      End
      Begin VB.Label Label13 
         Caption         =   "Proveedor :"
         Height          =   255
         Left            =   225
         TabIndex        =   61
         Top             =   720
         Width           =   885
      End
      Begin VB.Label Label11 
         Caption         =   "Fecha Maxima: "
         Height          =   375
         Left            =   225
         TabIndex        =   57
         Top             =   210
         Width           =   720
      End
      Begin VB.Label Label7 
         AutoSize        =   -1  'True
         Caption         =   "Origen"
         Height          =   195
         Left            =   240
         TabIndex        =   55
         Top             =   1095
         Width           =   465
      End
      Begin VB.Label Label12 
         Caption         =   "Tipo Documento:"
         Height          =   390
         Left            =   240
         TabIndex        =   54
         Tag             =   "Document Type"
         Top             =   1395
         Width           =   930
      End
   End
   Begin VB.Frame FraBuscar 
      Caption         =   "Argumentos de Búsqueda"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   2325
      Left            =   0
      TabIndex        =   1
      Top             =   0
      Width           =   14865
      Begin VB.CommandButton cmdImprimirTodos 
         Caption         =   "Imprimir &Todos"
         Height          =   315
         Left            =   10245
         TabIndex        =   43
         Top             =   1140
         Width           =   1545
      End
      Begin VB.CommandButton cmdImpDetallado 
         Caption         =   "Imprimir &Detallado"
         Height          =   315
         Left            =   10245
         TabIndex        =   42
         Top             =   480
         Width           =   1545
      End
      Begin VB.TextBox TxtDsoles 
         Appearance      =   0  'Flat
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FF0000&
         Height          =   360
         Left            =   13320
         Locked          =   -1  'True
         TabIndex        =   38
         Top             =   120
         Width           =   1455
      End
      Begin VB.TextBox Txt_dmoneda 
         Appearance      =   0  'Flat
         BeginProperty DataFormat 
            Type            =   1
            Format          =   "#,##0.00"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   10250
            SubFormatType   =   1
         EndProperty
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FF0000&
         Height          =   360
         Left            =   13320
         Locked          =   -1  'True
         TabIndex        =   37
         Top             =   840
         Width           =   1455
      End
      Begin VB.TextBox TxtDolares 
         Appearance      =   0  'Flat
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FF0000&
         Height          =   360
         Left            =   13320
         Locked          =   -1  'True
         TabIndex        =   36
         Top             =   480
         Width           =   1455
      End
      Begin FunctionsButtons.FunctButt FunctButt1 
         Height          =   540
         Left            =   12000
         TabIndex        =   35
         Top             =   1250
         Width           =   2550
         _ExtentX        =   4498
         _ExtentY        =   953
         Custom          =   $"frmShowCtaCte.frx":000C
         Orientacion     =   0
         Style           =   0
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1200
         ControlHeigth   =   520
         ControlSeparator=   110
      End
      Begin VB.OptionButton optDocRef 
         Caption         =   "Documento Referencia"
         Height          =   255
         Left            =   2175
         TabIndex        =   34
         Top             =   1950
         Width           =   2010
      End
      Begin VB.CommandButton cmdImprimir 
         Caption         =   "&Imprimir"
         Height          =   315
         Left            =   10245
         TabIndex        =   33
         Top             =   150
         Width           =   1545
      End
      Begin VB.CommandButton cmdVerDetalle 
         Caption         =   "&Ver Detalle"
         Height          =   315
         Left            =   10245
         TabIndex        =   32
         Top             =   795
         Width           =   1545
      End
      Begin VB.TextBox txtNum_Docum 
         Alignment       =   2  'Center
         BackColor       =   &H80000014&
         Height          =   330
         Left            =   10395
         MaxLength       =   15
         TabIndex        =   31
         Top             =   1950
         Width           =   1400
      End
      Begin VB.TextBox txtSer_Docum 
         Alignment       =   2  'Center
         BackColor       =   &H80000014&
         Height          =   330
         Left            =   8820
         MaxLength       =   4
         TabIndex        =   30
         Top             =   1950
         Width           =   640
      End
      Begin VB.TextBox txtCod_TipDoc 
         BackColor       =   &H80000014&
         Height          =   330
         Left            =   5490
         MaxLength       =   2
         TabIndex        =   3
         Text            =   "FA"
         Top             =   1950
         Width           =   360
      End
      Begin VB.TextBox txtDes_TipDoc 
         BackColor       =   &H80000014&
         Height          =   330
         Left            =   5850
         MaxLength       =   30
         TabIndex        =   2
         Top             =   1950
         Width           =   1845
      End
      Begin VB.CommandButton cmdBuscar 
         Caption         =   "&Buscar"
         Height          =   435
         Left            =   7935
         TabIndex        =   26
         Top             =   240
         Width           =   1545
      End
      Begin VB.OptionButton opPendiente 
         Caption         =   "Pendientes"
         Height          =   255
         Left            =   120
         TabIndex        =   25
         Top             =   1100
         Value           =   -1  'True
         Width           =   1095
      End
      Begin VB.OptionButton oprCanceladas 
         Caption         =   "Canceladas"
         Height          =   255
         Left            =   1320
         TabIndex        =   24
         Top             =   1100
         Width           =   1215
      End
      Begin VB.OptionButton opTodas 
         Caption         =   "Todas"
         Height          =   255
         Left            =   2520
         TabIndex        =   23
         Top             =   1100
         Width           =   855
      End
      Begin VB.Frame frProveedor 
         BorderStyle     =   0  'None
         Caption         =   "Frame2"
         Height          =   495
         Left            =   120
         TabIndex        =   12
         Top             =   600
         Width           =   7215
         Begin VB.TextBox txtDes_Anexo 
            BackColor       =   &H80000014&
            Height          =   285
            Left            =   3000
            MaxLength       =   30
            TabIndex        =   15
            Top             =   120
            Width           =   4155
         End
         Begin VB.TextBox txtCod_Anexo 
            BackColor       =   &H80000014&
            Height          =   285
            Left            =   2385
            MaxLength       =   4
            TabIndex        =   16
            Top             =   120
            Width           =   600
         End
         Begin VB.TextBox txtCod_TipAne 
            BackColor       =   &H80000014&
            Height          =   285
            Left            =   2010
            MaxLength       =   2
            TabIndex        =   14
            Top             =   120
            Width           =   360
         End
         Begin VB.TextBox txtRuc 
            BackColor       =   &H80000014&
            Height          =   285
            Left            =   600
            MaxLength       =   11
            TabIndex        =   13
            Top             =   120
            Width           =   1200
         End
         Begin VB.Label Label8 
            Caption         =   "Ruc :"
            Height          =   180
            Left            =   120
            TabIndex        =   18
            Tag             =   "Anexo Type"
            Top             =   135
            Width           =   435
         End
         Begin VB.Label Label3 
            AutoSize        =   -1  'True
            Caption         =   "/"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   240
            Left            =   1875
            TabIndex        =   17
            Tag             =   "Anexo Type"
            Top             =   135
            Width           =   90
         End
      End
      Begin VB.Frame Frame3 
         Height          =   615
         Left            =   120
         TabIndex        =   9
         Top             =   0
         Width           =   7215
         Begin VB.OptionButton optProveedor 
            Caption         =   "Proveedor"
            Height          =   195
            Left            =   240
            TabIndex        =   11
            Top             =   240
            Value           =   -1  'True
            Width           =   1095
         End
         Begin VB.OptionButton optGrupo 
            Caption         =   "Grupo"
            Height          =   195
            Left            =   5640
            TabIndex        =   10
            Top             =   240
            Width           =   1095
         End
      End
      Begin VB.Frame frGrupo 
         BorderStyle     =   0  'None
         Caption         =   "Frame2"
         Height          =   495
         Left            =   120
         TabIndex        =   5
         Top             =   600
         Visible         =   0   'False
         Width           =   7215
         Begin VB.TextBox txtDes_Grupo 
            BackColor       =   &H80000014&
            Height          =   285
            Left            =   1560
            MaxLength       =   30
            TabIndex        =   7
            Top             =   120
            Width           =   5595
         End
         Begin VB.TextBox txtCod_Grupo 
            BackColor       =   &H80000014&
            Height          =   285
            Left            =   825
            MaxLength       =   4
            TabIndex        =   6
            Top             =   120
            Width           =   600
         End
         Begin VB.Label Label2 
            Caption         =   "Grupo :"
            Height          =   180
            Left            =   120
            TabIndex        =   8
            Tag             =   "Anexo Type"
            Top             =   135
            Width           =   555
         End
      End
      Begin VB.OptionButton optDocumEspecifico 
         Caption         =   "Documento Específico"
         Height          =   255
         Left            =   120
         TabIndex        =   4
         Top             =   1950
         Width           =   2010
      End
      Begin VB.Frame Frame1 
         BorderStyle     =   0  'None
         Height          =   465
         Left            =   3480
         TabIndex        =   19
         Top             =   960
         Width           =   6135
         Begin MSComCtl2.DTPicker dtpFecEmiIni 
            Height          =   315
            Left            =   1860
            TabIndex        =   20
            Top             =   120
            Width           =   2025
            _ExtentX        =   3572
            _ExtentY        =   556
            _Version        =   393216
            CheckBox        =   -1  'True
            Format          =   131072001
            CurrentDate     =   37543
         End
         Begin MSComCtl2.DTPicker dtpFecEmiFin 
            Height          =   315
            Left            =   3960
            TabIndex        =   21
            Top             =   120
            Width           =   2025
            _ExtentX        =   3572
            _ExtentY        =   556
            _Version        =   393216
            CheckBox        =   -1  'True
            Format          =   131072001
            CurrentDate     =   37543
         End
         Begin VB.Label Label1 
            Caption         =   "Rango Fecha de Emisión:"
            Height          =   240
            Left            =   0
            TabIndex        =   22
            Top             =   150
            Width           =   2235
         End
      End
      Begin MSComCtl2.DTPicker DTCancelacionini 
         Height          =   315
         Left            =   5340
         TabIndex        =   67
         Top             =   1440
         Width           =   2025
         _ExtentX        =   3572
         _ExtentY        =   556
         _Version        =   393216
         CheckBox        =   -1  'True
         Format          =   131072001
         CurrentDate     =   37543
      End
      Begin MSComCtl2.DTPicker DTCancelacionfin 
         Height          =   315
         Left            =   7440
         TabIndex        =   68
         Top             =   1440
         Width           =   2025
         _ExtentX        =   3572
         _ExtentY        =   556
         _Version        =   393216
         CheckBox        =   -1  'True
         Format          =   131072001
         CurrentDate     =   37543
      End
      Begin VB.Label Label15 
         Caption         =   "Rango Fecha de Cancelación:"
         Height          =   240
         Left            =   3120
         TabIndex        =   69
         Top             =   1470
         Width           =   2235
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         Caption         =   "Otra Moneda"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   11880
         TabIndex        =   41
         Top             =   960
         Width           =   1350
      End
      Begin VB.Label Label9 
         AutoSize        =   -1  'True
         Caption         =   "Soles"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   12360
         TabIndex        =   40
         Top             =   240
         Width           =   615
      End
      Begin VB.Label Label10 
         AutoSize        =   -1  'True
         Caption         =   "Dolares"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   12360
         TabIndex        =   39
         Top             =   600
         Width           =   840
      End
      Begin VB.Label lblCod_TipOrdCom 
         Caption         =   "Tipo Documento:"
         Height          =   195
         Left            =   4200
         TabIndex        =   29
         Tag             =   "Document Type"
         Top             =   1980
         Width           =   1230
      End
      Begin VB.Label Label4 
         Caption         =   "Serie Docum.:"
         Height          =   225
         Left            =   7785
         TabIndex        =   28
         Top             =   1980
         Width           =   1095
      End
      Begin VB.Label Label5 
         Caption         =   "Número :"
         Height          =   225
         Left            =   9645
         TabIndex        =   27
         Tag             =   "Number"
         Top             =   1980
         Width           =   645
      End
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   6900
      Left            =   0
      TabIndex        =   0
      Top             =   2430
      Width           =   14880
      _ExtentX        =   26247
      _ExtentY        =   12171
      Version         =   "2.0"
      HoldSortSettings=   -1  'True
      DefaultGroupMode=   1
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      MethodHoldFields=   -1  'True
      Options         =   8
      RecordsetType   =   1
      AllowEdit       =   0   'False
      GroupByBoxVisible=   0   'False
      DataMode        =   1
      ColumnHeaderHeight=   285
      ColumnsCount    =   2
      Column(1)       =   "frmShowCtaCte.frx":00E6
      Column(2)       =   "frmShowCtaCte.frx":01AE
      FormatStylesCount=   8
      FormatStyle(1)  =   "frmShowCtaCte.frx":0252
      FormatStyle(2)  =   "frmShowCtaCte.frx":038A
      FormatStyle(3)  =   "frmShowCtaCte.frx":043A
      FormatStyle(4)  =   "frmShowCtaCte.frx":04EE
      FormatStyle(5)  =   "frmShowCtaCte.frx":05C6
      FormatStyle(6)  =   "frmShowCtaCte.frx":067E
      FormatStyle(7)  =   "frmShowCtaCte.frx":075E
      FormatStyle(8)  =   "frmShowCtaCte.frx":080A
      ImageCount      =   0
      PrinterProperties=   "frmShowCtaCte.frx":08BA
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   6000
      Top             =   3840
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "frmShowCtaCte"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim StrEstus As String, strSQL As String
Public Codigo, Descripcion As String, TipoAdd As String
Dim sSQLB As String

Private Sub cmdImpDetallado_Click()
On Error GoTo error
Dim oo As Object
Dim Ruta As String
Dim sSQL As String
Dim rs As New ADODB.Recordset

If (Trim(txtCod_Anexo) = "" And frProveedor.Visible) Or (Trim(txtCod_Grupo) = "" And frGrupo.Visible) Then
    If optDocumEspecifico.Value Or optDocRef Then
        If txtCod_TipAne = "" Or txtCod_Anexo = "" Then
            Aviso "Debe Ingresar un Anexo Específico", 1
            Exit Sub
        End If
        
        If txtCod_TipDoc = "" Or txtNum_Docum = "" Then
            Aviso "Debe Ingresar un documento Específico", 1
            Exit Sub
        End If
    Else
        If (IsNull(dtpFecEmiIni) Or IsNull(dtpFecEmiIni)) Then
            MsgBox "Ingrese un Rango de Fechas", vbInformation, "AVISO"
            Exit Sub
        End If
        
        If (dtpFecEmiFin - dtpFecEmiIni) > 60 Then
            MsgBox "No puede Ingresar un Rango Mayor a 60 Dias", vbInformation, "AVISO"
            Exit Sub
        End If
    End If
Else
    If (oprCanceladas Or opTodas) And ((IsNull(dtpFecEmiIni) Or IsNull(dtpFecEmiIni)) And (IsNull(DTCancelacionfin) Or IsNull(DTCancelacionini))) Then
        MsgBox "Ingrese un Rango de Fechas", vbInformation, "AVISO"
        Exit Sub
    End If
End If

'sSQL = "SM_MUESTRA_CTACTE '" & StrEstus & "','" & txtCod_TipAne & "','" & txtCod_Anexo & "'," & IIf(IsNull(dtpFecEmiIni), "null", dtpFecEmiIni) & "','" & IIf(IsNull(dtpFecEmiFin), "", dtpFecEmiFin) & "','" & txtCod_Grupo & "','" & txtCod_TipDoc & "','" & txtSer_Docum & "','" & txtNum_Docum & "','X'," & IIf(IsNull(DTCancelacionini), "null", "'" & DTCancelacionini & "'") & "," & IIf(IsNull(DTCancelacionfin), "null", "'" & DTCancelacionfin & "'") & ""
sSQL = "SM_MUESTRA_CTACTE_TESORERIA '" & StrEstus & "','" & txtCod_TipAne & "','" & txtCod_Anexo & "'," & IIf(IsNull(dtpFecEmiIni), "NULL", "'" & dtpFecEmiIni.Value & "'") & "," & IIf(IsNull(dtpFecEmiFin), "NULL", "'" & dtpFecEmiFin.Value & "'") & ",'" & txtCod_Grupo & "','" & txtCod_TipDoc & "','" & txtSer_Docum & "','" & txtNum_Docum & "','X', " & IIf(IsNull(DTCancelacionini), "NULL", "'" & DTCancelacionini.Value & "'") & "," & IIf(IsNull(DTCancelacionfin), "NULL", "'" & DTCancelacionfin.Value & "'") & ""

Set rs = CargarRecordSetDesconectado(sSQL, cCONNECT)

If (rs.BOF Or rs.EOF) Then
    MsgBox "No hay informacion para mostar"
    Exit Sub
End If

If MsgBox("Imprimir en Microsoft Excel?", vbYesNo + vbQuestion, "Imprimir Detallado") = vbYes Then
    Ruta = vRuta & "\RptCuentasCorrientesDetallado.xlt"
    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open Ruta
    oo.Visible = True
    oo.DisplayAlerts = False
            
    oo.Run "Reporte", rs
    Set oo = Nothing
Else
    Ruta = vRuta & "\RptCuentasCorrientesDetallado.OTS"
    
    Set oo = CreateObject("ooBusiness.Calc")
    oo.OfficeTemplateSheet = Ruta
    oo.OfficeDocumentSheet = Replace(Ruta, ".OTS", Format(Now, "YYYYMMDDHHMMSSMM") & ".ods")
    oo.MacroLibraryName = "Library1"
    oo.MacroModuleName = "Module1"
    oo.MacroName = "Reporte"
    
    oo.Run sSQL, cCONNECT
    Set oo = Nothing
End If
Exit Sub
Resume
error:
    errores err.Number
End Sub

Private Sub cmdimprimir_Click()
Dim vResp As Variant

    vResp = MsgBox("Desea Imprimir en Microsoft Excel ? ", vbYesNo + vbQuestion, "Confirmación")
    If vResp = vbYes Then
        REPORTE_EXCEL
    Else
        REPORTE_OO
    End If

End Sub

Sub REPORTE_EXCEL()
On Error GoTo error
Dim oo As Object
Dim Ruta As String
    
    If GridEX1.RowCount = 0 Then Exit Sub
    
    Ruta = vRuta & "\RptCuentasCorrientes.xlt"
    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open Ruta
    oo.Visible = True
    oo.DisplayAlerts = False
            
    oo.Run "Reporte", GridEX1.ADORecordset
    Set oo = Nothing
Exit Sub
error:
    errores err.Number
End Sub

Sub REPORTE_OO()
On Error GoTo error
Dim oo As Object
Dim Ruta As String
    If GridEX1.RowCount = 0 Then Exit Sub
    
    Ruta = vRuta & "\RptCuentasCorrientes.ots"
    
    Set oo = CreateObject("ooBusiness.Calc")
    oo.OfficeTemplateSheet = Ruta
    oo.OfficeDocumentSheet = Replace(Ruta, ".OTS", Format(Now, "YYYYMMDDHHMMSSMM") & ".ods")
    oo.MacroLibraryName = "Library1"
    oo.MacroModuleName = "Module1"
    oo.MacroName = "Reporte"
            
    oo.Run sSQLB, cCONNECT
    Set oo = Nothing
Exit Sub
error:
    errores err.Number
End Sub


Private Sub cmdImprimirTodos_Click()
  DTPFecha.Value = Date
  fra_origen.Visible = True
  Txt_Origen = "N"
  Txt_Descripcion = "Nacional"
  ChkLetras.Value = "1"
  Txt_Origen.SetFocus
  chkResumido.Value = "0"
End Sub

Private Sub cmdVerDetalle_Click()
Call GridEX1_DblClick
End Sub

Private Sub dtpFecEmiFin_Validate(Cancel As Boolean)
If dtpFecEmiIni > dtpFecEmiFin Then
  MsgBox "Fecha Final no puede ser menor a la fecha Inicial", vbInformation, "AVISO"
  dtpFecEmiIni = dtpFecEmiFin
End If
End Sub

Private Sub dtpFecEmiIni_Change()
  GridEX1.ClearFields
  dtpFecEmiFin.Value = Date
End Sub

Private Sub dtpFecEmiIni_Validate(Cancel As Boolean)
If dtpFecEmiIni > dtpFecEmiFin Then
  MsgBox "Fecha Inicial no puede ser mayor a la fecha final", vbInformation, "AVISO"
  dtpFecEmiIni = dtpFecEmiFin
End If
End Sub

Private Sub Form_Load()
  txtCod_TipAne = "P"
  StrEstus = "P"
  dtpFecEmiIni.Value = Date
  dtpFecEmiIni.Value = ""
  
  dtpFecEmiFin.Value = Date
  dtpFecEmiFin.Value = ""
  DTCancelacionfin.Value = Date
  DTCancelacionfin.Value = ""
  DTCancelacionini.Value = Date
  DTCancelacionini.Value = ""
    FunctButt1.FunctionsUser = get_botones1(Me, vper, vemp, Me.Name)
End Sub

Private Sub cmdBuscar_Click()
  BUSCAR
End Sub

Private Sub Form_Unload(Cancel As Integer)
If Not oMDIParent Is Nothing Then oMDIParent.DropWindowList Me.Tag
End Sub

Private Sub BUSCAR()


Dim oGroup As GridEX20.JSGroup
Dim oFormat As JSFormatStyle

If (Trim(txtCod_Anexo) = "" And frProveedor.Visible) Or (Trim(txtCod_Grupo) = "" And frGrupo.Visible) Then

  If optDocumEspecifico.Value Or optDocRef Then
        If txtCod_TipAne = "" Or txtCod_Anexo = "" Then
            Aviso "Debe Ingresar un Anexo Específico", 1
            Exit Sub
        End If
  
  
        If txtCod_TipDoc = "" Or txtNum_Docum = "" Then
            Aviso "Debe Ingresar un documento Específico", 1
            Exit Sub
        End If
  Else

      If (IsNull(dtpFecEmiIni) Or IsNull(dtpFecEmiIni)) And (IsNull(DTCancelacionfin) Or IsNull(DTCancelacionini)) Then
        MsgBox "Ingrese un Rango de Fechas", vbInformation, "AVISO"
        Exit Sub
      End If
    
      If (dtpFecEmiFin - dtpFecEmiIni) > 60 Then
        MsgBox "No puede Ingresar un Rango Mayor a 60 Dias", vbInformation, "AVISO"
        Exit Sub
      End If
  End If
Else

  If (oprCanceladas Or opTodas) And ((IsNull(dtpFecEmiIni) Or IsNull(dtpFecEmiIni)) And (IsNull(DTCancelacionfin) Or IsNull(DTCancelacionini))) Then
    MsgBox "Ingrese un Rango de Fechas", vbInformation, "AVISO"
    Exit Sub
  
  End If
    
End If

sSQLB = "SM_MUESTRA_CTACTE_TESORERIA '" & StrEstus & "','" & txtCod_TipAne & "','" & txtCod_Anexo & "'," & IIf(IsNull(dtpFecEmiIni), "NULL", "'" & dtpFecEmiIni.Value & "'") & "," & IIf(IsNull(dtpFecEmiFin), "NULL", "'" & dtpFecEmiFin.Value & "'") & ",'" & txtCod_Grupo & "','" & txtCod_TipDoc & "','" & txtSer_Docum & "','" & txtNum_Docum & "','', " & IIf(IsNull(DTCancelacionini), "NULL", "'" & DTCancelacionini.Value & "'") & "," & IIf(IsNull(DTCancelacionfin), "NULL", "'" & DTCancelacionfin.Value & "'") & ""


GridEX1.ClearFields

GridEX1.DefaultGroupMode = jgexDGMExpanded
Set GridEX1.ADORecordset = CargarRecordSetDesconectado(sSQLB, cCONNECT)

Set oGroup = GridEX1.Groups.Add(GridEX1.Columns("NOMBREPROVEEDOR").Index, jgexSortAscending)

GridEX1.BackColorRowGroup = &H80000005



TxtDsoles = Format(GridEX1.Value(GridEX1.Columns("TOTAL_CLIENTE_SOLES").Index), "##,##0.00")
TxtDolares = Format(GridEX1.Value(GridEX1.Columns("TOTAL_CLIENTE_DOLARES").Index), "##,##0.00")
Txt_dmoneda = Format(GridEX1.Value(GridEX1.Columns("TOTAL_CLIENTE_OTROS").Index), "##,##0.00")

GridEX1.Columns("COD_TIPANEX").Visible = False
GridEX1.Columns("COD_ANXO").Visible = False

GridEX1.Columns("COD_TIPANEX").Width = 0
GridEX1.Columns("COD_ANXO").Width = 0
GridEX1.Columns("NOMBREPROVEEDOR").Width = 0

GridEX1.Columns("FacTura").Width = 1405
GridEX1.Columns("Fec_Emision").Width = 1125
GridEX1.Columns("Fec_VenDoc").Width = 1080
GridEX1.Columns("Num_Registro").Width = 1155
GridEX1.Columns("Moneda").Width = 720
GridEX1.Columns("Total_Importe").Width = 1110
GridEX1.Columns("Total_Soles").Width = 975
GridEX1.Columns("Total_Dolares").Width = 1125
GridEX1.Columns("Total_Otr").Width = 795
GridEX1.Columns("Total_Pendiente").Width = 1305
GridEX1.Columns("Estado").Width = 1050
GridEX1.Columns("Cod_UsuarioUbicActual").Width = 1830
GridEX1.Columns("Area_Responsable").Width = 1545
GridEX1.Columns("Año_Mes").Width = 810
GridEX1.Columns("Glosa").Width = 4230
GridEX1.Columns("Num_Corre").Width = 1305

If txtCod_TipAne = "" Then GridEX1.DefaultGroupMode = jgexDGMCollapsed Else GridEX1.DefaultGroupMode = jgexDGMExpanded

GridEX1.ContinuousScroll = True
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case "ABRIR"
    If GridEX1.RowCount = 0 Then Exit Sub
    If GridEX1.Value(GridEX1.Columns("Flg_status_pago").Index) = "P" Then
        MsgBox "Documento se encuentra Abierto", vbCritical
        Exit Sub
    End If
    Call Abre_Factura
Case "CERRAR"
    If GridEX1.RowCount = 0 Then Exit Sub
    If GridEX1.Value(GridEX1.Columns("Flg_status_pago").Index) <> "P" Then
        MsgBox "Documento se encuentra Cerrado", vbCritical
        Exit Sub
    End If
    Call Cierra_Factura
End Select
End Sub

Private Sub GridEX1_DblClick()
  If GridEX1.RowCount = 0 Then Exit Sub
  Load frmMuestraGeneral
  frmMuestraGeneral.Caption = "Detalle Pagos del Proveedor " & GridEX1.Value(GridEX1.Columns("NOMBREPROVEEDOR").Index) & " Documento : " & GridEX1.Value(GridEX1.Columns("FACTURA").Index)
  frmMuestraGeneral.strSQL = "SM_MUESTRA_DETALLE_ESTADO_CTACTE '" & GridEX1.Value(GridEX1.Columns("NUM_CORRE").Index) & "'"
  frmMuestraGeneral.BUSCAR
  frmMuestraGeneral.Show vbModal
End Sub

Private Sub opPendiente_Click()
StrEstus = "P"
End Sub

Private Sub oprCanceladas_Click()
StrEstus = "C"
End Sub

Private Sub optDocumEspecifico_Click()
    StrEstus = "E"
    txtCod_TipDoc.SetFocus
End Sub

Private Sub optDocRef_Click()
    StrEstus = "R"
    txtCod_TipDoc.SetFocus
End Sub


Private Sub optGrupo_Click()
  frProveedor.Visible = False
  frGrupo.Visible = True
  LimpiaFr
End Sub

Private Sub opTodas_Click()
StrEstus = "T"
End Sub

Sub BUSCA_TIPO_ANEXO(Tipo As Integer, Ubic As Integer)
    Select Case Tipo
        Case 1:
                If Ubic = 1 Then
                    strSQL = "SELECT DES_TIPANEX FROM CN_TipoAnexoContable WHERE COD_TIPANEX = '" & txtCod_TipAne.Text & "'"
                    txtCod_Anexo.SetFocus
                Else
                End If
        Case 2:
                Dim oTipo As New frmBusqGeneral
                Dim rs As New ADODB.Recordset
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
                Set rs = Nothing
                
    End Select
End Sub


Sub BUSCA_ANEXO(Tipo As Integer, Ubic As Integer)

Dim iLen As Integer
    Select Case Tipo
        Case 1:
                If Ubic = 1 Then
                    strSQL = "SELECT MIN(DATALENGTH(COD_ANXO)) FROM CN_AnexosContables"
                    iLen = Trim(DevuelveCampo(strSQL, cCONNECT))
                    
                    txtCod_Anexo.Text = Right(Repl("0", iLen) & txtCod_Anexo, iLen)
                    
                     
                     strSQL = "SELECT Des_Anexo FROM CN_AnexosContables WHERE Cod_TipAnEX = '" & txtCod_TipAne.Text & "' AND Cod_Anxo = '" & txtCod_Anexo.Text & "'"
                     txtDes_Anexo.Text = Trim(DevuelveCampo(strSQL, cCONNECT))
                     SendKeys "{TAB}"
                     
                     Exit Sub
                     
                Else
                End If
        Case 2:
        
                Dim oTipo As New frmBusqGeneral
                Dim rs As New ADODB.Recordset
                Set oTipo.oParent = Me
                If Ubic = 1 Then
                    oTipo.sQuery = "SELECT Cod_Anxo as Código, Des_Anexo as Descripción FROM CN_AnexosContables WHERE Cod_TipAnEX = '" & txtCod_TipAne.Text & "' AND Des_Anexo like '%" & Trim(txtDes_Anexo.Text) & "%'"
                Else
                End If
                oTipo.CARGAR_DATOS
                oTipo.Top = txtDes_Anexo.Top + txtDes_Anexo.Height
                oTipo.Left = txtDes_Anexo.Left
                oTipo.DGridLista.Columns(1).Width = 4800
                oTipo.Show 1
                If Codigo <> "" Then
                    If Ubic = 1 Then
                        txtCod_Anexo.Text = Trim(Codigo)
                        txtDes_Anexo.Text = Trim(Descripcion)
                        strSQL = "SELECT num_ruc FROM CN_AnexosContables WHERE Cod_TipAnEX = '" & txtCod_TipAne.Text & "' AND Cod_Anxo = '" & txtCod_Anexo.Text & "'"
                        txtRuc = Trim(DevuelveCampo(strSQL, cCONNECT))

                        SendKeys "{TAB}"
                    Else
                    End If
                End If
                Set oTipo = Nothing
                Set rs = Nothing
                
    End Select
    
End Sub

Sub BUSCA_GRUPO(Tipo As Integer, Ubic As Integer)
Dim iLen As Integer
    Select Case Tipo
        Case 1:
                If Ubic = 1 Then
                     strSQL = "SELECT Des_GrupoAnexo FROM CN_GRUPOANEXO WHERE Cod_GrupoAnexo = '" & txtCod_Grupo.Text & "'"
                     txtDes_Grupo.Text = Trim(DevuelveCampo(strSQL, cCONNECT))
                     SendKeys "{TAB}"
                Else
                End If
        Case 2:
                Dim oTipo As New frmBusqGeneral
                Dim rs As New ADODB.Recordset
                Set oTipo.oParent = Me
                If Ubic = 1 Then
                    oTipo.sQuery = "SELECT Cod_GrupoAnexo as Código, Des_GrupoAnexo as Descripción FROM CN_GRUPOANEXO WHERE Des_grupoanexo like '%" & Trim(txtDes_Grupo.Text) & "%'"
                Else
                End If
                oTipo.CARGAR_DATOS
                oTipo.Top = txtDes_Grupo.Top + txtDes_Grupo.Height
                oTipo.Left = txtDes_Grupo.Left
                oTipo.Show 1
                If Codigo <> "" Then
                    If Ubic = 1 Then
                        txtCod_Grupo.Text = Trim(Codigo)
                        txtDes_Grupo.Text = Trim(Descripcion)
                        SendKeys "{TAB}"
                    Else
                    End If
                End If
                Set oTipo = Nothing
                Set rs = Nothing
    End Select
End Sub

Private Sub optProveedor_Click()
  frProveedor.Visible = True
  frGrupo.Visible = False
  LimpiaFr
  txtCod_TipAne = "P"
End Sub

Sub LimpiaFr()
  GridEX1.ClearFields
  txtCod_Anexo = ""
  txtDes_Anexo = ""
  txtCod_TipAne = ""
  txtCod_Grupo = ""
  txtDes_Grupo = ""
  txtRuc = ""
End Sub

Private Sub Text3_Change()

End Sub

Private Sub txtCod_Anexo_KeyPress(KeyAscii As Integer)
    GridEX1.ClearFields
    If KeyAscii = vbKeyReturn Then
        If Trim(txtCod_Anexo.Text) <> "" Then
            Call BUSCA_ANEXO(1, 1)
        End If
    End If
End Sub


Private Sub txtCod_Grupo_KeyPress(KeyAscii As Integer)
    GridEX1.ClearFields
    If KeyAscii = vbKeyReturn Then
            Call BUSCA_GRUPO(1, 1)
    End If
End Sub

Private Sub txtCod_TipAne_KeyPress(KeyAscii As Integer)
  GridEX1.ClearFields
  If KeyAscii = vbKeyReturn Then
      If Trim(txtCod_TipAne.Text) <> "" Then
          Call BUSCA_TIPO_ANEXO(1, 1)
      Else
          Call BUSCA_TIPO_ANEXO(2, 1)
      End If
  End If
End Sub

Private Sub txtDes_Anexo_KeyPress(KeyAscii As Integer)
    GridEX1.ClearFields
    If KeyAscii = vbKeyReturn Then
        If Trim(txtDes_Anexo.Text) <> "" Then
            If Len(Trim(txtDes_Anexo)) > 2 Then
                Call BUSCA_ANEXO(2, 1)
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


Private Sub txtDes_Grupo_KeyPress(KeyAscii As Integer)
    GridEX1.ClearFields
    If KeyAscii = vbKeyReturn Then
       Call BUSCA_GRUPO(2, 1)
    End If
End Sub
Private Sub BUSCARUC(Opcion As Integer)

On Error GoTo Fin
Dim strSQL As String
Dim oTipo As New frmBusqGeneral

    strSQL = "SELECT num_ruc as Ruc,Des_Anexo Descripcion FROM CN_AnexosContables "
    txtRuc = Trim(txtRuc)
    
    strSQL = strSQL & " where num_ruc like '%" & txtRuc & "%' and Cod_TipAnex like '%" & txtCod_TipAne & "%'"
    
    txtRuc = ""
        
    Set oTipo.oParent = Me
    
    oTipo.sQuery = strSQL
    oTipo.CARGAR_DATOS
    oTipo.DGridLista.Columns(1).Width = 4350.047
    oTipo.Show 1
    If Codigo <> "" Then
      txtRuc = Trim(Codigo)
      txtDes_Anexo = Trim(Descripcion)
      
      strSQL = "SELECT Cod_TipAnEx FROM CN_AnexosContables WHERE num_ruc = '" & txtRuc.Text & "' and Cod_TipAnex like '%" & txtCod_TipAne & "%'"
      txtCod_TipAne.Text = Trim(DevuelveCampo(strSQL, cCONNECT))
      strSQL = "SELECT Cod_Anxo FROM CN_AnexosContables WHERE num_ruc = '" & txtRuc.Text & "' and Cod_TipAnex like '%" & txtCod_TipAne & "%'"
      txtCod_Anexo.Text = Trim(DevuelveCampo(strSQL, cCONNECT))
      
      SendKeys "{TAB}"
    End If
    Set oTipo = Nothing
    
Exit Sub
Resume
Fin:
    MsgBox err.Description & ", No se puede Continuar", vbExclamation + vbOKOnly, _
    "Búsqueda (" & Opcion & ")"
End Sub


Private Sub txtRuc_KeyPress(KeyAscii As Integer)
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
        cmdBuscar.SetFocus
    End If
End Sub

Sub Abre_Factura()
On Error GoTo errAbrirFact

strSQL = "temporal_ABRIR_documento '" & GridEX1.Value(GridEX1.Columns("Num_corre").Index) & "'"
Call ExecuteSQL(cCONNECT, strSQL)

BUSCAR

Exit Sub
errAbrirFact:
    MsgBox err.Description, vbCritical, "Abrir Factura"
End Sub

Sub Cierra_Factura()
On Error GoTo errAbrirFact

strSQL = "cn_unica_vez_cierra_documento '" & GridEX1.Value(GridEX1.Columns("Num_corre").Index) & "'"
Call ExecuteSQL(cCONNECT, strSQL)

BUSCAR

Exit Sub
errAbrirFact:
    MsgBox err.Description, vbCritical, "Cerrar Factura"
End Sub


Private Sub Txt_Origen_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
        If Trim(Me.Txt_Origen.Text) = "" Then
            Call Me.BUSCA_ORIGEN(3)
            
        Else
            Call Me.BUSCA_ORIGEN(1)
        End If
        Txt_Tipo.SetFocus
    End If

End Sub

Private Sub Txt_Tipo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
    Set frmBusqGeneral.oParent = Me
       frmBusqGeneral.sQuery = "SELECT COD_TIPDOC AS CODIGO, DES_TIPDOC AS DESCRIPCION , DOC_SUNAT AS TIPO FROM CN_TIPOSDOCUM WHERE COD_TIPDOC LIKE '%" & Trim(Txt_Tipo.Text) & "%'"
       frmBusqGeneral.CARGAR_DATOS
       frmBusqGeneral.Show 1
    If Codigo <> "" Then
        Txt_Tipo.Text = Codigo
        Txt_Destipo.Text = Descripcion
        Cmd_Imprimir.SetFocus
    Else
       Txt_Tipo.Text = ""
       Txt_Destipo.Text = ""
    End If
       Codigo = ""
            Descripcion = ""

    End If

End Sub

Public Sub BUSCA_ORIGEN(Tipo As Integer)
On Error GoTo hand
    Select Case Tipo
        Case 1:
                    strSQL = "SELECT Des_Origen as 'Descripción' FROM  cn_origen WHERE Origen = '" & Trim(Me.Txt_Origen.Text) & "'"
                    Me.Txt_Descripcion.Text = Trim(DevuelveCampo(strSQL, cCONNECT))
                    
                    
        Case 2, 3:
                    Dim oTipo As New frmBusqGeneral
                    Dim rs As New ADODB.Recordset
                    Set oTipo.oParent = Me
                    
                    
                    If Tipo = 2 Then
                        oTipo.sQuery = "SELECT Origen as 'Código', Des_Origen as 'Descripción' FROM cn_origen WHERE Des_Origen LIKE '%" & Trim(Me.Txt_Origen) & "%' ORDER BY Des_Origen"
                    Else
                        oTipo.sQuery = "SELECT ORIGEN as 'Código', Des_Origen AS 'Descripción' FROM Cn_Origen ORDER BY Des_Origen"
                    End If
                    
                    
                    oTipo.CARGAR_DATOS
                    oTipo.Show 1
                    If Codigo <> "" Then
                        Me.Txt_Origen = Trim(Codigo)
                        Me.Txt_Descripcion = Trim(Descripcion)
                        
                    End If
                    Set oTipo = Nothing
                    Set rs = Nothing
    End Select
    Codigo = ""
    Descripcion = ""
    
Exit Sub
hand:
ErrorHandler err, "BUSCA ORIGEN"
End Sub

Private Sub Cmd_Imprimir_Click()
Dim vResp As Variant

    vResp = MsgBox("Desea Imprimir en Microsoft Excel ? ", vbYesNo + vbQuestion, "Confirmación")
    If vResp = vbYes Then
        Reporte_Masivo_Excel
    Else
        Reporte_Masivo_OO
    End If
Call Cmd_Cancelar_Click
End Sub

Private Sub Cmd_Cancelar_Click()
  fra_origen.Visible = False
  optProv.Value = True
End Sub

Sub Reporte_Masivo_Excel()
On Error GoTo error
Dim sSQL As String
Dim oo As Object
Dim Ruta As String
Dim oMensaje As clsMessages
Dim aMess(4)
Dim sTodos As String
Dim sIncluyeLetraSINREtencion As String
Dim vOpcion As String
Dim sRuta_Logo As String

Ruta = vRuta & "\RptCuentasCorrientes_Proveedores.xlt"
sTodos = IIf(RTrim(Txt_Tipo.Text) = "LE", "N", "S")

sIncluyeLetraSINREtencion = "S"

If chkResumido.Value = "0" Then
    vOpcion = "R"
Else
    vOpcion = "T"
End If

strSQL = "SELECT Ruta_Logo=ISNULL(Ruta_Logo,'') FROM SEGURIDAD..SEG_EMPRESAS WHERE COD_EMPRESA='" & vemp & "'"
sRuta_Logo = DevuelveCampo(strSQL, cCONNECT)

strSQL = "CN_MUESTRA_POSICION_PENDIENTES_POR_PAGAR_TESORERIA '" & DTPFecha.Value & "','" & IIf(optProv, "1", "2") & "','" & vOpcion & "','" & _
                    Trim(TxtCod_TipoAnxo.Text) & "','" & Trim(TxtCod_Anxo.Text) & "','" & IIf(ChkLetras.Value = "1", "S", "N") & "','" & sTodos & "','" & sIncluyeLetraSINREtencion & "','" & Txt_Origen.Text & "','" & Txt_Tipo.Text & "','" & IIf(chkHonorarios.Value = "1", "S", "N") & "'"

Set oo = CreateObject("excel.application")
        
If chkResumido.Value = "0" Then
    oo.Workbooks.Open Ruta
    oo.Visible = True
    oo.DisplayAlerts = False
    oo.Run "Reporte", DTPFecha.Value, strSQL, cCONNECT, vOpcion, Trim(TxtCod_TipoAnxo.Text) & "-" & Trim(TxtCod_Anxo.Text) & "  " & Trim(TxtDes_Anxo.Text) ', sRuta_Logo
Else
    Ruta = vRuta & "\RptResumen_cuenta corriente_Admin.xlt"
    oo.Workbooks.Open Ruta
    oo.Visible = True
    oo.DisplayAlerts = False
    
    oo.Run "Reporte", cCONNECT, strSQL, Year(DTPFecha.Value), StrZero(Month(DTPFecha.Value), 2)
End If
Set oo = Nothing

Exit Sub
error:
    errores err.Number
End Sub

Sub Reporte_Masivo_OO()
On Error GoTo error
Dim sSQL As String
Dim oo As Object
Dim Ruta As String
Dim oMensaje As clsMessages
Dim aMess(4)
Dim sTodos As String
Dim sIncluyeLetraSINREtencion As String
Dim vOpcion As String
Dim sRuta_Logo As String

Ruta = vRuta & "\RptCuentasCorrientes_Proveedores.OTS"
sTodos = IIf(RTrim(Txt_Tipo.Text) = "LE", "N", "S")

sIncluyeLetraSINREtencion = "S"

If chkResumido.Value = "0" Then
    vOpcion = "R"
Else
    vOpcion = "T"
End If

strSQL = "SELECT Ruta_Logo=ISNULL(Ruta_Logo,'') FROM SEGURIDAD..SEG_EMPRESAS WHERE COD_EMPRESA='" & vemp & "'"
sRuta_Logo = DevuelveCampo(strSQL, cCONNECT)

strSQL = "CN_MUESTRA_POSICION_PENDIENTES_POR_PAGAR_TESORERIA '" & DTPFecha.Value & "','" & IIf(optProv, "1", "2") & "','" & vOpcion & "','" & _
                    Trim(TxtCod_TipoAnxo.Text) & "','" & Trim(TxtCod_Anxo.Text) & "','" & IIf(ChkLetras.Value = "1", "S", "N") & "','" & sTodos & "','" & sIncluyeLetraSINREtencion & "','" & Txt_Origen.Text & "','" & Txt_Tipo.Text & "','" & IIf(chkHonorarios.Value = "1", "S", "N") & "'"

Set oo = CreateObject("ooBusiness.Calc")
        
If chkResumido.Value = "0" Then
    oo.OfficeTemplateSheet = Ruta
    oo.OfficeDocumentSheet = Replace(Ruta, ".OTS", Format(Now, "YYYYMMDDHHMMSSMM") & ".ods")
    oo.MacroLibraryName = "Library1"
    oo.MacroModuleName = "Module1"
    oo.MacroName = "Reporte"
    oo.Run DTPFecha.Value, strSQL, cCONNECT, vOpcion, Trim(TxtCod_TipoAnxo.Text) & "-" & Trim(TxtCod_Anxo.Text) & "  " & Trim(TxtDes_Anxo.Text), sRuta_Logo
Else
    Ruta = vRuta & "\RptResumen_cuenta corriente_Admin.xlt"
    oo.Workbooks.Open Ruta
    oo.Visible = True
    oo.DisplayAlerts = False
    
    oo.Run "Reporte", cCONNECT, strSQL, Year(DTPFecha.Value), StrZero(Month(DTPFecha.Value), 2)
End If
Set oo = Nothing

Exit Sub
error:
    errores err.Number
End Sub

Private Sub txtRuc2_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then
    BUSCARUC2 1
  End If
End Sub


Private Sub BUSCARUC2(Opcion As Integer)

On Error GoTo Fin
Dim strSQL As String
Dim oTipo As New frmBusqGeneral

    strSQL = "SELECT num_ruc as Ruc,Des_Anexo Descripcion FROM CN_AnexosContables "
    txtRuc = Trim(txtRuc)
    
    strSQL = strSQL & " where num_ruc like '%" & txtRuc & "%' and Cod_TipAnex like '%" & txtCod_TipAne & "%'"
    
    txtRuc2 = ""
        
    Set oTipo.oParent = Me
    
    oTipo.sQuery = strSQL
    oTipo.CARGAR_DATOS
    oTipo.DGridLista.Columns(1).Width = 4350.047
    oTipo.Show 1
    If Codigo <> "" Then
      txtRuc2 = Trim(Codigo)
      TxtDes_Anxo = Trim(Descripcion)
      
      strSQL = "SELECT Cod_TipAnEx FROM CN_AnexosContables WHERE num_ruc = '" & txtRuc2.Text & "' and Cod_TipAnex like '%" & txtCod_TipAne & "%'"
      TxtCod_TipoAnxo.Text = Trim(DevuelveCampo(strSQL, cCONNECT))
      strSQL = "SELECT Cod_Anxo FROM CN_AnexosContables WHERE num_ruc = '" & txtRuc2.Text & "' and Cod_TipAnex like '%" & txtCod_TipAne & "%'"
      TxtCod_Anxo.Text = Trim(DevuelveCampo(strSQL, cCONNECT))
      Txt_Origen.SetFocus
    End If
    Set oTipo = Nothing
    
Exit Sub
Resume
Fin:
    MsgBox err.Description & ", No se puede Continuar", vbExclamation + vbOKOnly, _
    "Búsqueda (" & Opcion & ")"
End Sub




Private Sub TxtCod_Anxo_KeyPress(KeyAscii As Integer)
    GridEX1.ClearFields
    If KeyAscii = vbKeyReturn Then
        If Trim(TxtCod_Anxo.Text) <> "" Then
            Call BUSCA_ANEXO2(1, 1)
        End If
    End If
End Sub


Sub BUSCA_ANEXO2(Tipo As Integer, Ubic As Integer)

Dim iLen As Integer
    Select Case Tipo
        Case 1:
                If Ubic = 1 Then
                    strSQL = "SELECT MIN(DATALENGTH(COD_ANXO)) FROM CN_AnexosContables"
                    iLen = Trim(DevuelveCampo(strSQL, cCONNECT))
                    
                    TxtCod_Anxo.Text = Right(Repl("0", iLen) & TxtCod_Anxo, iLen)
                    
                     
                     strSQL = "SELECT Des_Anexo FROM CN_AnexosContables WHERE Cod_TipAnEX = '" & TxtCod_TipoAnxo.Text & "' AND Cod_Anxo = '" & TxtCod_Anxo.Text & "'"
                     TxtDes_Anxo.Text = Trim(DevuelveCampo(strSQL, cCONNECT))
                     SendKeys "{TAB}"
                     
                     Exit Sub
                     
                Else
                End If
        Case 2:
        
                Dim oTipo As New frmBusqGeneral
                Dim rs As New ADODB.Recordset
                Set oTipo.oParent = Me
                If Ubic = 1 Then
                    oTipo.sQuery = "SELECT Cod_Anxo as Código, Des_Anexo as Descripción FROM CN_AnexosContables WHERE Cod_TipAnEX = '" & TxtCod_TipoAnxo.Text & "' AND Des_Anexo like '%" & Trim(TxtDes_Anxo.Text) & "%'"
                Else
                End If
                oTipo.CARGAR_DATOS
                oTipo.Top = TxtDes_Anxo.Top + TxtDes_Anxo.Height
                oTipo.Left = TxtDes_Anxo.Left
                oTipo.DGridLista.Columns(1).Width = 4800
                oTipo.Show 1
                If Codigo <> "" Then
                    If Ubic = 1 Then
                        TxtCod_Anxo.Text = Trim(Codigo)
                        TxtDes_Anxo.Text = Trim(Descripcion)
                        strSQL = "SELECT num_ruc FROM CN_AnexosContables WHERE Cod_TipAnEX = '" & txtCod_TipAne.Text & "' AND Cod_Anxo = '" & txtCod_Anexo.Text & "'"
                        txtRuc2 = Trim(DevuelveCampo(strSQL, cCONNECT))

                        SendKeys "{TAB}"
                    Else
                    End If
                End If
                Set oTipo = Nothing
                Set rs = Nothing
                
    End Select
    
End Sub


Private Sub TxtDes_Anxo_KeyPress(KeyAscii As Integer)
    GridEX1.ClearFields
    If KeyAscii = vbKeyReturn Then
        If Trim(TxtDes_Anxo.Text) <> "" Then
            If Len(Trim(TxtDes_Anxo)) > 2 Then
                Call BUSCA_ANEXO2(2, 1)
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



