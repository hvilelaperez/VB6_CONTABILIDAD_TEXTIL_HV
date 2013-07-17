VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Begin VB.Form frmCierrePeriodos 
   Caption         =   "Cierre de Períodos Contables"
   ClientHeight    =   6960
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   4755
   LinkTopic       =   "Form1"
   ScaleHeight     =   6960
   ScaleWidth      =   4755
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame1 
      Caption         =   "Ingrese Nuevo Ejercicio Contable"
      Height          =   1815
      Left            =   600
      TabIndex        =   5
      Top             =   1980
      Width           =   3015
      Begin VB.TextBox txtano1 
         Height          =   315
         Left            =   1080
         TabIndex        =   7
         Top             =   480
         Width           =   1455
      End
      Begin FunctionsButtons.FunctButt FunctButt2 
         Height          =   510
         Left            =   240
         TabIndex        =   6
         Top             =   1080
         Width           =   2460
         _ExtentX        =   4339
         _ExtentY        =   900
         Custom          =   $"frmCierrePeriodos.frx":0000
         Orientacion     =   0
         Style           =   1
         Language        =   1
         TypeImageList   =   0
         ControlWidth    =   1155
         ControlHeigth   =   490
         ControlSeparator=   110
      End
      Begin VB.Label Label2 
         Caption         =   "Año"
         Height          =   255
         Left            =   180
         TabIndex        =   8
         Top             =   480
         Width           =   525
      End
   End
   Begin VB.TextBox txtAno 
      BackColor       =   &H80000014&
      Height          =   285
      Left            =   960
      MaxLength       =   4
      TabIndex        =   2
      Top             =   135
      Width           =   600
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   5310
      Left            =   75
      TabIndex        =   0
      TabStop         =   0   'False
      Top             =   720
      Width           =   4560
      _ExtentX        =   8043
      _ExtentY        =   9366
      Version         =   "2.0"
      AutomaticSort   =   -1  'True
      HoldSortSettings=   -1  'True
      DefaultGroupMode=   1
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      MethodHoldFields=   -1  'True
      Options         =   8
      RecordsetType   =   1
      AllowEdit       =   0   'False
      GroupByBoxVisible=   0   'False
      RowHeaders      =   -1  'True
      DataMode        =   1
      ColumnHeaderHeight=   285
      ColumnsCount    =   2
      Column(1)       =   "frmCierrePeriodos.frx":0097
      Column(2)       =   "frmCierrePeriodos.frx":015F
      FormatStylesCount=   9
      FormatStyle(1)  =   "frmCierrePeriodos.frx":0203
      FormatStyle(2)  =   "frmCierrePeriodos.frx":033B
      FormatStyle(3)  =   "frmCierrePeriodos.frx":03EB
      FormatStyle(4)  =   "frmCierrePeriodos.frx":049F
      FormatStyle(5)  =   "frmCierrePeriodos.frx":0577
      FormatStyle(6)  =   "frmCierrePeriodos.frx":062F
      FormatStyle(7)  =   "frmCierrePeriodos.frx":070F
      FormatStyle(8)  =   "frmCierrePeriodos.frx":079B
      FormatStyle(9)  =   "frmCierrePeriodos.frx":084B
      ImageCount      =   0
      PrinterProperties=   "frmCierrePeriodos.frx":08DB
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   675
      Left            =   810
      TabIndex        =   1
      Top             =   6150
      Width           =   3120
      _ExtentX        =   5503
      _ExtentY        =   1191
      Custom          =   $"frmCierrePeriodos.frx":0AB3
      Orientacion     =   0
      Style           =   1
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1000
      ControlHeigth   =   650
      ControlSeparator=   40
   End
   Begin FunctionsButtons.FunctButt funcBuscar 
      Height          =   480
      Left            =   2340
      TabIndex        =   4
      Top             =   45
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
   Begin VB.Label Label1 
      Caption         =   "Año:"
      Height          =   210
      Left            =   165
      TabIndex        =   3
      Tag             =   "Document Type"
      Top             =   165
      Width           =   855
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   135
      Top             =   5775
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "frmCierrePeriodos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub Form_Load()
        Me.FunctButt1.FunctionsUser = get_botones1(Me, vper, vemp, Me.Name)
        txtAno = sAnoContableVigente
        Me.Frame1.Visible = False
End Sub

Public Sub Buscar()
On Error GoTo dprDepurar

Dim ssql As String

ssql = "CN_Consulta_PERIODOS_TRABAJO '$'"
ssql = VBsprintf(ssql, txtAno.Text)

Set GridEX1.ADORecordset = CargarRecordSetDesconectado(ssql, cCONNECT)

GridEX1.Columns("ANO").Visible = False
GridEX1.Columns("PERIODO").Visible = False

SeteaGrid1
GridEX1.ContinuousScroll = True

Exit Sub

dprDepurar:
errores err.Number
  
End Sub


Private Sub SeteaGrid1()

End Sub

Private Sub funcBuscar_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Buscar
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "CAMBIARESTADO"
            CambiarEstado
        Case "CPERIODO"
            Me.Frame1.Visible = True
            Me.txtano1.SetFocus
        Case "SALIR"
            Unload Me
    End Select
End Sub

Private Sub CambiarEstado()
On Error GoTo errx
Dim ssql As String

ssql = "CN_PERIODO_TRABAJO_ACTUALIZA_STATUS_CIERRE '$','$'"

ssql = VBsprintf(ssql, txtAno.Text, GridEX1.Value(GridEX1.Columns("PERIODO").Index))
ExecuteCommandSQL cCONNECT, ssql
Buscar

Exit Sub
errx:
    errores err.Number
End Sub

Private Sub FunctButt2_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
    Case "CANCELAR"
        Frame1.Visible = False
    Case "ACEPTAR"
        CrearPeriodo
        Frame1.Visible = False
        Me.txtano1.Text = ""
End Select
End Sub

Private Sub CrearPeriodo()
On Error GoTo errx
Dim ssql As String
ssql = "CN_APERTURA_EJERCICIO '$'"

ssql = VBsprintf(ssql, txtano1.Text)
ExecuteCommandSQL cCONNECT, ssql

MsgBox "Proceso Terminado Satisfactoriamente", vbInformation, "Mensaje del Sistema"
txtAno.Text = txtano1.Text
Buscar

Exit Sub
errx:
    MsgBox err.Description, vbCritical, "Mensaje del Sistema"
    Exit Sub
End Sub

Private Sub txtano1_Change()

End Sub

Private Sub txtano1_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        FunctButt2.SetFocus
    End If
End Sub
