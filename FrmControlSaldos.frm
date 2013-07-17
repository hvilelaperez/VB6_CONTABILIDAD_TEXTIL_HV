VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Begin VB.Form FrmControlSaldos 
   Caption         =   "Control de Saldos"
   ClientHeight    =   7845
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   13830
   LinkTopic       =   "Form1"
   ScaleHeight     =   7845
   ScaleWidth      =   13830
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame1 
      Height          =   735
      Left            =   120
      TabIndex        =   3
      Top             =   0
      Width           =   13695
      Begin VB.TextBox txtAno 
         BackColor       =   &H80000014&
         Height          =   285
         Left            =   1320
         MaxLength       =   4
         TabIndex        =   0
         Top             =   240
         Width           =   810
      End
      Begin FunctionsButtons.FunctButt FunctButt2 
         Height          =   480
         Left            =   9720
         TabIndex        =   5
         Top             =   140
         Width           =   1140
         _ExtentX        =   2011
         _ExtentY        =   847
         Custom          =   "0~0~BUSCAR~Verdadero~Verdadero~&Buscar~0~0~1~~0~Falso~Falso~&Buscar~"
         Orientacion     =   0
         Style           =   0
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1100
         ControlHeigth   =   450
         ControlSeparator=   50
      End
      Begin VB.Label Label1 
         Caption         =   "Año :"
         Height          =   210
         Left            =   360
         TabIndex        =   4
         Tag             =   "Document Type"
         Top             =   255
         Width           =   585
      End
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   6375
      Left            =   120
      TabIndex        =   1
      Top             =   840
      Width           =   13650
      _ExtentX        =   24077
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
      ImagePicture1   =   "FrmControlSaldos.frx":0000
      DataMode        =   1
      ColumnHeaderHeight=   285
      ColumnsCount    =   4
      Column(1)       =   "FrmControlSaldos.frx":0352
      Column(2)       =   "FrmControlSaldos.frx":041A
      Column(3)       =   "FrmControlSaldos.frx":04BE
      Column(4)       =   "FrmControlSaldos.frx":0562
      FormatStylesCount=   8
      FormatStyle(1)  =   "FrmControlSaldos.frx":063E
      FormatStyle(2)  =   "FrmControlSaldos.frx":0776
      FormatStyle(3)  =   "FrmControlSaldos.frx":0826
      FormatStyle(4)  =   "FrmControlSaldos.frx":08DA
      FormatStyle(5)  =   "FrmControlSaldos.frx":09B2
      FormatStyle(6)  =   "FrmControlSaldos.frx":0A6A
      FormatStyle(7)  =   "FrmControlSaldos.frx":0B4A
      FormatStyle(8)  =   "FrmControlSaldos.frx":1002
      ImageCount      =   1
      ImagePicture(1) =   "FrmControlSaldos.frx":144E
      PrinterProperties=   "FrmControlSaldos.frx":17A0
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   570
      Left            =   12480
      TabIndex        =   2
      Top             =   7200
      Width           =   1140
      _ExtentX        =   2011
      _ExtentY        =   1005
      Custom          =   "0~0~SALIR~Verdadero~Verdadero~&Salir~0~0~1~~0~Falso~Falso~&Salir~"
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1100
      ControlHeigth   =   550
      ControlSeparator=   50
   End
End
Attribute VB_Name = "FrmControlSaldos"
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
Public sopcion As String

Public vCod_Moneda As String, vDes_Moneda As String
Dim strSQL As String

Public Function Buscar() As Boolean
On Error GoTo errores
Dim sSQL As String
Dim vBookmark As Variant
sSQL = "Cn_Muestra_Control_Saldos_Docum '$'"
sSQL = VBsprintf(sSQL, txtAno.Text)

vBookmark = GridEX1.Row
GridEX1.ClearFields


Set GridEX1.ADORecordset = CargarRecordSetDesconectado(sSQL, cCONNECT)

ConfigurarGrid


Exit Function

errores:
    errores err.Number
End Function

Private Sub ConfigurarGrid()
GridEX1.Columns("Ano").Width = 0
GridEX1.Columns("Tipo").Width = 800
GridEX1.Columns("Proc00").Width = 800
GridEX1.Columns("Proc01").Width = 800
GridEX1.Columns("Proc02").Width = 800
GridEX1.Columns("Proc03").Width = 800
GridEX1.Columns("Proc04").Width = 800
GridEX1.Columns("Proc05").Width = 800
GridEX1.Columns("Proc06").Width = 800
GridEX1.Columns("Proc07").Width = 800
GridEX1.Columns("Proc08").Width = 800
GridEX1.Columns("Proc09").Width = 800
GridEX1.Columns("Proc10").Width = 800
GridEX1.Columns("Proc11").Width = 800
GridEX1.Columns("Proc12").Width = 800
GridEX1.Columns("FecPostMod00").Width = 1200
GridEX1.Columns("FecPostMod01").Width = 1200
GridEX1.Columns("FecPostMod02").Width = 1200
GridEX1.Columns("FecPostMod03").Width = 1200
GridEX1.Columns("FecPostMod04").Width = 1200
GridEX1.Columns("FecPostMod05").Width = 1200
GridEX1.Columns("FecPostMod06").Width = 1200
GridEX1.Columns("FecPostMod07").Width = 1200
GridEX1.Columns("FecPostMod08").Width = 1200
GridEX1.Columns("FecPostMod09").Width = 1200
GridEX1.Columns("FecPostMod10").Width = 1200
GridEX1.Columns("FecPostMod11").Width = 1200
GridEX1.Columns("FecPostMod12").Width = 1200
GridEX1.Columns("UsuPostMod00").Width = 1200
GridEX1.Columns("UsuPostMod01").Width = 1200
GridEX1.Columns("UsuPostMod02").Width = 1200
GridEX1.Columns("UsuPostMod03").Width = 1200
GridEX1.Columns("UsuPostMod04").Width = 1200
GridEX1.Columns("UsuPostMod05").Width = 1200
GridEX1.Columns("UsuPostMod06").Width = 1200
GridEX1.Columns("UsuPostMod07").Width = 1200
GridEX1.Columns("UsuPostMod08").Width = 1200
GridEX1.Columns("UsuPostMod09").Width = 1200
GridEX1.Columns("UsuPostMod10").Width = 1200
GridEX1.Columns("UsuPostMod11").Width = 1200
GridEX1.Columns("UsuPostMod12").Width = 1200
GridEX1.Columns("UsuProc00").Width = 1200
GridEX1.Columns("UsuProc01").Width = 1200
GridEX1.Columns("UsuProc02").Width = 1200
GridEX1.Columns("UsuProc03").Width = 1200
GridEX1.Columns("UsuProc04").Width = 1200
GridEX1.Columns("UsuProc05").Width = 1200
GridEX1.Columns("UsuProc06").Width = 1200
GridEX1.Columns("UsuProc07").Width = 1200
GridEX1.Columns("UsuProc08").Width = 1200
GridEX1.Columns("UsuProc09").Width = 1200
GridEX1.Columns("UsuProc10").Width = 1200
GridEX1.Columns("UsuProc11").Width = 1200
GridEX1.Columns("UsuProc12").Width = 1200
GridEX1.Columns("FecProc00").Width = 1200
GridEX1.Columns("FecProc01").Width = 1200
GridEX1.Columns("FecProc02").Width = 1200
GridEX1.Columns("FecProc03").Width = 1200
GridEX1.Columns("FecProc04").Width = 1200
GridEX1.Columns("FecProc05").Width = 1200
GridEX1.Columns("FecProc06").Width = 1200
GridEX1.Columns("FecProc07").Width = 1200
GridEX1.Columns("FecProc08").Width = 1200
GridEX1.Columns("FecProc09").Width = 1200
GridEX1.Columns("FecProc10").Width = 1200
GridEX1.Columns("FecProc11").Width = 1200
GridEX1.Columns("FecProc12").Width = 1200

End Sub


Private Sub Form_Load()
txtAno.Text = Year(Date)
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Unload Me
End Sub

Private Sub FunctButt2_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Buscar
End Sub

Private Sub txtAno_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        FunctButt2.SetFocus
    End If

End Sub
