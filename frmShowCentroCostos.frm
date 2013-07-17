VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Begin VB.Form frmShowCentroCostos 
   Caption         =   "Centro de Costos"
   ClientHeight    =   7725
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   9420
   LinkTopic       =   "Form1"
   ScaleHeight     =   7725
   ScaleWidth      =   9420
   StartUpPosition =   3  'Windows Default
   Begin VB.TextBox txtAno 
      BackColor       =   &H80000014&
      Height          =   285
      Left            =   1830
      MaxLength       =   4
      TabIndex        =   2
      Top             =   240
      Width           =   660
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   6705
      Left            =   45
      TabIndex        =   0
      TabStop         =   0   'False
      Top             =   795
      Width           =   7860
      _ExtentX        =   13864
      _ExtentY        =   11827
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
      Column(1)       =   "frmShowCentroCostos.frx":0000
      Column(2)       =   "frmShowCentroCostos.frx":00C8
      FormatStylesCount=   9
      FormatStyle(1)  =   "frmShowCentroCostos.frx":016C
      FormatStyle(2)  =   "frmShowCentroCostos.frx":02A4
      FormatStyle(3)  =   "frmShowCentroCostos.frx":0354
      FormatStyle(4)  =   "frmShowCentroCostos.frx":0408
      FormatStyle(5)  =   "frmShowCentroCostos.frx":04E0
      FormatStyle(6)  =   "frmShowCentroCostos.frx":0598
      FormatStyle(7)  =   "frmShowCentroCostos.frx":0678
      FormatStyle(8)  =   "frmShowCentroCostos.frx":0704
      FormatStyle(9)  =   "frmShowCentroCostos.frx":07B4
      ImageCount      =   0
      PrinterProperties=   "frmShowCentroCostos.frx":0844
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   2970
      Left            =   8010
      TabIndex        =   1
      Top             =   750
      Width           =   1245
      _ExtentX        =   2196
      _ExtentY        =   5239
      Custom          =   $"frmShowCentroCostos.frx":0A1C
      Orientacion     =   1
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1200
      ControlHeigth   =   550
      ControlSeparator=   50
   End
   Begin FunctionsButtons.FunctButt funcBuscar 
      Height          =   480
      Left            =   3210
      TabIndex        =   4
      Top             =   75
      Width           =   1050
      _ExtentX        =   1852
      _ExtentY        =   847
      Custom          =   "0~0~BUSCAR~True~True~&Buscar~0~0~4~~0~True~False~&Buscar~"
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
      Left            =   645
      TabIndex        =   3
      Tag             =   "Document Type"
      Top             =   270
      Width           =   1230
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   8205
      Top             =   6630
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "frmShowCentroCostos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public Codigo As String
Public Descripcion As String
Public TipoAdd As String


Public Sub Buscar()
On Error GoTo dprDepurar

Dim sSql As String

sSql = "CN_Consulta_Centro_Costos '$'"
sSql = VBsprintf(sSql, txtAno.Text)

Set GridEX1.ADORecordset = CargarRecordSetDesconectado(sSql, cCONNECT)

SeteaGrid1
GridEX1.ContinuousScroll = True

Exit Sub

dprDepurar:
errores err.Number
  
End Sub

Private Sub Form_Load()
    txtAno = sAnoContableVigente
    FunctButt1.FunctionsUser = get_botones1(Me, vper, vemp, Me.Name)
End Sub

Private Sub funcBuscar_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Buscar
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "ADICIONAR"
            Load frmCentrodeCostos
            frmCentrodeCostos.txtAno = txtAno
            frmCentrodeCostos.sAccion = "I"
            Set frmCentrodeCostos.oParent = Me
            frmCentrodeCostos.Show vbModal
            Set frmCentrodeCostos = Nothing
        Case "MODIFICAR"
            If GridEX1.RowCount = 0 Then Exit Sub
            frmCentrodeCostos.sAccion = "U"
            frmCentrodeCostos.txtAno = txtAno
            frmCentrodeCostos.txtCod_Cuenta = GridEX1.Value(GridEX1.Columns("COD_CENCOSTO").Index)
            frmCentrodeCostos.txtDes_Cuenta = GridEX1.Value(GridEX1.Columns("DES_CENCOSTO").Index)
            frmCentrodeCostos.TxtTipo_Orden = GridEX1.Value(GridEX1.Columns("TIP_ORDEN").Index)
            frmCentrodeCostos.TxtDes_Orden = GridEX1.Value(GridEX1.Columns("DES_ORDEN").Index)
            Load frmCentrodeCostos
            Set frmCentrodeCostos.oParent = Me
            frmCentrodeCostos.Show vbModal
            Set frmCentrodeCostos = Nothing
        Case "ELIMINAR"
            If GridEX1.RowCount = 0 Then Exit Sub
            frmCentrodeCostos.sAccion = "D"
            frmCentrodeCostos.txtAno = txtAno
            frmCentrodeCostos.txtCod_Cuenta = GridEX1.Value(GridEX1.Columns("COD_CENCOSTO").Index)
            frmCentrodeCostos.txtDes_Cuenta = GridEX1.Value(GridEX1.Columns("DES_CENCOSTO").Index)
            frmCentrodeCostos.TxtTipo_Orden = GridEX1.Value(GridEX1.Columns("TIP_ORDEN").Index)
            frmCentrodeCostos.TxtDes_Orden = GridEX1.Value(GridEX1.Columns("COD_CENCOSTO").Index)
            Load frmCentrodeCostos
            Set frmCentrodeCostos.oParent = Me
            frmCentrodeCostos.Show vbModal
            Set frmCentrodeCostos = Nothing
        Case "SALIR"
            Unload Me
    End Select
End Sub

Private Sub SeteaGrid1()

End Sub

Private Sub txtAno_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        funcBuscar.SetFocus
    End If
End Sub
