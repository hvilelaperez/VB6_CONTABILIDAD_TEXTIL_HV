VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Begin VB.Form frmShowDepuracionesCtaCteHist 
   Caption         =   "Depuraciones Cta Cte Historica"
   ClientHeight    =   7425
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   10200
   LinkTopic       =   "Form1"
   ScaleHeight     =   7425
   ScaleWidth      =   10200
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      Height          =   585
      Left            =   60
      TabIndex        =   2
      Top             =   0
      Width           =   10065
      Begin VB.Label lblDocum 
         BackColor       =   &H8000000E&
         BorderStyle     =   1  'Fixed Single
         Height          =   300
         Left            =   1065
         TabIndex        =   4
         Top             =   180
         Width           =   8835
      End
      Begin VB.Label Label1 
         Caption         =   "Documento"
         Height          =   240
         Left            =   105
         TabIndex        =   3
         Top             =   225
         Width           =   1095
      End
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   5715
      Left            =   45
      TabIndex        =   0
      Top             =   645
      Width           =   10065
      _ExtentX        =   17754
      _ExtentY        =   10081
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
      ImagePicture1   =   "frmShowDepuracionesCtaCteHist.frx":0000
      DataMode        =   1
      ColumnHeaderHeight=   285
      ColumnsCount    =   4
      Column(1)       =   "frmShowDepuracionesCtaCteHist.frx":0352
      Column(2)       =   "frmShowDepuracionesCtaCteHist.frx":041A
      Column(3)       =   "frmShowDepuracionesCtaCteHist.frx":04BE
      Column(4)       =   "frmShowDepuracionesCtaCteHist.frx":0562
      FormatStylesCount=   8
      FormatStyle(1)  =   "frmShowDepuracionesCtaCteHist.frx":063E
      FormatStyle(2)  =   "frmShowDepuracionesCtaCteHist.frx":0776
      FormatStyle(3)  =   "frmShowDepuracionesCtaCteHist.frx":0826
      FormatStyle(4)  =   "frmShowDepuracionesCtaCteHist.frx":08DA
      FormatStyle(5)  =   "frmShowDepuracionesCtaCteHist.frx":09B2
      FormatStyle(6)  =   "frmShowDepuracionesCtaCteHist.frx":0A6A
      FormatStyle(7)  =   "frmShowDepuracionesCtaCteHist.frx":0B4A
      FormatStyle(8)  =   "frmShowDepuracionesCtaCteHist.frx":1002
      ImageCount      =   1
      ImagePicture(1) =   "frmShowDepuracionesCtaCteHist.frx":144E
      PrinterProperties=   "frmShowDepuracionesCtaCteHist.frx":17A0
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   570
      Left            =   2603
      TabIndex        =   1
      Top             =   6570
      Width           =   4995
      _ExtentX        =   8811
      _ExtentY        =   1005
      Custom          =   $"frmShowDepuracionesCtaCteHist.frx":1978
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1200
      ControlHeigth   =   550
      ControlSeparator=   50
   End
End
Attribute VB_Name = "frmShowDepuracionesCtaCteHist"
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
Public sCod_TipoOri As String
Public sNum_Corre As String
Public sAno As String
Public sPeriodo As String
Public sCod_TipoDiario As String
Public dNum_Registro As Long
Public sPeriodoFind As String
Public sCod_CtaContFind As String

Public Sub Buscar()
On Error GoTo dprDepurar

sSQL = "CN_SEL_Depuraciones_CtaCte_Historica '$', '$'"
sSQL = VBsprintf(sSQL, sCod_TipoOri, sNum_Corre)

GridEX1.DefaultGroupMode = jgexDGMCollapsed ' jgexDGMExpanded

Set GridEX1.ADORecordset = CargarRecordSetDesconectado(sSQL, cCONNECT)



Exit Sub

dprDepurar:
errores err.Number
  
End Sub


Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "ADICIONAR"
            Load frmAddDepuracion
            frmAddDepuracion.sAccion = "I"
            frmAddDepuracion.sAno = sAno
            frmAddDepuracion.dNum_Depuracion = 0
            Set frmAddDepuracion.oParent = Me
            frmAddDepuracion.sPeriodo = sPeriodo
            frmAddDepuracion.sCod_TipoDiario = sCod_TipoDiario
            frmAddDepuracion.dNum_Registro = dNum_Registro
            frmAddDepuracion.sCod_TipoOri_Base = sCod_TipoOri
            frmAddDepuracion.sNum_Corre_Base = sNum_Corre
            frmAddDepuracion.txtAno = frmAddDepuracion.sAno
            frmAddDepuracion.txtPeriodo = frmAddDepuracion.sPeriodo
            frmAddDepuracion.TxtCod_TipoDiario = "DP"
            frmAddDepuracion.sCod_CtaContFind = sCod_CtaContFind
            frmAddDepuracion.CargaDatosxDefecto
            frmAddDepuracion.sPeriodo = sPeriodoFind
            frmAddDepuracion.txtPeriodo = frmAddDepuracion.sPeriodo
            frmAddDepuracion.Show vbModal
            Set frmAddDepuracion = Nothing
        Case "MODIFICAR"
            If GridEX1.RowCount = 0 Then Exit Sub
            Load frmAddDepuracion
            Set frmAddDepuracion.oParent = Me
            frmAddDepuracion.sAno = sAno
            frmAddDepuracion.sAccion = "U"
            frmAddDepuracion.sPeriodo = sPeriodo
            frmAddDepuracion.sCod_TipoDiario = sCod_TipoDiario
            frmAddDepuracion.dNum_Registro = dNum_Registro
            frmAddDepuracion.CargaDatosGrilla
            frmAddDepuracion.Show vbModal
            Set frmAddDepuracion = Nothing
        Case "ELIMINAR"
            If GridEX1.RowCount = 0 Then Exit Sub
            Load frmAddDepuracion
            frmAddDepuracion.sAno = sAno
            Set frmAddDepuracion.oParent = Me
            frmAddDepuracion.sAccion = "D"
            frmAddDepuracion.sPeriodo = sPeriodo
            frmAddDepuracion.sCod_TipoDiario = sCod_TipoDiario
            frmAddDepuracion.dNum_Registro = dNum_Registro
            frmAddDepuracion.CargaDatosGrilla
            frmAddDepuracion.Show vbModal
            Set frmAddDepuracion = Nothing
        Case "SALIR"
            Unload Me
    End Select
End Sub

Private Sub GridEX1_DblClick()
    Dim i As Integer
    For i = 1 To GridEX1.Columns.Count
        Debug.Print GridEX1.Name & ".Columns(" & Chr(34) & GridEX1.Columns(i).Caption & Chr(34) & ").width = " & CStr(GridEX1.Columns(i).Width)
    Next
End Sub



