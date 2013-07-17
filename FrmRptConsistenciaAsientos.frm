VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Begin VB.Form FrmRptConsistenciaAsientos 
   Caption         =   "Reporte Consistencias Registro Asientos"
   ClientHeight    =   1635
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   6645
   LinkTopic       =   "Form1"
   ScaleHeight     =   1635
   ScaleWidth      =   6645
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      Height          =   735
      Left            =   0
      TabIndex        =   4
      Top             =   0
      Width           =   6615
      Begin VB.TextBox txtPeriodo 
         BackColor       =   &H80000014&
         Height          =   285
         Left            =   2295
         MaxLength       =   2
         TabIndex        =   1
         Top             =   240
         Width           =   360
      End
      Begin VB.TextBox txtAno 
         BackColor       =   &H80000014&
         Height          =   285
         Left            =   1680
         MaxLength       =   4
         TabIndex        =   0
         Top             =   240
         Width           =   540
      End
      Begin VB.TextBox TxtDes_Periodo 
         BackColor       =   &H80000014&
         Height          =   285
         Left            =   2760
         TabIndex        =   2
         Top             =   240
         Width           =   3720
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Año / Período:"
         Height          =   195
         Left            =   120
         TabIndex        =   5
         Tag             =   "Document Type"
         Top             =   360
         Width           =   1065
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   630
      Left            =   1455
      TabIndex        =   3
      Top             =   840
      Width           =   3735
      _ExtentX        =   6588
      _ExtentY        =   1111
      Custom          =   $"FrmRptConsistenciaAsientos.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   600
      ControlSeparator=   110
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   360
      Top             =   840
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "FrmRptConsistenciaAsientos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim strSQL As String
Public Codigo As String, Descripcion As String, TipoAdd As String

Private Sub Form_Load()
txtAno = sAnoContableVigente
txtPeriodo = sPeriodoContableVigente
TxtDes_Periodo = DevuelveCampo("select nom_periodo from cn_periodos where periodo ='" & txtPeriodo & "'", cCONNECT)
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case "IMPRIMIR"
    Dim vResp As Variant
    vResp = MsgBox("Desea Imprimir en Microsoft Excel ? ", vbYesNo + vbQuestion, "Confirmación")
    If vResp = vbYes Then
        Call Reporte
    Else
        Call Reporte_oo
    End If
    
Case "DIFERENCIAS"
    Call Diferencias
Case "SALIR"
    Unload Me
End Select
End Sub

Private Sub TxtAno_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    SendKeys "{TAB}"
Else
    Call SoloNumeros(txtAno, KeyAscii, False)
End If
End Sub

Private Sub txtPeriodo_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    Call Busca_Periodo
End If
End Sub

Sub Busca_Periodo()
Dim oTipo As New frmBusqGeneral
    Dim Rs As New ADODB.Recordset
    Set oTipo.oParent = Me
    oTipo.sQuery = "CN_MUESTRA_PERIODOS_TRABAJO '" & txtAno.Text & "'"
    oTipo.CARGAR_DATOS
    oTipo.Show 1
    If Codigo <> "" Then
        txtPeriodo.Text = Codigo
        TxtDes_Periodo.Text = Descripcion
        FunctButt1.SetFocus
    End If
    Set oTipo = Nothing
    Set Rs = Nothing
End Sub

Sub Reporte()
On Error GoTo err:
Dim oo As Object

Set oo = CreateObject("excel.application")

strSQL = "CN_Consistencia_Registro '" & txtAno & "','" & txtPeriodo & "'"
oo.workbooks.Open vRuta & "\RptConsistenciasRsgistrosASientos.XLT"

oo.Visible = True
oo.run "Reporte", txtAno, Me.txtPeriodo.Text & "-" & TxtDes_Periodo.Text, strSQL, cCONNECT
Set oo = Nothing
Exit Sub
err:
    MsgBox err.Description, vbCritical
End Sub

Sub Reporte_oo()
Dim oo As Object
Dim Ruta As String
Dim sModoEjecutarTransaccion As String
Dim strSQL As String
On Error GoTo errReporte

strSQL = "CN_Consistencia_Registro '" & txtAno & "','" & txtPeriodo & "'"
Ruta = vRuta & "\RptConsistenciasRsgistrosASientos.OTS"
Set oo = CreateObject("ooBusiness.Calc")
oo.OfficeTemplateSheet = Ruta
oo.OfficeDocumentSheet = Replace(Ruta, ".OTS", Format(Now, "YYYYMMDDHHMMSSMM") & ".ods")
oo.MacroLibraryName = "Library1"
oo.MacroModuleName = "Module1"
oo.MacroName = "Reporte"
oo.run txtAno, Me.txtPeriodo.Text & "-" & TxtDes_Periodo.Text, strSQL, cCONNECT
Set oo = Nothing

Exit Sub
errReporte:
    MsgBox err.Description, vbCritical, "Print Voucher Finanzas"
End Sub

Sub Diferencias()
On Error GoTo err:
Dim oo As Object

Set oo = CreateObject("excel.application")

strSQL = "CN_COMPARA_CLIPPER_GESTION '" & txtAno & "','" & txtPeriodo & "'"
oo.workbooks.Open vRuta & "\RptDiferenciasAsientos.XLT"

oo.Visible = True
oo.run "Reporte", txtAno, Me.txtPeriodo.Text & "-" & TxtDes_Periodo.Text, strSQL, cCONNECT
Set oo = Nothing
Exit Sub
err:
    MsgBox err.Description, vbCritical
End Sub



