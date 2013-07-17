VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Begin VB.Form frmRptDifCambio 
   Caption         =   "Reporte de Ajuste de Mes"
   ClientHeight    =   2265
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   3525
   LinkTopic       =   "Form1"
   ScaleHeight     =   2265
   ScaleWidth      =   3525
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      Height          =   1440
      Left            =   457
      TabIndex        =   1
      Top             =   75
      Width           =   2610
      Begin VB.OptionButton opt2 
         Caption         =   "Saldos Pendientes"
         Height          =   420
         Left            =   435
         TabIndex        =   3
         Top             =   780
         Width           =   1650
      End
      Begin VB.OptionButton opt1 
         Caption         =   "Por Cancelaciones "
         Height          =   315
         Left            =   420
         TabIndex        =   2
         Top             =   390
         Value           =   -1  'True
         Width           =   1680
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   480
      Left            =   697
      TabIndex        =   0
      Top             =   1620
      Width           =   2130
      _ExtentX        =   3757
      _ExtentY        =   847
      Custom          =   $"frmRptDifCambio.frx":0000
      Orientacion     =   0
      Style           =   1
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1000
      ControlHeigth   =   450
      ControlSeparator=   80
   End
End
Attribute VB_Name = "frmRptDifCambio"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public Codigo As String
Public Descripcion As String
Public TipoAdd As String
Public scuenta As String
Public sAccion As String
Public oParent As Object
Dim strSQL  As String
Public speriodo As String
Public stipo As String, stipo1 As String
Public sano As String
Public sOpcion As Integer
Public scambio1 As Double, scambio2 As Double, scambio3 As Double, scambio4 As Double


Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "ACEPTAR"
            Call Reporte
        Case "CANCELAR"
            Unload Me
    End Select
End Sub


Private Sub Reporte()

Dim oo As Object, Rs As New ADODB.Recordset
Dim Ruta As String, sSQL As String
On Error GoTo errReporte

If opt1.Value = True Then
    sOpcion = 1
Else
    sOpcion = 2
End If

sSQL = "CN_CONSULTA_AJUSTE_DIF_CAMBIO '" & sano & "','" & speriodo & "','" & stipo & "','" & sOpcion & "','" & scuenta & "'"

Set Rs = CargarRecordSetDesconectado(sSQL, cCONNECT)

Ruta = vRuta & "\RptDifAjusteMensual.XLT"
Set oo = CreateObject("excel.application")
oo.workbooks.Open Ruta
oo.Visible = True
oo.DisplayAlerts = False
oo.run "Reporte", Rs, scambio1, scambio2, scambio3, scambio4, sano & " - " & speriodo, stipo & " - " & stipo1, sOpcion
oo.Visible = True
Set oo = Nothing

Exit Sub
errReporte:
    MsgBox err.Description, vbCritical, "Print Voucher Finanzas"
End Sub

