VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Begin VB.Form frmVerSigNivelAcumuladoGastosxCostos 
   Caption         =   "Gastos por Centro de Costos"
   ClientHeight    =   7950
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   10845
   LinkTopic       =   "Form1"
   ScaleHeight     =   7950
   ScaleWidth      =   10845
   StartUpPosition =   3  'Windows Default
   Begin GridEX20.GridEX GridEX1 
      Height          =   6915
      Left            =   60
      TabIndex        =   0
      Top             =   75
      Width           =   10710
      _ExtentX        =   18891
      _ExtentY        =   12197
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
      ImagePicture1   =   "frmVerSigNivelAcumuladoGastosxCostos.frx":0000
      DataMode        =   1
      ColumnHeaderHeight=   285
      ColumnsCount    =   4
      Column(1)       =   "frmVerSigNivelAcumuladoGastosxCostos.frx":0352
      Column(2)       =   "frmVerSigNivelAcumuladoGastosxCostos.frx":041A
      Column(3)       =   "frmVerSigNivelAcumuladoGastosxCostos.frx":04BE
      Column(4)       =   "frmVerSigNivelAcumuladoGastosxCostos.frx":0562
      FormatStylesCount=   8
      FormatStyle(1)  =   "frmVerSigNivelAcumuladoGastosxCostos.frx":063E
      FormatStyle(2)  =   "frmVerSigNivelAcumuladoGastosxCostos.frx":0776
      FormatStyle(3)  =   "frmVerSigNivelAcumuladoGastosxCostos.frx":0826
      FormatStyle(4)  =   "frmVerSigNivelAcumuladoGastosxCostos.frx":08DA
      FormatStyle(5)  =   "frmVerSigNivelAcumuladoGastosxCostos.frx":09B2
      FormatStyle(6)  =   "frmVerSigNivelAcumuladoGastosxCostos.frx":0A6A
      FormatStyle(7)  =   "frmVerSigNivelAcumuladoGastosxCostos.frx":0B4A
      FormatStyle(8)  =   "frmVerSigNivelAcumuladoGastosxCostos.frx":1002
      ImageCount      =   1
      ImagePicture(1) =   "frmVerSigNivelAcumuladoGastosxCostos.frx":144E
      PrinterProperties=   "frmVerSigNivelAcumuladoGastosxCostos.frx":17A0
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   675
      Left            =   3382
      TabIndex        =   1
      Top             =   7080
      Width           =   4170
      _ExtentX        =   7355
      _ExtentY        =   1191
      Custom          =   $"frmVerSigNivelAcumuladoGastosxCostos.frx":1978
      Orientacion     =   0
      Style           =   1
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1000
      ControlHeigth   =   650
      ControlSeparator=   40
   End
End
Attribute VB_Name = "frmVerSigNivelAcumuladoGastosxCostos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public txtAno As String
Public txtPeriodo As String
Public txtPeriodo_Final As String
Public txtCod_Moneda As String
Public txtCod_CenCosto As String
Public txtCod_Cuenta As String

Dim strSQL As String

Public Sub Buscar()
On Error GoTo dprDepurar

Dim sSQL As String

sSQL = "CN_Consulta_AnalisisGastosxCentroCostos '$','$','$','$','$','$', '2'"
sSQL = VBsprintf(sSQL, txtAno, txtPeriodo, txtPeriodo_Final, txtCod_Moneda, txtCod_CenCosto, txtCod_Cuenta)

Set GridEX1.ADORecordset = CargarRecordSetDesconectado(sSQL, cCONNECT)

strSQL = sSQL
SeteaGrid1
GridEX1.ContinuousScroll = True

Exit Sub

dprDepurar:
errores err.Number
  
End Sub

Private Sub SeteaGrid1()

GridEX1.Columns("Cod_CtaCont").Width = 780
GridEX1.Columns("Des_CtaCont").Width = 2805
GridEX1.Columns("Cod_CenCosto").Width = 480
GridEX1.Columns("Des_Cencosto").Width = 1695
GridEX1.Columns("Imp_Debe01").Visible = False
GridEX1.Columns("Imp_Haber01").Visible = False
GridEX1.Columns("Enero").Width = 1230
GridEX1.Columns("Imp_Debe02").Visible = False
GridEX1.Columns("Imp_Haber02").Visible = False
GridEX1.Columns("Febrero").Width = 1005
GridEX1.Columns("Imp_Debe03").Visible = False
GridEX1.Columns("Imp_Haber03").Visible = False
GridEX1.Columns("Marzo").Width = 1215
GridEX1.Columns("Imp_Debe04").Visible = False
GridEX1.Columns("Imp_Haber04").Visible = False
GridEX1.Columns("Abril").Width = 1245
GridEX1.Columns("Imp_Debe05").Visible = False
GridEX1.Columns("Imp_Haber05").Visible = False
GridEX1.Columns("Mayo").Width = 1200
GridEX1.Columns("Imp_Debe06").Visible = False
GridEX1.Columns("Imp_Haber06").Visible = False
GridEX1.Columns("Junio").Width = 1125
GridEX1.Columns("Imp_Debe07").Visible = False
GridEX1.Columns("Imp_Haber07").Visible = False
GridEX1.Columns("Julio").Width = 1245
GridEX1.Columns("Imp_Debe08").Visible = False
GridEX1.Columns("Imp_Haber08").Visible = False
GridEX1.Columns("Agosto").Width = 1170
GridEX1.Columns("Imp_Debe09").Visible = False
GridEX1.Columns("Imp_Haber09").Visible = False
GridEX1.Columns("Setiembre").Width = 1275
GridEX1.Columns("Imp_Debe10").Visible = False
GridEX1.Columns("Imp_Haber10").Visible = False
GridEX1.Columns("Octubre").Width = 1200
GridEX1.Columns("Imp_Debe11").Visible = False
GridEX1.Columns("Imp_Haber11").Visible = False
GridEX1.Columns("Noviembre").Width = 1140
GridEX1.Columns("Imp_Debe12").Visible = False
GridEX1.Columns("Imp_Haber12").Visible = False
GridEX1.Columns("Diciembre").Width = 1140
GridEX1.Columns("TOTAL").Width = 1500
GridEX1.Columns("Cod_CtaCont").Caption = "Cod_CtaCont"
GridEX1.Columns("Des_CtaCont").Caption = "Des_CtaCont"
GridEX1.Columns("Cod_CenCosto").Caption = "Cod_CenCosto"
GridEX1.Columns("Des_Cencosto").Caption = "Des_Cencosto"
GridEX1.Columns("Imp_Debe01").Caption = "Imp_Debe01"
GridEX1.Columns("Imp_Haber01").Caption = "Imp_Haber01"
GridEX1.Columns("Enero").Caption = "Enero"
GridEX1.Columns("Imp_Debe02").Caption = "Imp_Debe02"
GridEX1.Columns("Imp_Haber02").Caption = "Imp_Haber02"
GridEX1.Columns("Febrero").Caption = "Febrero"
GridEX1.Columns("Imp_Debe03").Caption = "Imp_Debe03"
GridEX1.Columns("Imp_Haber03").Caption = "Imp_Haber03"
GridEX1.Columns("Marzo").Caption = "Marzo"
GridEX1.Columns("Imp_Debe04").Caption = "Imp_Debe04"
GridEX1.Columns("Imp_Haber04").Caption = "Imp_Haber04"
GridEX1.Columns("Abril").Caption = "Abril"
GridEX1.Columns("Imp_Debe05").Caption = "Imp_Debe05"
GridEX1.Columns("Imp_Haber05").Caption = "Imp_Haber05"
GridEX1.Columns("Mayo").Caption = "Mayo"
GridEX1.Columns("Imp_Debe06").Caption = "Imp_Debe06"
GridEX1.Columns("Imp_Haber06").Caption = "Imp_Haber06"
GridEX1.Columns("Junio").Caption = "Junio"
GridEX1.Columns("Imp_Debe07").Caption = "Imp_Debe07"
GridEX1.Columns("Imp_Haber07").Caption = "Imp_Haber07"
GridEX1.Columns("Julio").Caption = "Julio"
GridEX1.Columns("Imp_Debe08").Caption = "Imp_Debe08"
GridEX1.Columns("Imp_Haber08").Caption = "Imp_Haber08"
GridEX1.Columns("Agosto").Caption = "Agosto"
GridEX1.Columns("Imp_Debe09").Caption = "Imp_Debe09"
GridEX1.Columns("Imp_Haber09").Caption = "Imp_Haber09"
GridEX1.Columns("Setiembre").Caption = "Setiembre"
GridEX1.Columns("Imp_Debe10").Caption = "Imp_Debe10"
GridEX1.Columns("Imp_Haber10").Caption = "Imp_Haber10"
GridEX1.Columns("Octubre").Caption = "Octubre"
GridEX1.Columns("Imp_Debe11").Caption = "Imp_Debe11"
GridEX1.Columns("Imp_Haber11").Caption = "Imp_Haber11"
GridEX1.Columns("Noviembre").Caption = "Noviembre"
GridEX1.Columns("Imp_Debe12").Caption = "Imp_Debe12"
GridEX1.Columns("Imp_Haber12").Caption = "Imp_Haber12"
GridEX1.Columns("Diciembre").Caption = "Diciembre"
GridEX1.Columns("TOTAL").Caption = "TOTAL"

End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "VERMOVIM"
            If GridEX1.RowCount = 0 Then Exit Sub
            Load frmShowConsultaMovim
            frmShowConsultaMovim.txtAno = txtAno
            frmShowConsultaMovim.txtPeriodo = txtPeriodo
            frmShowConsultaMovim.txtCuenta = GridEX1.Value(GridEX1.Columns("Cod_CtaCont").Index)
            frmShowConsultaMovim.txtDes_Cuenta = GridEX1.Value(GridEX1.Columns("DES_CtaCont").Index)
            frmShowConsultaMovim.fraDatos.Visible = False
            frmShowConsultaMovim.WindowState = 0
            frmShowConsultaMovim.sopcion = "6"
            frmShowConsultaMovim.sCod_CenCosto = GridEX1.Value(GridEX1.Columns("COD_CENCOSTO").Index)
            frmShowConsultaMovim.Buscar
            frmShowConsultaMovim.fraMovim.Top = frmShowConsultaMovim.fraDatos.Top
            frmShowConsultaMovim.FunctButt1.Top = frmShowConsultaMovim.fraDatos.Top
            frmShowConsultaMovim.FunctButt1.ChangeProperty "ENABLED", 0, False
            frmShowConsultaMovim.FunctButt1.ChangeProperty "ENABLED", 1, False
            frmShowConsultaMovim.FunctButt1.ChangeProperty "ENABLED", 2, False
            frmShowConsultaMovim.Show vbModal
            Set frmShowConsultaMovim = Nothing
    
        Case "VERDETALLE"
            If GridEX1.RowCount = 0 Then Exit Sub
            
            Dim frmSigNivelAcumGastosxCCosto As New frmVerSigNivelAcumuladoGastosxCostos
            Load frmSigNivelAcumGastosxCCosto
            frmSigNivelAcumGastosxCCosto.txtAno = txtAno
            frmSigNivelAcumGastosxCCosto.txtPeriodo = txtPeriodo
            frmSigNivelAcumGastosxCCosto.txtPeriodo_Final = txtPeriodo_Final
            frmSigNivelAcumGastosxCCosto.txtCod_Moneda = txtCod_Moneda
            frmSigNivelAcumGastosxCCosto.txtCod_CenCosto = GridEX1.Value(GridEX1.Columns("COD_CENCOSTO").Index)
            frmSigNivelAcumGastosxCCosto.txtCod_Cuenta = GridEX1.Value(GridEX1.Columns("COD_CTACONT").Index)
            frmSigNivelAcumGastosxCCosto.Buscar
            frmSigNivelAcumGastosxCCosto.Show vbModal
            Set frmSigNivelAcumGastosxCCosto = Nothing
        Case "IMPRIMIR"
            Call Reporte
        Case "SALIR"
            Unload Me
    End Select
End Sub

Private Sub GridEX1_DblClick()
    Dim i As Integer
    For i = 1 To GridEX1.Columns.Count
        Debug.Print GridEX1.Name & ".Columns(" & Chr(34) & GridEX1.Columns(i).Key & Chr(34) & ").width = " & CStr(GridEX1.Columns(i).Width)
    Next
    
    For i = 1 To GridEX1.Columns.Count
        Debug.Print GridEX1.Name & ".Columns(" & Chr(34) & GridEX1.Columns(i).Key & Chr(34) & ").CAPTION = " & Chr(34) & CStr(GridEX1.Columns(i).Key) & Chr(34)
    Next
End Sub

Private Sub Reporte()
Dim oo As Object
Dim Ruta As String
On Error GoTo errReporte

Ruta = vRuta & "\RptAnalisisGastos.XLT"
Set oo = CreateObject("excel.application")
oo.workbooks.Open Ruta
oo.Visible = False
oo.DisplayAlerts = False
oo.run "Reporte", strSQL, cCONNECT, Trim(DevuelveCampo("select des_cencosto from CN_CENTROCOSTOS where cod_cencosto='" & Trim(txtCod_CenCosto) & "'", cCONNECT)), Trim(txtAno), Trim(txtPeriodo), 2
oo.Visible = True
Set oo = Nothing
Exit Sub
errReporte:
    MsgBox err.Description, vbCritical, "Print Reporte"
End Sub
