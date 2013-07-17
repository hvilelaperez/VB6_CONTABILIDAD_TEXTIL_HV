VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomct2.ocx"
Begin VB.Form frmConsultaContable 
   Caption         =   "Consulta de Asientos Contables "
   ClientHeight    =   6720
   ClientLeft      =   3915
   ClientTop       =   1545
   ClientWidth     =   10800
   LinkTopic       =   "Form1"
   ScaleHeight     =   6720
   ScaleWidth      =   10800
   Begin VB.Frame Frame1 
      Height          =   765
      Left            =   45
      TabIndex        =   1
      Top             =   15
      Width           =   10470
      Begin MSComCtl2.DTPicker DTPFechaini 
         Height          =   300
         Left            =   3495
         TabIndex        =   2
         Top             =   240
         Width           =   1350
         _ExtentX        =   2381
         _ExtentY        =   529
         _Version        =   393216
         Format          =   55771137
         CurrentDate     =   38325
      End
      Begin MSComCtl2.DTPicker DTPFechafin 
         Height          =   300
         Left            =   5520
         TabIndex        =   4
         Top             =   240
         Width           =   1350
         _ExtentX        =   2381
         _ExtentY        =   529
         _Version        =   393216
         Format          =   55771137
         CurrentDate     =   38325
      End
      Begin FunctionsButtons.FunctButt funcBuscar 
         Height          =   480
         Left            =   8880
         TabIndex        =   7
         Top             =   180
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
         AutoSize        =   -1  'True
         Caption         =   " - "
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   13.5
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Left            =   5040
         TabIndex        =   6
         Top             =   200
         Width           =   300
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Rango de Fecha de Modificacion :"
         Height          =   195
         Left            =   120
         TabIndex        =   3
         Top             =   315
         Width           =   2460
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   525
      Left            =   2918
      TabIndex        =   0
      Top             =   6120
      Width           =   4965
      _ExtentX        =   8758
      _ExtentY        =   926
      Custom          =   $"frmConsultaContable.frx":0000
      Orientacion     =   0
      Style           =   1
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1200
      ControlHeigth   =   500
      ControlSeparator=   40
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   5115
      Left            =   0
      TabIndex        =   5
      Top             =   840
      Width           =   10590
      _ExtentX        =   18680
      _ExtentY        =   9022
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
      ImagePicture1   =   "frmConsultaContable.frx":0147
      DataMode        =   1
      ColumnHeaderHeight=   285
      ColumnsCount    =   4
      Column(1)       =   "frmConsultaContable.frx":0499
      Column(2)       =   "frmConsultaContable.frx":0561
      Column(3)       =   "frmConsultaContable.frx":0605
      Column(4)       =   "frmConsultaContable.frx":06A9
      FormatStylesCount=   8
      FormatStyle(1)  =   "frmConsultaContable.frx":0785
      FormatStyle(2)  =   "frmConsultaContable.frx":08BD
      FormatStyle(3)  =   "frmConsultaContable.frx":096D
      FormatStyle(4)  =   "frmConsultaContable.frx":0A21
      FormatStyle(5)  =   "frmConsultaContable.frx":0AF9
      FormatStyle(6)  =   "frmConsultaContable.frx":0BB1
      FormatStyle(7)  =   "frmConsultaContable.frx":0C91
      FormatStyle(8)  =   "frmConsultaContable.frx":1149
      ImageCount      =   1
      ImagePicture(1) =   "frmConsultaContable.frx":1595
      PrinterProperties=   "frmConsultaContable.frx":18E7
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   765
      Top             =   8610
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "frmConsultaContable"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public Codigo As String
Public Descripcion As String
Dim i As Long, vCadena_Diario As String
Dim sFam As String
Dim strSQL As String


Private Sub Form_Load()
DTPFechaini = Date
DTPFechafin = Date
End Sub

Private Sub funcBuscar_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
         Load frmSelecFamilias
        'frmSelecFamilias.vCod_Almacen = Right(Me.CmbAlmacen, 2)
        frmSelecFamilias.carga_lista
        frmSelecFamilias.Show vbModal
        sFam = frmSelecFamilias.sFam
        Unload frmSelecFamilias
        If Trim(sFam) = "" Then Exit Sub
        Call Buscar
End Sub

Public Sub Buscar()
On Error GoTo dprDepurar

Dim sSQL As String


sSQL = "CN_CONSULTA_ASIENTOS_CONTABLES '$','$','$'"
sSQL = VBsprintf(sSQL, DTPFechaini, DTPFechafin, sFam)

Set GridEX1.ADORecordset = CargarRecordSetDesconectado(sSQL, cCONNECT)

strSQL = sSQL

SeteaGrid1
GridEX1.ContinuousScroll = True

Exit Sub

dprDepurar:
errores err.Number
  
End Sub

Private Sub SeteaGrid1()

GridEX1.Columns("Fec_UltModificacion").Width = 1200
GridEX1.Columns("Fec_UltModificacion").Caption = "Fec. UltModificacion"
GridEX1.Columns("Ano").Width = 780
GridEX1.Columns("Ano").Caption = "Año"
GridEX1.Columns("Periodo").Width = 780
GridEX1.Columns("Periodo").Caption = "Periodo"
GridEX1.Columns("Cod_TipoDiario").Width = 400
GridEX1.Columns("Cod_TipoDiario").Caption = "Cod. TipoDiario"
GridEX1.Columns("DES_TIPODIARIO").Width = 1200
GridEX1.Columns("DES_TIPODIARIO").Caption = "Des. TipoDiario"
GridEX1.Columns("Num_Registro").Width = 780
GridEX1.Columns("Num_Registro").Caption = "Num. Registro"
GridEX1.Columns("Fec_Transaccion").Width = 1200
GridEX1.Columns("Fec_Transaccion").Caption = "Fec. Transaccion"
GridEX1.Columns("GLOSA").Width = 1500
GridEX1.Columns("GLOSA").Caption = "GLOSA"
GridEX1.Columns("NUM_TRANSACCION").Width = 780
GridEX1.Columns("NUM_TRANSACCION").Caption = "Num. Transaccion"
GridEX1.Columns("Imp_Debe_Soles").Width = 780
GridEX1.Columns("Imp_Debe_Soles").Caption = "Imp. Debe Soles"
GridEX1.Columns("Imp_Haber_Soles").Width = 780
GridEX1.Columns("Imp_Haber_Soles").Caption = "Imp. Haber. Soles"
GridEX1.Columns("Imp_Debe_Dolares").Width = 780
GridEX1.Columns("Imp_Debe_Dolares").Caption = "Imp. Debe Dolares"
GridEX1.Columns("Imp_Haber_Dolares").Width = 780
GridEX1.Columns("Imp_Haber_Dolares").Caption = "Imp. Haber Dolares"
GridEX1.Columns("Cod_Usuario_UltMod").Width = 780
GridEX1.Columns("Cod_Usuario_UltMod").Caption = "Usuario UltMod"
GridEX1.Columns("Cod_Estacion_UltMod").Width = 780
GridEX1.Columns("Cod_Estacion_UltMod").Caption = "Estacion UltMod"

End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
      Case "IMPRIMIR"
        Call Reporte
        
      Case "DETALLE"
        Call ReporteDETALLE
              
      Case "VOUCHER"
        Call ImprimirVoucher
          
      Case "SALIR"
          Unload Me
    End Select
End Sub

Private Sub ImprimirVoucher()
Dim oo As Object
Dim Ruta As String
Dim sModoEjecutarTransaccion As String
Dim strSQL As String
On Error GoTo errReporte

Dim SEMPRESA  As String
SEMPRESA = DevuelveCampo("SELECT Des_Empresa From SEGURIDAD..SEG_EMPRESAS WHERE Cod_Empresa = '" & vemp & "'", cCONNECT)


Ruta = vRuta & "\RptVoucherContabilidadNew.XLT"
Set oo = CreateObject("excel.application")
oo.workbooks.Open Ruta
oo.Visible = False
oo.DisplayAlerts = False
oo.run "Reporte", cCONNECT, GridEX1.Value(GridEX1.Columns("NUM_TRANSACCION").Index), SEMPRESA
Set oo = Nothing

Exit Sub
errReporte:
    MsgBox err.Description, vbCritical, "Print Voucher Finanzas"
End Sub

Private Sub ReporteDETALLE()

Dim oo As Object, Rs As New ADODB.Recordset
Dim Ruta As String, sSQL As String
On Error GoTo errReporte

sSQL = "CN_CONSULTA_ASIENTOS_CONTABLES '" & DTPFechaini & "','" & DTPFechafin & "','" & sFam & "','D'"

Set Rs = CargarRecordSetDesconectado(sSQL, cCONNECT)

Ruta = vRuta & "\RptConsultaContableDet.XLT"
Set oo = CreateObject("excel.application")
oo.workbooks.Open Ruta
oo.Visible = False
oo.DisplayAlerts = False
oo.run "Reporte", Rs
oo.Visible = True
Set oo = Nothing

Exit Sub
errReporte:
    MsgBox err.Description, vbCritical, "Print Voucher Finanzas"
End Sub

Private Sub Reporte()

Dim oo As Object, Rs As New ADODB.Recordset
Dim Ruta As String, sSQL As String
On Error GoTo errReporte

'sSQL = "CN_CONSULTA_ASIENTOS_CONTABLES '" & DTPFechaini & "','" & DTPFechafin & "','" & sFam & "'"
'
'Set Rs = CargarRecordSetDesconectado(sSQL, cCONNECT)

Ruta = vRuta & "\RptConsultaContable.XLT"
Set oo = CreateObject("excel.application")
oo.workbooks.Open Ruta
oo.Visible = False
oo.DisplayAlerts = False
oo.run "Reporte", GridEX1.ADORecordset
oo.Visible = True
Set oo = Nothing

Exit Sub
errReporte:
    MsgBox err.Description, vbCritical, "Print Voucher Finanzas"
End Sub

