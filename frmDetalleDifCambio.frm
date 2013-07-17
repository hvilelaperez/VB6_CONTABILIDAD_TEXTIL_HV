VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Begin VB.Form frmDetalleDifCambio 
   Caption         =   "Consultar Saldos por Cuenta"
   ClientHeight    =   6315
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   7635
   LinkTopic       =   "Form1"
   ScaleHeight     =   6315
   ScaleWidth      =   7635
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      Caption         =   "Argumentos de Búsqueda"
      Height          =   1005
      Left            =   45
      TabIndex        =   3
      Top             =   15
      Width           =   7515
      Begin VB.TextBox txtAno 
         BackColor       =   &H80000014&
         Height          =   285
         Left            =   2265
         MaxLength       =   4
         TabIndex        =   0
         Top             =   375
         Width           =   825
      End
      Begin VB.TextBox txtPeriodo 
         BackColor       =   &H80000014&
         Height          =   285
         Left            =   4080
         MaxLength       =   2
         TabIndex        =   1
         Top             =   375
         Width           =   705
      End
      Begin FunctionsButtons.FunctButt funcBuscar 
         Height          =   480
         Left            =   5955
         TabIndex        =   2
         Top             =   285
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
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Periodo :"
         Height          =   195
         Left            =   3270
         TabIndex        =   6
         Top             =   420
         Width           =   630
      End
      Begin VB.Label Label1 
         Caption         =   "Año :"
         Height          =   210
         Left            =   1770
         TabIndex        =   5
         Tag             =   "Document Type"
         Top             =   435
         Width           =   435
      End
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   4560
      Left            =   45
      TabIndex        =   4
      Top             =   1080
      Width           =   7515
      _ExtentX        =   13256
      _ExtentY        =   8043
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
      ImagePicture1   =   "frmDetalleDifCambio.frx":0000
      DataMode        =   1
      ColumnHeaderHeight=   285
      ColumnsCount    =   4
      Column(1)       =   "frmDetalleDifCambio.frx":0352
      Column(2)       =   "frmDetalleDifCambio.frx":041A
      Column(3)       =   "frmDetalleDifCambio.frx":04BE
      Column(4)       =   "frmDetalleDifCambio.frx":0562
      FormatStylesCount=   8
      FormatStyle(1)  =   "frmDetalleDifCambio.frx":063E
      FormatStyle(2)  =   "frmDetalleDifCambio.frx":0776
      FormatStyle(3)  =   "frmDetalleDifCambio.frx":0826
      FormatStyle(4)  =   "frmDetalleDifCambio.frx":08DA
      FormatStyle(5)  =   "frmDetalleDifCambio.frx":09B2
      FormatStyle(6)  =   "frmDetalleDifCambio.frx":0A6A
      FormatStyle(7)  =   "frmDetalleDifCambio.frx":0B4A
      FormatStyle(8)  =   "frmDetalleDifCambio.frx":1002
      ImageCount      =   1
      ImagePicture(1) =   "frmDetalleDifCambio.frx":144E
      PrinterProperties=   "frmDetalleDifCambio.frx":17A0
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   525
      Left            =   1732
      TabIndex        =   7
      Top             =   5700
      Width           =   4170
      _ExtentX        =   7355
      _ExtentY        =   926
      Custom          =   $"frmDetalleDifCambio.frx":1978
      Orientacion     =   0
      Style           =   1
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1000
      ControlHeigth   =   500
      ControlSeparator=   40
   End
End
Attribute VB_Name = "frmDetalleDifCambio"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public Codigo As String
Public Descripcion As String
Public TipoAdd As String
Dim strSQL As String
Public stipo As String, stipo1 As String
Public CtaContable As String
Private Sub Form_Load()
    txtAno = sAnoContableVigente
    txtPeriodo = sPeriodoContableVigente
End Sub

Private Sub funcBuscar_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Buscar
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "AGREGAR"
            Load frmAddDifCambio
            frmAddDifCambio.sano = txtAno.Text
            frmAddDifCambio.speriodo = txtPeriodo.Text
            frmAddDifCambio.sAccion = "I"
            frmAddDifCambio.cargarDatos
            Set frmAddDifCambio.oParent = Me
            frmAddDifCambio.Show vbModal
            Set frmAddDifCambio = Nothing
            
        Case "MODIFICAR"
            If GridEX1.RowCount = 0 Then Exit Sub
            Load frmAddDifCambio
            frmAddDifCambio.sano = txtAno.Text
            frmAddDifCambio.sAccion = "U"
            frmAddDifCambio.txtdolar = GridEX1.Value(GridEX1.Columns("Tipo_Cambio_Dolar").Index)
            frmAddDifCambio.txteuros = GridEX1.Value(GridEX1.Columns("Tipo_Cambio_Euros").Index)
            frmAddDifCambio.txtmarcos = GridEX1.Value(GridEX1.Columns("Tipo_Cambio_Marcos").Index)
            frmAddDifCambio.txtfrancos = GridEX1.Value(GridEX1.Columns("Tipo_Cambio_Francos").Index)
            frmAddDifCambio.txtyen = GridEX1.Value(GridEX1.Columns("Tipo_Cambio_Yen").Index)
            
            frmAddDifCambio.txtdolarComp = GridEX1.Value(GridEX1.Columns("Tipo_Cambio_Dolar_Compra").Index)
            frmAddDifCambio.txteuroscomp = GridEX1.Value(GridEX1.Columns("Tipo_Cambio_Euros_Compra").Index)
            frmAddDifCambio.txtmarcoscomp = GridEX1.Value(GridEX1.Columns("Tipo_Cambio_Marcos_Compra").Index)
            frmAddDifCambio.txtfrancoscomp = GridEX1.Value(GridEX1.Columns("Tipo_Cambio_Francos_Compra").Index)
            frmAddDifCambio.txtyencomp = GridEX1.Value(GridEX1.Columns("Tipo_Cambio_Yen_Compra").Index)
            
            frmAddDifCambio.DTPFecha = GridEX1.Value(GridEX1.Columns("Fecha").Index)
            frmAddDifCambio.txtPeriodo = GridEX1.Value(GridEX1.Columns("PERIODO").Index)
           ' frmAddDifCambio.DTPFecha.Enabled = False
            frmAddDifCambio.txtPeriodo.Enabled = False
            Set frmAddDifCambio.oParent = Me
            frmAddDifCambio.Show vbModal
            Set frmAddDifCambio = Nothing
            
        Case "ELIMINAR"
        If GridEX1.RowCount = 0 Then Exit Sub
            
            Dim sSQL1 As String
            
            sSQL1 = "CN_MAN_Dif_Cambio '$','$','$'"
            sSQL1 = VBsprintf(sSQL1, "D", GridEX1.Value(GridEX1.Columns("ANO").Index), GridEX1.Value(GridEX1.Columns("PERIODO").Index))
              
            ExecuteCommandSQL cCONNECT, sSQL1
            Buscar
                        
        Case "SALIR"
            conectar
            Unload Me
    End Select
End Sub


Private Sub conectar()
On Error GoTo errx
Dim sSQL As String
Dim vResp As Variant

vResp = MsgBox("Confirma que desea generar la Diferencia de Ajustes? ", vbYesNo + vbExclamation, "CONFIRMACION")
If vResp = vbNo Then Exit Sub

sSQL = "CN_Generar_Ajuste_DifCambio '" & stipo & "','" & txtAno & "','" & txtPeriodo & "','" & vusu & "','" & ComputerName() & "','" & Trim(CtaContable) & "'"
Call ExecuteSQL(cCONNECT, sSQL)

Aviso "Diferencia de Ajustes Efectuado Satisfactoriamente", 2
Buscar

Exit Sub
errx:
    errores err.Number
End Sub

Private Sub TxtAno_GotFocus()
SelectionText txtAno
End Sub

Private Sub TxtAno_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    SendKeys "{TAB}"
End If
End Sub

Private Sub txtPeriodo_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        funcBuscar.SetFocus
    End If
End Sub

Private Sub TxtPeriodo_Gotfocus()
    SelectionText txtPeriodo
End Sub

Public Sub Buscar()
On Error GoTo dprDepurar

Dim sSQL As String

sSQL = "CN_Consulta_Dif_Cambio '$','$'"
sSQL = VBsprintf(sSQL, txtAno.Text, txtPeriodo.Text)

Set GridEX1.ADORecordset = CargarRecordSetDesconectado(sSQL, cCONNECT)

SeteaGrid1
GridEX1.ContinuousScroll = True

Exit Sub

dprDepurar:
errores err.Number

End Sub

Private Sub SeteaGrid1()

GridEX1.Columns("Fecha").Width = 1200
GridEX1.Columns("Tipo_Cambio_Dolar").Width = 1200
GridEX1.Columns("Tipo_Cambio_Euros").Width = 1200
GridEX1.Columns("Tipo_Cambio_Marcos").Width = 1200
GridEX1.Columns("Tipo_Cambio_Francos").Width = 1200
GridEX1.Columns("Tipo_Cambio_Yen").Width = 1200
GridEX1.Columns("Ano").Width = 0
GridEX1.Columns("Periodo").Width = 0
GridEX1.Columns("Cod_Usuario_UltMod").Width = 0
GridEX1.Columns("Fec_UltMod").Width = 0
GridEX1.Columns("Num_Transaccion_Contable_Compras").Width = 0
GridEX1.Columns("Num_Transaccion_Contable_Ventas").Width = 0
GridEX1.Columns("Num_Transaccion_Contable_Financiamientos").Width = 0

GridEX1.Columns("Tipo_Cambio_Dolar").Caption = "TC. Dolar"
GridEX1.Columns("Tipo_Cambio_Euros").Caption = "TC. Euros"
GridEX1.Columns("Tipo_Cambio_Marcos").Caption = "TC. Marcos"
GridEX1.Columns("Tipo_Cambio_Francos").Caption = "TC. Francos"
GridEX1.Columns("Tipo_Cambio_Yen").Caption = "TC. Yen"

'GridEX1.Columns("Tipo_Cambio_Yen").Format = "#,###,###.00"
'GridEX1.Columns("Tipo_Cambio_Dolar").Format = "#,###,###.00"
'GridEX1.Columns("Tipo_Cambio_Euros").Format = "#,###,###.00"
'GridEX1.Columns("Tipo_Cambio_Marcos").Format = "#,###,###.00"
'GridEX1.Columns("Tipo_Cambio_Francos").Format = "#,###,###.00"

End Sub
