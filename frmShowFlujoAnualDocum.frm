VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Begin VB.Form frmShowFlujoAnualDocum 
   Caption         =   "Flujo Anual de Documento"
   ClientHeight    =   6420
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   12870
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6420
   ScaleWidth      =   12870
   StartUpPosition =   2  'CenterScreen
   Begin GridEX20.GridEX GridEX1 
      Height          =   5370
      Left            =   15
      TabIndex        =   0
      TabStop         =   0   'False
      Top             =   60
      Width           =   12780
      _ExtentX        =   22543
      _ExtentY        =   9472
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
      Column(1)       =   "frmShowFlujoAnualDocum.frx":0000
      Column(2)       =   "frmShowFlujoAnualDocum.frx":00C8
      FormatStylesCount=   9
      FormatStyle(1)  =   "frmShowFlujoAnualDocum.frx":016C
      FormatStyle(2)  =   "frmShowFlujoAnualDocum.frx":02A4
      FormatStyle(3)  =   "frmShowFlujoAnualDocum.frx":0354
      FormatStyle(4)  =   "frmShowFlujoAnualDocum.frx":0408
      FormatStyle(5)  =   "frmShowFlujoAnualDocum.frx":04E0
      FormatStyle(6)  =   "frmShowFlujoAnualDocum.frx":0598
      FormatStyle(7)  =   "frmShowFlujoAnualDocum.frx":0678
      FormatStyle(8)  =   "frmShowFlujoAnualDocum.frx":0704
      FormatStyle(9)  =   "frmShowFlujoAnualDocum.frx":07B4
      ImageCount      =   0
      PrinterProperties=   "frmShowFlujoAnualDocum.frx":0844
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   675
      Left            =   4440
      TabIndex        =   1
      Top             =   5640
      Width           =   3120
      _ExtentX        =   5503
      _ExtentY        =   1191
      Custom          =   $"frmShowFlujoAnualDocum.frx":0A1C
      Orientacion     =   0
      Style           =   1
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1000
      ControlHeigth   =   650
      ControlSeparator=   40
   End
End
Attribute VB_Name = "frmShowFlujoAnualDocum"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public sAno As String
Public sPeriodo As String
Public sCod_Moneda As String
Public sCod_tipoori As String
Public sNum_Corre As String
Public sCod_CtaCont As String
Public sCod_Conta As String
Public sDes_Conta As String


Public Sub Buscar()

On Error GoTo dprDepurar

Dim sSQL As String

sSQL = "CN_Consulta_CtaCte_Flujo_Mensual '$','$','$','$','$' ,'$'"
sSQL = VBsprintf(sSQL, sAno, sPeriodo, sCod_Moneda, sCod_tipoori, sNum_Corre, sCod_CtaCont)

Set GridEX1.ADORecordset = CargarRecordSetDesconectado(sSQL, cCONNECT)
SeteaGrid1
GridEX1.ContinuousScroll = True

Exit Sub

dprDepurar:

errores err.Number
  
End Sub



Private Sub cmdBuscar_Click()
    Buscar
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "MOVIMIENTOS"
        Case "IMPRIMIR"
        Case "IMPALGUNOSEGRESOS"
        Case "VERMOVIM"
            If GridEX1.RowCount = 0 Then Exit Sub
            Load frmShowConsultaMovim
            frmShowConsultaMovim.txtAno = sAno
            frmShowConsultaMovim.txtPeriodo = sPeriodo
             frmShowConsultaMovim.txtCuenta = sCod_Conta     'GridEX1.Value(GridEX1.Columns("Cod_CtaCont").Index)
            frmShowConsultaMovim.txtDes_Cuenta = sDes_Conta  'GridEX1.Value(GridEX1.Columns("DES_CtaCont").Index)
            frmShowConsultaMovim.sNum_Corre = sNum_Corre
            frmShowConsultaMovim.sCod_tipoori = sCod_tipoori
            frmShowConsultaMovim.fraDatos.Visible = False
            frmShowConsultaMovim.WindowState = 0
            frmShowConsultaMovim.sOpcion = "5"
            frmShowConsultaMovim.Buscar
            frmShowConsultaMovim.fraMovim.Top = frmShowConsultaMovim.fraDatos.Top
            frmShowConsultaMovim.FunctButt1.Top = frmShowConsultaMovim.fraDatos.Top
            frmShowConsultaMovim.FunctButt1.ChangeProperty "ENABLED", 0, False
            frmShowConsultaMovim.FunctButt1.ChangeProperty "ENABLED", 1, False
            frmShowConsultaMovim.FunctButt1.ChangeProperty "ENABLED", 2, False
            frmShowConsultaMovim.Show vbModal
            Set frmShowConsultaMovim = Nothing
        Case "SALIR"
            Unload Me
    End Select
End Sub


Private Sub GridEX1_DblClick()
    Dim I As Integer
    For I = 1 To GridEX1.Columns.Count
        Debug.Print GridEX1.Name & ".Columns(" & Chr(34) & GridEX1.Columns(I).Key & Chr(34) & ").width = " & CStr(GridEX1.Columns(I).Width)
    Next
    
    For I = 1 To GridEX1.Columns.Count
        Debug.Print GridEX1.Name & ".Columns(" & Chr(34) & GridEX1.Columns(I).Key & Chr(34) & ").CAPTION = " & Chr(34) & CStr(GridEX1.Columns(I).Key) & Chr(34)
    Next
End Sub

Private Sub SeteaGrid1()
GridEX1.Columns("Periodo").Width = 645
GridEX1.Columns("Registro").Width = 1150
GridEX1.Columns("Saldo_Inicial").Width = 1500
'GridEX1.Columns("Imp_Debe").Width = 1500
'GridEX1.Columns("Imp_Haber").Width = 1500
GridEX1.Columns("Saldo_Final").Width = 1500


GridEX1.Columns("Imp_Debe_Soles").Width = 1300
GridEX1.Columns("Imp_Haber_Soles").Width = 1300
GridEX1.Columns("Imp_Debe_Dolares").Width = 1380
GridEX1.Columns("Imp_Haber_Dolares").Width = 1440
GridEX1.Columns("Imp_Otros").Width = 780
GridEX1.Columns("Saldo_Inicial").Width = 1280
GridEX1.Columns("Imp_Debe").Width = 1200
GridEX1.Columns("Imp_Haber").Width = 1210
GridEX1.Columns("Saldo_Final").Width = 1200
GridEX1.Columns("Imp_Debe_bruto").Width = 1200
GridEX1.Columns("Imp_Haber_Bruto").Width = 1280
GridEX1.Columns("Saldo_Final_Bruto").Width = 1200
GridEX1.Columns("Saldo_Inicial_Bruto").Width = 1400

GridEX1.Columns("Periodo").Caption = "Periodo"
GridEX1.Columns("Saldo_Inicial").Caption = "Saldo Inicio Mes"
GridEX1.Columns("Imp_Debe").Caption = "Imp. Debe Mes"
GridEX1.Columns("Imp_Haber").Caption = "Imp. Haber Mes"
GridEX1.Columns("Saldo_Final").Caption = "Saldo Final Mes"

GridEX1.Columns("Imp_Debe_Soles").Caption = "Imp. Debe Soles"
GridEX1.Columns("Imp_Haber_Soles").Caption = "Imp. Haber Soles"
GridEX1.Columns("Imp_Debe_Dolares").Caption = "Imp. Debe Dolares"
GridEX1.Columns("Imp_Haber_Dolares").Caption = "Imp. Haber Dolares"
GridEX1.Columns("Imp_Otros").Caption = "Imp. Otros"
GridEX1.Columns("Saldo_Inicial_Bruto").Caption = "Saldo Inicial Bruto"
GridEX1.Columns("Imp_AcumDifCambioDebe").Caption = "Imp. AcumDifCambioDebe"
GridEX1.Columns("Imp_AcumDifCambioHaber").Caption = "Imp. AcumDifCambioHaber"
GridEX1.Columns("Imp_Debe_bruto").Caption = "Imp. Debe bruto"
GridEX1.Columns("Imp_DifCambioDebe").Caption = "Imp. DifCambioDebe"
GridEX1.Columns("Imp_Haber_Bruto").Caption = "Imp. Haber Bruto"
GridEX1.Columns("Imp_DifCambioHaber").Caption = "Imp. DifCambioHaber"
GridEX1.Columns("Saldo_Final_Bruto").Caption = "Saldo Final Bruto"


GridEX1.Columns("Saldo_Inicial").Format = "#,###,###.00"
GridEX1.Columns("Imp_Debe").Format = "#,###,###.00"
GridEX1.Columns("Imp_Haber").Format = "#,###,###.00"
GridEX1.Columns("Saldo_Final").Format = "#,###,###.00"



GridEX1.Columns("Imp_Debe_Soles").Format = "#,###,###.00"
GridEX1.Columns("Imp_Haber_Soles").Format = "#,###,###.00"
GridEX1.Columns("Imp_Debe_Dolares").Format = "#,###,###.00"
GridEX1.Columns("Imp_Haber_Dolares").Format = "#,###,###.00"
GridEX1.Columns("Imp_Otros").Format = "#,###,###.00"
GridEX1.Columns("Saldo_Inicial_Bruto").Format = "#,###,###.00"
GridEX1.Columns("Imp_AcumDifCambioDebe").Format = "#,###,###.00"
GridEX1.Columns("Imp_AcumDifCambioHaber").Format = "#,###,###.00"
GridEX1.Columns("Imp_Debe_bruto").Format = "#,###,###.00"
GridEX1.Columns("Imp_DifCambioDebe").Format = "#,###,###.00"
GridEX1.Columns("Imp_Haber_Bruto").Format = "#,###,###.00"
GridEX1.Columns("Imp_DifCambioHaber").Format = "#,###,###.00"
GridEX1.Columns("Saldo_Final_Bruto").Format = "#,###,###.00"



End Sub


Private Sub Imprimir()
On Error GoTo Errox
Dim sSQL As String
Dim oo As Object
Dim Ruta As String

    'Ruta = vRuta & "\FlujoAnual.xlt"
    
    Set oo = CreateObject("excel.application")
    oo.workbooks.Open Ruta
    oo.Visible = True
    oo.DisplayAlerts = False
    
    'oo.Run "Reporte", sTipo, sCod_Banco, sSec_Cuenta_BAnco, sAno, cCONNECT
    Set oo = Nothing
    
    Exit Sub
Errox:
    errores err.Number
    GridEX1.Redraw = True

End Sub

Private Sub GridEX1_RowFormat(RowBuffer As GridEX20.JSRowData)
    If sCod_Moneda = "USD" Then  ' And RowBuffer.Value(GridEX1.Columns("Saldo_Final").Index) >= 0 Then

        RowBuffer.CellStyle(GridEX1.Columns("SALDO_INICIAL").Index) = "DOLARES"
        RowBuffer.CellStyle(GridEX1.Columns("IMP_DEBE").Index) = "DOLARES"
        RowBuffer.CellStyle(GridEX1.Columns("IMP_HABER").Index) = "DOLARES"
        RowBuffer.CellStyle(GridEX1.Columns("SALDO_FINAL").Index) = "DOLARES"
    End If
    If sCod_Moneda = "SOL" Then ' And RowBuffer.Value(GridEX1.Columns("Saldo_Final").Index) >= 0 Then
        RowBuffer.CellStyle(GridEX1.Columns("SALDO_INICIAL").Index) = "SOLES"
        RowBuffer.CellStyle(GridEX1.Columns("IMP_DEBE").Index) = "SOLES"
        RowBuffer.CellStyle(GridEX1.Columns("IMP_HABER").Index) = "SOLES"
        RowBuffer.CellStyle(GridEX1.Columns("SALDO_FINAL").Index) = "SOLES"

    End If
    
    If RowBuffer.Value(GridEX1.Columns("Saldo_Final").Index) < 0 Then
        RowBuffer.CellStyle(GridEX1.Columns("SALDO_FINAL").Index) = "NEGATIVO"
    End If

End Sub

