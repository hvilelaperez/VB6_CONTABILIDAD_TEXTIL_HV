VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Begin VB.Form frmShowRegistroCostos 
   Caption         =   "Libro Registro de Costos"
   ClientHeight    =   7035
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   12990
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7035
   ScaleWidth      =   12990
   StartUpPosition =   2  'CenterScreen
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   630
      Left            =   6600
      TabIndex        =   0
      Top             =   6225
      Width           =   6240
      _ExtentX        =   11007
      _ExtentY        =   1111
      Custom          =   $"frmShowRegistroCostos.frx":0000
      Orientacion     =   0
      Style           =   1
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1000
      ControlHeigth   =   600
      ControlSeparator=   40
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   5835
      Left            =   100
      TabIndex        =   1
      Top             =   120
      Width           =   12735
      _ExtentX        =   22463
      _ExtentY        =   10292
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
      ImagePicture1   =   "frmShowRegistroCostos.frx":01C4
      DataMode        =   1
      ColumnHeaderHeight=   285
      ColumnsCount    =   4
      Column(1)       =   "frmShowRegistroCostos.frx":0516
      Column(2)       =   "frmShowRegistroCostos.frx":05DE
      Column(3)       =   "frmShowRegistroCostos.frx":0682
      Column(4)       =   "frmShowRegistroCostos.frx":0726
      FormatStylesCount=   8
      FormatStyle(1)  =   "frmShowRegistroCostos.frx":0802
      FormatStyle(2)  =   "frmShowRegistroCostos.frx":093A
      FormatStyle(3)  =   "frmShowRegistroCostos.frx":09EA
      FormatStyle(4)  =   "frmShowRegistroCostos.frx":0A9E
      FormatStyle(5)  =   "frmShowRegistroCostos.frx":0B76
      FormatStyle(6)  =   "frmShowRegistroCostos.frx":0C2E
      FormatStyle(7)  =   "frmShowRegistroCostos.frx":0D0E
      FormatStyle(8)  =   "frmShowRegistroCostos.frx":11C6
      ImageCount      =   1
      ImagePicture(1) =   "frmShowRegistroCostos.frx":1612
      PrinterProperties=   "frmShowRegistroCostos.frx":1964
   End
   Begin VB.Line Line1 
      BorderColor     =   &H80000006&
      X1              =   80
      X2              =   12880
      Y1              =   6120
      Y2              =   6120
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   0
      Top             =   6240
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "frmShowRegistroCostos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim strSQL As String

Private Sub Form_Load()
    Call Buscar
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "ADICIONAR"
            Load frmShowRegistroCostosDetalle
            frmShowRegistroCostosDetalle.vAccion = "I"
            frmShowRegistroCostosDetalle.Caption = "Adicionar Registro de Costos"
            frmShowRegistroCostosDetalle.TxtAno.Enabled = True
            frmShowRegistroCostosDetalle.Show vbModal
            Set frmShowRegistroCostosDetalle = Nothing
            Call Buscar
        Case "MODIFICAR"
            If GridEX1.RowCount = 0 Then Exit Sub
            
            Load frmShowRegistroCostosDetalle
            frmShowRegistroCostosDetalle.vAccion = "U"
            frmShowRegistroCostosDetalle.vAno = GridEX1.Value(GridEX1.Columns("Ano").Index)
            frmShowRegistroCostosDetalle.TxtCos_Inicial = Format(GridEX1.Value(GridEX1.Columns("Cos_Inicial").Index), "#,##0.00")
            frmShowRegistroCostosDetalle.TxtCos_Produccion = Format(GridEX1.Value(GridEX1.Columns("Cos_Produccion").Index), "#,##0.00")
            frmShowRegistroCostosDetalle.TxtCos_Final = Format(GridEX1.Value(GridEX1.Columns("Cos_Final").Index), "#,##0.00")
            frmShowRegistroCostosDetalle.TxtCos_Ajuste = Format(GridEX1.Value(GridEX1.Columns("Cos_Ajuste").Index), "#,##0.00")
            frmShowRegistroCostosDetalle.Caption = "Modificar Registro de Costos"
            frmShowRegistroCostosDetalle.Buscar
            frmShowRegistroCostosDetalle.Show vbModal
            Set frmShowRegistroCostosDetalle = Nothing
            Call Buscar
        Case "ELIMINAR"
            If GridEX1.RowCount = 0 Then Exit Sub
            
            If MsgBox("Esta seguro de Eliminar el registro ??", vbQuestion + vbYesNo + vbDefaultButton2, "Aviso") = vbNo Then Exit Sub
            Call Eliminar
                                   
        Case "CONSULTAR"
            Load frmShowRegistroCostosDetalle
            frmShowRegistroCostosDetalle.vAccion = "V"
            frmShowRegistroCostosDetalle.vAno = GridEX1.Value(GridEX1.Columns("Ano").Index)
            frmShowRegistroCostosDetalle.TxtCos_Inicial = Format(GridEX1.Value(GridEX1.Columns("Cos_Inicial").Index), "#,##0.00")
            frmShowRegistroCostosDetalle.TxtCos_Produccion = Format(GridEX1.Value(GridEX1.Columns("Cos_Produccion").Index), "#,##0.00")
            frmShowRegistroCostosDetalle.TxtCos_Final = Format(GridEX1.Value(GridEX1.Columns("Cos_Final").Index), "#,##0.00")
            frmShowRegistroCostosDetalle.TxtCos_Ajuste = Format(GridEX1.Value(GridEX1.Columns("Cos_Ajuste").Index), "#,##0.00")
            frmShowRegistroCostosDetalle.Caption = "Consultar Registro de Costos"
            frmShowRegistroCostosDetalle.Buscar
            frmShowRegistroCostosDetalle.Show vbModal
            Set frmShowRegistroCostosDetalle = Nothing
            
        Case "IMPRIMIR"
            If GridEX1.RowCount = 0 Then Exit Sub
            Call Reporte
        Case "SALIR"
            Unload Me
    End Select
End Sub

Public Sub Buscar()
On Error GoTo dprDepurar

Dim sSQL As String

sSQL = "EXEC CN_CONSULTA_CN_RESGISTRO_COSTOS"

Set GridEX1.ADORecordset = CargarRecordSetDesconectado(sSQL, cCONNECT)

FormatoGrilla
GridEX1.ContinuousScroll = True

Exit Sub

dprDepurar:
errores err.Number
  
End Sub

Private Sub FormatoGrilla()
With GridEX1

    .Columns("Ano").Width = 1000
    .Columns("Cos_Inicial").Width = 1800
    .Columns("Cos_Produccion").Width = 1800
    .Columns("Cos_Final").Width = 1800
    .Columns("Cos_Ajuste").Width = 1800
    .Columns("Cod_Usuario").Width = 1500
    .Columns("Fec_Registro").Width = 2500
    
    .Columns("Ano").Caption = "Año"
    .Columns("Cos_Inicial").Caption = "Costo Inv. Inicial"
    .Columns("Cos_Produccion").Caption = "Costo Producción"
    .Columns("Cos_Final").Caption = "Costo Inv. Final"
    .Columns("Cos_Ajuste").Caption = "Ajustes Diversos"
    .Columns("Cod_Usuario").Caption = "Usuario"
    .Columns("Fec_Registro").Caption = "Fec.Registro"
    
    .Columns("Ano").HeaderAlignment = jgexAlignCenter
    .Columns("Cos_Inicial").HeaderAlignment = jgexAlignCenter
    .Columns("Cos_Produccion").HeaderAlignment = jgexAlignCenter
    .Columns("Cos_Final").HeaderAlignment = jgexAlignCenter
    .Columns("Cos_Ajuste").HeaderAlignment = jgexAlignCenter
    .Columns("Cod_Usuario").HeaderAlignment = jgexAlignCenter
    .Columns("Fec_Registro").HeaderAlignment = jgexAlignCenter
    
    .Columns("Ano").TextAlignment = jgexAlignCenter
    .Columns("Cod_Usuario").TextAlignment = jgexAlignCenter
    
    .Columns("Cos_Inicial").Format = "#,##0.00"
    .Columns("Cos_Produccion").Format = "#,##0.00"
    .Columns("Cos_Final").Format = "#,##0.00"
    .Columns("Cos_Ajuste").Format = "#,##0.00"

End With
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
On Error GoTo hand
Dim oo As Object
Dim Ruta As String
Dim rsExportar As ADODB.Recordset

    strSQL = "CN_CONSULTA_CN_RESGISTRO_COSTOS"
    Set rsExportar = CargarRecordSetDesconectado(strSQL, cCONNECT)
     
    Ruta = App.Path & "\RptLista.xlt"
    Screen.MousePointer = 11
    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open Ruta
    oo.Visible = True
    oo.DisplayAlerts = False
    oo.Run "reporte", Me.Caption, rsExportar, vemp
    Set oo = Nothing
    Screen.MousePointer = 0
Exit Sub
hand:
    Screen.MousePointer = 0
    ErrorHandler err, "Reporte"
    Set oo = Nothing
End Sub
Private Sub Eliminar()
On Error GoTo errx:
Dim sSQL As String

sSQL = "UP_MANT_CN_REGISTRO_COSTOS '$', '$', $, $, $, $, '$'"
sSQL = VBsprintf(sSQL, "D", GridEX1.Value(GridEX1.Columns("ANO").Index), 0, 0, 0, 0, vusu)

ExecuteSQL cCONNECT, sSQL

MsgBox "Registro Eliminado Correctamente..", vbInformation, Me.Caption
Call Buscar

Exit Sub
errx:
    errores err.Number
End Sub

