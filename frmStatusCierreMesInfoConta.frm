VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Begin VB.Form frmStatusCierreMesInfoConta 
   Caption         =   "Status de cierre de mes - Informacion contable"
   ClientHeight    =   9960
   ClientLeft      =   60
   ClientTop       =   360
   ClientWidth     =   15750
   LinkTopic       =   "Form1"
   ScaleHeight     =   9960
   ScaleWidth      =   15750
   StartUpPosition =   2  'CenterScreen
   Begin VB.PictureBox pctDatos 
      Appearance      =   0  'Flat
      BackColor       =   &H80000004&
      ForeColor       =   &H80000008&
      Height          =   525
      Left            =   60
      ScaleHeight     =   495
      ScaleWidth      =   15585
      TabIndex        =   1
      Top             =   60
      Width           =   15615
      Begin VB.TextBox txtAnio 
         Height          =   315
         Left            =   570
         MaxLength       =   4
         TabIndex        =   0
         Top             =   90
         Width           =   1005
      End
      Begin FunctionsButtons.FunctButt FunctButt1 
         Height          =   420
         Left            =   1740
         TabIndex        =   3
         Top             =   37
         Width           =   1050
         _ExtentX        =   1852
         _ExtentY        =   741
         Custom          =   "0~0~BUSCAR~Verdadero~Verdadero~&Buscar~0~0~4~~0~Verdadero~Falso~&Buscar~"
         Orientacion     =   0
         Style           =   1
         Language        =   1
         TypeImageList   =   0
         ControlWidth    =   1000
         ControlHeigth   =   400
         ControlSeparator=   110
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Año :"
         Height          =   195
         Left            =   90
         TabIndex        =   2
         Top             =   150
         Width           =   375
      End
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   8685
      Left            =   60
      TabIndex        =   4
      Top             =   600
      Width           =   15615
      _ExtentX        =   27543
      _ExtentY        =   15319
      Version         =   "2.0"
      AutomaticSort   =   -1  'True
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      MethodHoldFields=   -1  'True
      SelectionStyle  =   1
      Options         =   8
      RecordsetType   =   1
      AllowEdit       =   0   'False
      GroupByBoxVisible=   0   'False
      ImageCount      =   1
      ImagePicture1   =   "frmStatusCierreMesInfoConta.frx":0000
      DataMode        =   1
      ColumnHeaderHeight=   285
      ColumnsCount    =   2
      Column(1)       =   "frmStatusCierreMesInfoConta.frx":0352
      Column(2)       =   "frmStatusCierreMesInfoConta.frx":041A
      FormatStylesCount=   8
      FormatStyle(1)  =   "frmStatusCierreMesInfoConta.frx":04BE
      FormatStyle(2)  =   "frmStatusCierreMesInfoConta.frx":05F6
      FormatStyle(3)  =   "frmStatusCierreMesInfoConta.frx":06A6
      FormatStyle(4)  =   "frmStatusCierreMesInfoConta.frx":075A
      FormatStyle(5)  =   "frmStatusCierreMesInfoConta.frx":0832
      FormatStyle(6)  =   "frmStatusCierreMesInfoConta.frx":08EA
      FormatStyle(7)  =   "frmStatusCierreMesInfoConta.frx":09CA
      FormatStyle(8)  =   "frmStatusCierreMesInfoConta.frx":0B1A
      ImageCount      =   1
      ImagePicture(1) =   "frmStatusCierreMesInfoConta.frx":0BFE
      PrinterProperties=   "frmStatusCierreMesInfoConta.frx":0F50
   End
   Begin FunctionsButtons.FunctButt FunctButt2 
      Height          =   525
      Left            =   6780
      TabIndex        =   5
      Top             =   9360
      Width           =   2160
      _ExtentX        =   3810
      _ExtentY        =   926
      Custom          =   $"frmStatusCierreMesInfoConta.frx":1128
      Orientacion     =   0
      Style           =   1
      Language        =   1
      TypeImageList   =   0
      ControlWidth    =   1000
      ControlHeigth   =   500
      ControlSeparator=   110
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   1260
      Top             =   7920
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "frmStatusCierreMesInfoConta"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False


Private Sub Form_Load()
    txtAnio = Year(Date)
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
    Case "BUSCAR"
        Call Buscar
End Select
End Sub

Private Sub FunctButt2_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case "IMPRIMIR"
    Imprimir
Case "CAMBEST"
    CambioEstado
Case "SALIR"
Unload Me
End Select
End Sub

Sub CambioEstado()
    On Error GoTo Salvar_DatosErr
    Dim Strsql As String
    
    If MsgBox("Seguro que desea cambiar el estado del mes " & MonthName((GridEX1.Col - 2)) & "", vbQuestion + vbYesNo, "Mensaje del sistema") = vbNo Then Exit Sub
    Screen.MousePointer = vbHourglass
''''''''''''''''''''

       Strsql = "EXEC CN_CAMBIAR_STATUS_CIERRE_MENSUAL_TIPO_DIARIO '" & txtAnio.Text & "','" & _
       (GridEX1.Col - 2) & "','" & _
       GridEX1.Value(GridEX1.Columns("COD_TIPODIARIO").Index) & "','" & _
       vusu & "','" & _
       ComputerName & "'"

        ExecuteCommandSQL cCONNECT, Strsql

        Screen.MousePointer = vbDefault
        MsgBox "Los datos fueron procesados con éxito.", vbInformation, "Mensaje"
        Buscar
    Exit Sub
Salvar_DatosErr:
    Screen.MousePointer = vbDefault
    ErrorHandler err, "Salvar_Datos"
End Sub



Private Sub txtAnio_KeyDown(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyReturn And Len(txtAnio) = 4 Then FunctButt1.SetFocus
End Sub

Private Sub txtAnio_KeyPress(KeyAscii As Integer)
If KeyAscii = 8 Then
    KeyAscii = 8
ElseIf Not (KeyAscii >= 48 And KeyAscii <= 57) Then
    KeyAscii = 0
    Beep
End If
End Sub

Public Sub Buscar()
On Error GoTo dprDepurar
Dim sSql As String

If RTrim(txtAnio.Text) = "" Then
    Aviso "Ingrese Año", 2
    Exit Sub
End If

sSql = " CN_STATUS_INFORMACION_CONTABLE '$','$'"
sSql = VBsprintf(sSql, txtAnio.Text, vusu)


Set GridEX1.ADORecordset = CargarRecordSetDesconectado(sSql, cCONNECT)

GridEX1.Columns("COD_TIPODIARIO").Caption = "Tipo Diario"
GridEX1.Columns("DES_TIPODIARIO").Caption = "Descrip. Tipo Diario"
GridEX1.Columns("COD_SUBDIARIO").Caption = "Subdiario"
GridEX1.Columns("DES_SUBDIARIO").Caption = "Descrip. Sub Diario"

GridEX1.Columns("COD_TIPODIARIO").Width = 800
GridEX1.Columns("DES_TIPODIARIO").Width = 3000
GridEX1.Columns("COD_SUBDIARIO").Width = 500
GridEX1.Columns("DES_SUBDIARIO").Width = 1500

'GridEX1.Columns("Apertura").ColumnType = jgexIconAndText
GridEX1.Columns("Enero").ColumnType = jgexIconAndText
GridEX1.Columns("Enero").Width = 800
GridEX1.Columns("Febrero").ColumnType = jgexIconAndText
GridEX1.Columns("Febrero").Width = 800
GridEX1.Columns("Marzo").ColumnType = jgexIconAndText
GridEX1.Columns("Marzo").Width = 800
GridEX1.Columns("Abril").ColumnType = jgexIconAndText
GridEX1.Columns("Abril").Width = 800
GridEX1.Columns("Mayo").ColumnType = jgexIconAndText
GridEX1.Columns("Mayo").Width = 800
GridEX1.Columns("Junio").ColumnType = jgexIconAndText
GridEX1.Columns("Junio").Width = 800
GridEX1.Columns("Julio").ColumnType = jgexIconAndText
GridEX1.Columns("Julio").Width = 800
GridEX1.Columns("Agosto").ColumnType = jgexIconAndText
GridEX1.Columns("Agosto").Width = 800
GridEX1.Columns("Setiembre").ColumnType = jgexIconAndText
GridEX1.Columns("Setiembre").Width = 800
GridEX1.Columns("Octubre").ColumnType = jgexIconAndText
GridEX1.Columns("Octubre").Width = 800
GridEX1.Columns("Noviembre").ColumnType = jgexIconAndText
GridEX1.Columns("Noviembre").Width = 800
GridEX1.Columns("Diciembre").ColumnType = jgexIconAndText
GridEX1.Columns("Diciembre").Width = 800

Exit Sub

dprDepurar:
errores err.Number
  
End Sub

Private Sub GridEX1_RowFormat(RowBuffer As GridEX20.JSRowData)
Dim fmtCon  As JSFmtCondition
    
RowBuffer.CellStyle(GridEX1.Columns("Enero").Index) = IIf(RowBuffer.Value(GridEX1.Columns("Enero").Index) = "N", "PENDIENTE", IIf(RowBuffer.Value(GridEX1.Columns("Enero").Index) = "S", "EXPLOSIONADO", "Default"))
RowBuffer.CellStyle(GridEX1.Columns("Febrero").Index) = IIf(RowBuffer.Value(GridEX1.Columns("Febrero").Index) = "N", "PENDIENTE", IIf(RowBuffer.Value(GridEX1.Columns("Febrero").Index) = "S", "EXPLOSIONADO", "Default"))
RowBuffer.CellStyle(GridEX1.Columns("Marzo").Index) = IIf(RowBuffer.Value(GridEX1.Columns("Marzo").Index) = "N", "PENDIENTE", IIf(RowBuffer.Value(GridEX1.Columns("Marzo").Index) = "S", "EXPLOSIONADO", "Default"))
RowBuffer.CellStyle(GridEX1.Columns("Abril").Index) = IIf(RowBuffer.Value(GridEX1.Columns("Abril").Index) = "N", "PENDIENTE", IIf(RowBuffer.Value(GridEX1.Columns("Abril").Index) = "S", "EXPLOSIONADO", "Default"))
RowBuffer.CellStyle(GridEX1.Columns("Mayo").Index) = IIf(RowBuffer.Value(GridEX1.Columns("Mayo").Index) = "N", "PENDIENTE", IIf(RowBuffer.Value(GridEX1.Columns("Mayo").Index) = "S", "EXPLOSIONADO", "Default"))
RowBuffer.CellStyle(GridEX1.Columns("Junio").Index) = IIf(RowBuffer.Value(GridEX1.Columns("Junio").Index) = "N", "PENDIENTE", IIf(RowBuffer.Value(GridEX1.Columns("Junio").Index) = "S", "EXPLOSIONADO", "Default"))
RowBuffer.CellStyle(GridEX1.Columns("Julio").Index) = IIf(RowBuffer.Value(GridEX1.Columns("Julio").Index) = "N", "PENDIENTE", IIf(RowBuffer.Value(GridEX1.Columns("Julio").Index) = "S", "EXPLOSIONADO", "Default"))
RowBuffer.CellStyle(GridEX1.Columns("Agosto").Index) = IIf(RowBuffer.Value(GridEX1.Columns("Agosto").Index) = "N", "PENDIENTE", IIf(RowBuffer.Value(GridEX1.Columns("Agosto").Index) = "S", "EXPLOSIONADO", "Default"))
RowBuffer.CellStyle(GridEX1.Columns("Setiembre").Index) = IIf(RowBuffer.Value(GridEX1.Columns("Setiembre").Index) = "N", "PENDIENTE", IIf(RowBuffer.Value(GridEX1.Columns("Setiembre").Index) = "S", "EXPLOSIONADO", "Default"))
RowBuffer.CellStyle(GridEX1.Columns("Octubre").Index) = IIf(RowBuffer.Value(GridEX1.Columns("Octubre").Index) = "N", "PENDIENTE", IIf(RowBuffer.Value(GridEX1.Columns("Octubre").Index) = "S", "EXPLOSIONADO", "Default"))
RowBuffer.CellStyle(GridEX1.Columns("Noviembre").Index) = IIf(RowBuffer.Value(GridEX1.Columns("Noviembre").Index) = "N", "PENDIENTE", IIf(RowBuffer.Value(GridEX1.Columns("Noviembre").Index) = "S", "EXPLOSIONADO", "Default"))
RowBuffer.CellStyle(GridEX1.Columns("Diciembre").Index) = IIf(RowBuffer.Value(GridEX1.Columns("Diciembre").Index) = "N", "PENDIENTE", IIf(RowBuffer.Value(GridEX1.Columns("Diciembre").Index) = "S", "EXPLOSIONADO", "Default"))

End Sub

Private Sub Imprimir()
On Error GoTo Errox
Dim sSql As String
Dim oo As Object
Dim Ruta As String

    Ruta = vRuta & "\RptStatusCierreMes.XLT"
    
    Set oo = CreateObject("excel.application")
    oo.workbooks.Open Ruta
    oo.Visible = True
    oo.DisplayAlerts = False
    
Dim strEmpresa As String, Strsql As String

Strsql = "SELECT Des_Empresa from seg_empresas where Cod_Empresa = '" & vemp & "'"
strEmpresa = Trim(DevuelveCampo(Strsql, cSEGURIDAD))

    oo.Run "Reporte", GridEX1.ADORecordset, txtAnio, strEmpresa
    Set oo = Nothing
    
    Exit Sub
Errox:
    errores err.Number
    GridEX1.Redraw = True

End Sub
