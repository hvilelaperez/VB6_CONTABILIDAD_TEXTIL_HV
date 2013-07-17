VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Begin VB.Form frmResultadosAnuales 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Resultados Anuales"
   ClientHeight    =   8895
   ClientLeft      =   -4515
   ClientTop       =   540
   ClientWidth     =   14685
   LinkTopic       =   "Form1"
   ScaleHeight     =   8895
   ScaleWidth      =   14685
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame1 
      Appearance      =   0  'Flat
      ForeColor       =   &H80000008&
      Height          =   855
      Left            =   60
      TabIndex        =   2
      Top             =   0
      Width           =   7455
      Begin VB.CommandButton cmdBuscar 
         Caption         =   "Buscar"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   495
         Left            =   5520
         TabIndex        =   6
         Top             =   240
         Width           =   1575
      End
      Begin VB.TextBox txtAno 
         BackColor       =   &H80000014&
         Height          =   285
         Left            =   720
         MaxLength       =   4
         TabIndex        =   5
         Top             =   405
         Width           =   855
      End
      Begin VB.TextBox txtNom_Moneda 
         Height          =   285
         Left            =   3600
         TabIndex        =   4
         Top             =   405
         Width           =   1680
      End
      Begin VB.TextBox txtCod_Moneda 
         Height          =   285
         Left            =   2760
         TabIndex        =   3
         Top             =   405
         Width           =   855
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Moneda"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   210
         Left            =   1920
         TabIndex        =   8
         Top             =   450
         Width           =   750
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Año"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   210
         Left            =   240
         TabIndex        =   7
         Tag             =   "Document Type"
         Top             =   450
         Width           =   360
      End
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   7035
      Left            =   60
      TabIndex        =   0
      Top             =   1020
      Width           =   14520
      _ExtentX        =   25612
      _ExtentY        =   12409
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
      ImagePicture1   =   "frmResultadosAnuales.frx":0000
      DataMode        =   1
      FontName        =   "Arial"
      GridLines       =   2
      BackColorBkg    =   16056319
      ColumnHeaderHeight=   285
      ColumnsCount    =   4
      Column(1)       =   "frmResultadosAnuales.frx":0352
      Column(2)       =   "frmResultadosAnuales.frx":041A
      Column(3)       =   "frmResultadosAnuales.frx":04BE
      Column(4)       =   "frmResultadosAnuales.frx":0562
      FormatStylesCount=   8
      FormatStyle(1)  =   "frmResultadosAnuales.frx":063E
      FormatStyle(2)  =   "frmResultadosAnuales.frx":0766
      FormatStyle(3)  =   "frmResultadosAnuales.frx":0816
      FormatStyle(4)  =   "frmResultadosAnuales.frx":08CA
      FormatStyle(5)  =   "frmResultadosAnuales.frx":09A2
      FormatStyle(6)  =   "frmResultadosAnuales.frx":0A5A
      FormatStyle(7)  =   "frmResultadosAnuales.frx":0B3A
      FormatStyle(8)  =   "frmResultadosAnuales.frx":0FF2
      ImageCount      =   1
      ImagePicture(1) =   "frmResultadosAnuales.frx":143E
      PrinterProperties=   "frmResultadosAnuales.frx":1790
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   525
      Left            =   5460
      TabIndex        =   1
      Top             =   8280
      Width           =   4320
      _ExtentX        =   7620
      _ExtentY        =   926
      Custom          =   $"frmResultadosAnuales.frx":1968
      Orientacion     =   0
      Style           =   1
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1400
      ControlHeigth   =   500
      ControlSeparator=   40
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   8400
      Top             =   120
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "frmResultadosAnuales"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public codigo As String
Public descripcion As String


Private Sub Form_Load()
    txtAno.Text = Year(Date)
End Sub

Private Sub txtAno_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        txtCod_Moneda.SetFocus
    End If
End Sub

Private Sub TxtCod_Moneda_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        If Trim(txtCod_Moneda.Text) = "" Then
             Call MUESTRA_MONEDAS(3)
        Else
            Call MUESTRA_MONEDAS(1)
        End If
    End If
End Sub

Private Sub cmdBuscar_Click()
    Call Buscar
End Sub

Private Sub GridEX1_DblClick()
    Call VER_DETALLE
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "IMPRIMIR": Call Imprimir
        Case "DETALLE": Call VER_DETALLE
        Case "SALIR"
            Unload Me
    End Select
End Sub


'************************************************************************************************************************************************************************************
'--> PROCEDIMIENTOS DE USUARIO
'************************************************************************************************************************************************************************************
Private Sub VER_DETALLE()
    If GridEX1.RowCount = 0 Or Len(Trim(GridEX1.Value(GridEX1.Columns("TIPO").Index))) = 0 Then Exit Sub
    Load frmResultadosAnualesDet
    With frmResultadosAnualesDet
        .sAno = txtAno.Text
        .sDescripcion = GridEX1.Value(GridEX1.Columns("DESCRIPCION").Index)
        .lblANO = Trim(txtAno.Text)
        .lblMONEDA = Trim(txtNom_Moneda) & " [" & txtCod_Moneda.Text & "]"
        .lblDESCRIPCION = Trim(UCase(GridEX1.Value(GridEX1.Columns("DESCRIPCION").Index)))
        .Buscar
        .Show vbModal
    End With
    Set frmResultadosAnualesDet = Nothing
End Sub

Sub MUESTRA_MONEDAS(Tipo As Integer)
Dim strSQL As String
    Select Case Tipo
        Case 1:
                strSQL = "SELECT NOM_MONEDA from TG_MONEDA where COD_MONEDA = '" & txtCod_Moneda.Text & "'"
                txtNom_Moneda.Text = Trim(DevuelveCampo(strSQL, cCONNECT))
                cmdBuscar.SetFocus
        Case 2, 3:
                Dim oTipo As New frmBusqGeneral
                Dim rs As New ADODB.Recordset
                Set oTipo.oParent = Me
                
                If Tipo = 2 Then
                    oTipo.sQuery = "SELECT cod_moneda as Código, NOM_MONEDA as Descripción FROM TG_MONEDA  WHERE NOM_MONEDA LIKE '" & Trim(txtNom_Moneda.Text) & "%'"
                Else
                    oTipo.sQuery = "SELECT cod_moneda as Código, NOM_MONEDA as Descripción FROM TG_MONEDA "
                End If
                
                oTipo.Cargar_Datos
                oTipo.Show 1
                If codigo <> "" Then
                    txtCod_Moneda.Text = Trim(codigo)
                    txtNom_Moneda.Text = Trim(descripcion)
                    cmdBuscar.SetFocus
                End If
                codigo = "": descripcion = ""
                Set oTipo = Nothing
                Set rs = Nothing
    End Select
End Sub


Public Sub Buscar()
    On Error GoTo dprDepurar
    
    Dim sSql As String
    
    
    sSql = "Cn_Muestra_Contabilidad_Resultados_Anual '$','$'"
    sSql = VBsprintf(sSql, txtAno.Text, txtCod_Moneda.Text)
    Set GridEX1.ADORecordset = CargarRecordSetDesconectado(sSql, cCONNECT)
    SeteaGrid1
    GridEX1.ContinuousScroll = True
    
    Exit Sub
dprDepurar:
    errores err.Number
End Sub

Private Sub SeteaGrid1()
    With GridEX1
        .Columns("DESCRIPCION").Caption = "Descripción"
        .Columns("DESCRIPCION").Width = 2500
        Dim i As Byte
        For i = 2 To 13
            .Columns(i).Width = 1150
            .Columns(i).Format = "### ###,###.00"
        Next i
        .Columns("TIPO").Caption = "Tipo"
        .Columns("TIPO").Width = 0
    End With
End Sub



Private Sub Imprimir()
   On Error GoTo ERROR
      
   If GridEX1.ADORecordset.RecordCount > 0 Then
        Dim oo As Object, vRutaLogo As Variant
        Dim sRutaLogo As String
        Dim sAño As String
        Dim sMoneda As String
        Dim strSQL As String
    
        strSQL = "SELECT Ruta_Logo From SEGURIDAD..SEG_EMPRESAS WHERE Cod_Empresa = '" & vemp & "'"
        sRutaLogo = DevuelveCampo(strSQL, cCONNECT)
        sRutaLogo = CStr(IIf(IsNull(sRutaLogo), "", sRutaLogo))
        
        sMoneda = Trim(txtNom_Moneda) & " [" & UCase(CStr(txtCod_Moneda)) & "]"
        sAño = Trim(txtAno.Text)
        Set oo = CreateObject("excel.application")
        oo.Workbooks.Open vRuta & "\RptResultadosAnuales.XLT"
        oo.DisplayAlerts = False
        oo.Visible = True
                
        oo.Run "REPORTE", CStr(sRutaLogo), GridEX1.ADORecordset, sMoneda, sAño
                
        Set oo = Nothing
   Else
        MsgBox "No se han encontrado datos para imprirmir....", vbInformation
   End If
   Exit Sub
   
ERROR:
    ErrorHandler err, "[RESULTADOS ANUALES]"
End Sub
