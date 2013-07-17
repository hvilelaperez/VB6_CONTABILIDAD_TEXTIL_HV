VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.ocx"
Begin VB.Form frmShowAutoDetraccion 
   Caption         =   "Auto Detracción de Documentos"
   ClientHeight    =   7755
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   10800
   LinkTopic       =   "Form1"
   ScaleHeight     =   7755
   ScaleWidth      =   10800
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      Caption         =   "Argumentos de Búsqueda"
      Height          =   1260
      Left            =   45
      TabIndex        =   5
      Top             =   30
      Width           =   10710
      Begin VB.TextBox txtNum_Ruc 
         BackColor       =   &H00FFFFFF&
         Height          =   285
         Left            =   1800
         MaxLength       =   11
         TabIndex        =   0
         Top             =   360
         Width           =   1545
      End
      Begin VB.TextBox txtCod_Anexo 
         BackColor       =   &H00C0FFFF&
         Height          =   285
         Left            =   6480
         TabIndex        =   10
         Top             =   720
         Visible         =   0   'False
         Width           =   810
      End
      Begin VB.TextBox txtDes_Anexo 
         BackColor       =   &H00FFFFFF&
         Height          =   285
         Left            =   3480
         TabIndex        =   1
         Top             =   360
         Width           =   5160
      End
      Begin FunctionsButtons.FunctButt funcBuscar 
         Height          =   480
         Left            =   9120
         TabIndex        =   4
         Top             =   360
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
      Begin MSComCtl2.DTPicker DTPDesde 
         Height          =   300
         Left            =   1800
         TabIndex        =   2
         Top             =   705
         Width           =   1560
         _ExtentX        =   2752
         _ExtentY        =   529
         _Version        =   393216
         Format          =   147062785
         CurrentDate     =   38325
      End
      Begin MSComCtl2.DTPicker DTPHasta 
         Height          =   300
         Left            =   4320
         TabIndex        =   3
         Top             =   720
         Width           =   1560
         _ExtentX        =   2752
         _ExtentY        =   529
         _Version        =   393216
         Format          =   147062785
         CurrentDate     =   38325
      End
      Begin VB.Label Lbl1 
         Caption         =   "Proveedor :"
         Height          =   210
         Index           =   0
         Left            =   120
         TabIndex        =   7
         Tag             =   "Document Type"
         Top             =   390
         Width           =   1890
      End
      Begin VB.Label Lbl1 
         AutoSize        =   -1  'True
         Caption         =   "Registrados Desde                                                  Hasta"
         Height          =   195
         Index           =   1
         Left            =   120
         TabIndex        =   6
         Top             =   750
         Width           =   4020
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   675
      Left            =   3600
      TabIndex        =   8
      Top             =   6960
      Width           =   3120
      _ExtentX        =   5503
      _ExtentY        =   1191
      Custom          =   $"frmShowAutoDetraccion.frx":0000
      Orientacion     =   0
      Style           =   1
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1000
      ControlHeigth   =   650
      ControlSeparator=   40
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   5355
      Left            =   30
      TabIndex        =   9
      Top             =   1365
      Width           =   10710
      _ExtentX        =   18891
      _ExtentY        =   9446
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
      ImagePicture1   =   "frmShowAutoDetraccion.frx":00F5
      DataMode        =   1
      ColumnHeaderHeight=   285
      ColumnsCount    =   4
      Column(1)       =   "frmShowAutoDetraccion.frx":0447
      Column(2)       =   "frmShowAutoDetraccion.frx":050F
      Column(3)       =   "frmShowAutoDetraccion.frx":05B3
      Column(4)       =   "frmShowAutoDetraccion.frx":0657
      FormatStylesCount=   8
      FormatStyle(1)  =   "frmShowAutoDetraccion.frx":0733
      FormatStyle(2)  =   "frmShowAutoDetraccion.frx":086B
      FormatStyle(3)  =   "frmShowAutoDetraccion.frx":091B
      FormatStyle(4)  =   "frmShowAutoDetraccion.frx":09CF
      FormatStyle(5)  =   "frmShowAutoDetraccion.frx":0AA7
      FormatStyle(6)  =   "frmShowAutoDetraccion.frx":0B5F
      FormatStyle(7)  =   "frmShowAutoDetraccion.frx":0C3F
      FormatStyle(8)  =   "frmShowAutoDetraccion.frx":10F7
      ImageCount      =   1
      ImagePicture(1) =   "frmShowAutoDetraccion.frx":1543
      PrinterProperties=   "frmShowAutoDetraccion.frx":1895
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   840
      Top             =   5640
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "frmShowAutoDetraccion"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public Codigo As String
Public Descripcion As String
Public TipoAdd As String
Dim strSQL As String

Private Sub Form_Load()
    DTPDesde.Value = "01/" & Format(Month(Date), "00") & "/" & Format(Date, "yyyy")
    DTPHasta.Value = Date
End Sub

Private Sub funcBuscar_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Buscar
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "IMPRIMIR"
            If GridEX1.RowCount = 0 Then Exit Sub
            Call Reporte
        Case "ADICIONAR"
            Load frmShowAutoDetraccionDetalle
            frmShowAutoDetraccionDetalle.Show vbModal
            Set frmShowAutoDetraccionDetalle = Nothing
        Case "SALIR"
            Unload Me
    End Select
End Sub

Public Sub Buscar()
On Error GoTo dprDepurar

Dim ssql As String

ssql = "CN_CONSULTA_AUTODETRACCION '$','$','$'"
ssql = VBsprintf(ssql, txtCod_Anexo.Text, DTPDesde.Value, DTPHasta.Value)

Set GridEX1.ADORecordset = CargarRecordSetDesconectado(ssql, cCONNECT)

SeteaGrid1
GridEX1.ContinuousScroll = True

Exit Sub

dprDepurar:
errores err.Number
  
End Sub

Private Sub SeteaGrid1()

GridEX1.Columns("Fec_EmiDoc").Width = 1100
GridEX1.Columns("Des_Anexo").Width = 3200
GridEX1.Columns("Cod_TipDoc").Width = 500
GridEX1.Columns("Ser_Docum").Width = 800
GridEX1.Columns("Num_Docum").Width = 1200
GridEX1.Columns("Fec_RegistroAutoDetraccion").Width = 2200
GridEX1.Columns("Cod_UsuarioAutoDetraccion").Width = 1700

GridEX1.Columns("Fec_EmiDoc").Caption = "F.Emisión"
GridEX1.Columns("Des_Anexo").Caption = "Proveedor"
GridEX1.Columns("Cod_TipDoc").Caption = "TD"
GridEX1.Columns("Ser_Docum").Caption = "Serie"
GridEX1.Columns("Num_Docum").Caption = "Numero"
GridEX1.Columns("Fec_RegistroAutoDetraccion").Caption = "F.AutoDetracción"
GridEX1.Columns("Cod_UsuarioAutoDetraccion").Caption = "Usuario AutoDetracción"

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
Dim Rs As New ADODB.Recordset
Dim sSQLL As String

sSQLL = "CN_CONSULTA_AUTODETRACCION '$','$','$'"
sSQLL = VBsprintf(sSQLL, txtCod_Anexo.Text, DTPDesde.Value, DTPHasta.Value)

Set Rs = CargarRecordSetDesconectado(sSQLL, cCONNECT)

Ruta = vRuta & "\RptAutoDetraccion.XLT"
Set oo = CreateObject("excel.application")
oo.workbooks.Open Ruta
oo.Visible = False
oo.DisplayAlerts = False
oo.run "Reporte", Rs, DTPDesde.Value, DTPHasta.Value, Trim(txtDes_Anexo)
oo.Visible = True
Set oo = Nothing

Exit Sub
errReporte:
    MsgBox err.Description, vbCritical, "Print Reporte"
    
End Sub





Private Sub txtDes_Anexo_KeyPress(KeyAscii As Integer)
    Dim Rs As New ADODB.Recordset

    If KeyAscii = vbKeyReturn Then
        Busca_Anexo 2
        DTPDesde.SetFocus
    Else
        KeyAscii = Asc(UCase(Chr(KeyAscii)))
        txtCod_Anexo.Text = ""
    End If
End Sub

Sub Busca_Ruc()

    'Dim oTipo As New frmBusqGeneral3
    Dim Rs As New ADODB.Recordset

    With frmBusqGeneral3
        Set .oParent = Me
        .sQuery = "select RTRIM(num_ruc) as Ruc, RTRIM(Cod_Anxo) AS Cod_Anxo, rtrim(Des_anexo) as Descripcion From cn_anexoscontables where num_ruc like '" & txtNum_Ruc.Text & "%' and cod_tipanex ='P' order by num_ruc"
    
        .Caption = "Buscar Ruc"
        .CARGAR_DATOS
    
        .gexLista.Columns("Ruc").Width = 1450
        .gexLista.Columns("Cod_anxo").Width = 850
        .gexLista.Columns("Descripcion").Width = 5000
    
        If .gexLista.RowCount > 1 Then
            .Show vbModal

            If Trim(Codigo) <> "" Then
                txtNum_Ruc.Text = Codigo
                txtCod_Anexo.Text = Descripcion
                txtDes_Anexo.Text = TipoAdd

                DTPDesde.SetFocus
                Codigo = "": Descripcion = "": TipoAdd = ""
            Else
                txtNum_Ruc.SetFocus
            End If

        Else
            txtNum_Ruc.Text = .gexLista.Value(.gexLista.Columns("Ruc").Index)
            txtCod_Anexo.Text = .gexLista.Value(.gexLista.Columns("cod_Anxo").Index)
            txtDes_Anexo.Text = .gexLista.Value(.gexLista.Columns("Descripcion").Index)
        
            If RTrim(txtNum_Ruc) = "" Then
                txtNum_Ruc.SetFocus
            End If
        End If

    End With

    Unload frmBusqGeneral3
    Set frmBusqGeneral3 = Nothing
    Set Rs = Nothing
End Sub
Sub Busca_Anexo(Tipo As Integer)

    Dim oTipo As New frmBusqGeneral3

    Dim Rs    As New ADODB.Recordset

    Set oTipo.oParent = Me

    If Tipo = 1 Then
        oTipo.sQuery = "select Cod_Anxo as Codigo, Des_Anexo as Descripcion , Num_Ruc as TipoAdd from cn_anexoscontables where cod_tipanex = 'P' AND Cod_Anxo  like '%" & Trim(txtCod_Anexo.Text) & "%'"
    Else
        oTipo.sQuery = "select Cod_Anxo  as Codigo, Des_Anexo as Descripcion , Num_Ruc as TipoAdd from cn_anexoscontables where cod_tipanex = 'P' AND Des_Anexo  like '%" & Trim(txtDes_Anexo.Text) & "%'"
    End If

    oTipo.Caption = "Buscar Anexo"
    oTipo.CARGAR_DATOS

    oTipo.gexLista.Columns("Codigo").Width = 900
    oTipo.gexLista.Columns("Descripcion").Width = 2500

    If oTipo.gexLista.RowCount > 1 Then
        oTipo.Show vbModal
    Else
        Codigo = oTipo.gexLista.Value(oTipo.gexLista.Columns("Codigo").Index)
        Descripcion = oTipo.gexLista.Value(oTipo.gexLista.Columns("Descripcion").Index)
        TipoAdd = oTipo.gexLista.Value(oTipo.gexLista.Columns("TipoAdd").Index)

'        If sActionName = "ADICIONAR" Then
'            txtGlosa.Text = oTipo.gexLista.Value(oTipo.gexLista.Columns("Descripcion").Index)
'        End If
    End If

    If Trim(Codigo) <> "" Then
        txtCod_Anexo.Text = Codigo
        txtDes_Anexo.Text = Trim(Descripcion)
        txtNum_Ruc.Text = Trim(TipoAdd)

'        If sActionName = "ADICIONAR" Then
'            txtGlosa.Text = Descripcion
'        End If
    
        Codigo = "": Descripcion = "": TipoAdd = ""
'        TxtTipoDocSunat.SetFocus
    End If

    Unload oTipo
    Set oTipo = Nothing
    Set Rs = Nothing
End Sub

Private Sub txtNum_Ruc_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Call Busca_Ruc
        KeyAscii = 0
        txtDes_Anexo.SetFocus
    Else
        txtCod_Anexo.Text = ""
    End If
End Sub

